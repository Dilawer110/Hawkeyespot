/**
 * ═══════════════════════════════════════════════════════════════
 * HawkSpot — Google Apps Script Backend (BIC Execution Only)
 * ═══════════════════════════════════════════════════════════════
 * SETUP:
 * 1. Replace SPREADSHEET_ID below
 * 2. Deploy as Web App (Execute as: Me, Access: Anyone)
 * 3. Run initializeSheets() once
 * 4. Paste /exec URL into index.html APPS_SCRIPT_URL
 */

const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID_HERE';
const SECRET_KEY     = 'HAWKSPOT_SECURE_HMAC_KEY_2024'; // Change this for production
const DRIVE_ROOT     = 'HawkSpot';

// ── TABLES ──────────────────────────────────────────────────
const TABS = {
  USERS: 'Users',
  BIC:   'BIC Execution'
};

// ── AUTH UTILITIES ──────────────────────────────────────────
function hashPassword(password) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password);
  return digest.map(byte => ('0' + (byte & 0xFF).toString(16)).slice(-2)).join('');
}

function generateToken(userId, email) {
  const payload = Utilities.base64Encode(JSON.stringify({
    userId, 
    email, 
    exp: Date.now() + 86400000 // 24 Hours
  }));
  const signature = Utilities.base64Encode(Utilities.computeHmacSha256Signature(payload, SECRET_KEY));
  return payload + "." + signature;
}

function verifyToken(token) {
  if (!token) return null;
  try {
    const parts = token.split(".");
    if (parts.length !== 2) return null;
    const [payload, sig] = parts;
    const expectedSig = Utilities.base64Encode(Utilities.computeHmacSha256Signature(payload, SECRET_KEY));
    if (sig !== expectedSig) return null;
    
    const decoded = JSON.parse(Utilities.newBlob(Utilities.base64Decode(payload)).getDataAsString());
    if (Date.now() > decoded.exp) return null;
    return decoded;
  } catch (e) {
    return null;
  }
}

// ── MAIN HANDLERS ──────────────────────────────────────────
function doGet(e) {
  initializeSheets();
  return jsonResponse({ status: "ok", message: "HawkSpot API Online" });
}

function doPost(e) {
  try {
    const contents = JSON.parse(e.postData.contents);
    const action = contents.action;

    // Public Actions
    if (action === "login") return handleLogin(contents);
    if (action === "register") return handleRegister(contents);
    if (action === "verifyToken") {
      const decoded = verifyToken(contents.token);
      return jsonResponse(decoded ? { status: "ok", profile: decoded } : { status: "error" });
    }

    // Authenticated Actions
    const user = verifyToken(contents.token);
    if (!user) return jsonResponse({ status: "error", message: "Unauthorized" });

    switch (action) {
      case "submit":           return handleSubmit(contents, user);
      case "getSubmissions":   return handleGetSubmissions(contents, user);
      case "updateSubmission": return handleUpdateSubmission(contents, user);
      case "deleteSubmission": return handleDeleteSubmission(contents, user);
      default: return jsonResponse({ status: "error", message: "Unknown action" });
    }
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

// ── ACTION LOGIC ───────────────────────────────────────────

function handleRegister(p) {
  const sheet = getSheet(TABS.USERS);
  const data = sheet.getDataRange().getValues();
  if (data.some(row => row[2] === p.email)) {
    return jsonResponse({ status: "error", message: "Email already registered" });
  }
  const userId = "U" + Date.now();
  const newUser = [
    userId, p.fullName, p.email, hashPassword(p.password), 
    p.role, p.distributor, new Date()
  ];
  sheet.appendRow(newUser);
  const token = generateToken(userId, p.email);
  return jsonResponse({ status: "ok", token, profile: { userId, fullName: p.fullName, role: p.role, distributor: p.distributor } });
}

function handleLogin(p) {
  const sheet = getSheet(TABS.USERS);
  const data = sheet.getDataRange().getValues();
  const row = data.find(r => r[2] === p.email && r[3] === hashPassword(p.password));
  if (!row) return jsonResponse({ status: "error", message: "Invalid credentials" });
  
  const profile = { userId: row[0], fullName: row[1], email: row[2], role: row[4], distributor: row[5] };
  const token = generateToken(profile.userId, profile.email);
  return jsonResponse({ status: "ok", token, profile });
}

function handleSubmit(p, user) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(TABS.BIC);
  
  const dateStr = Utilities.formatDate(new Date(), "GMT+5", "yyyy-MM-dd");
  const folderPath = DRIVE_ROOT + "/" + dateStr + "/" + sanitize(p.shop.shopName);
  const folder = getOrCreateFolder(folderPath);
  
  const driveUrls = {};
  const photoKeys = ['slot1', 'slot2', 'slot3', 'slot4', 'slot5'];
  
  photoKeys.forEach(key => {
    if (p.photos[key]) {
      driveUrls[key] = saveImage(p.photos[key], `${sanitize(p.shop.shopName)}_${key}.jpg`, folder);
    } else {
      driveUrls[key] = "";
    }
  });

  const row = [
    p.submissionId, new Date(), user.userId, p.submittedBy, p.role, 
    p.distributor, p.shop.shopName, p.shop.city, p.shop.area, 
    p.shop.channel, p.shop.subChannel,
    driveUrls.slot1, driveUrls.slot2, driveUrls.slot3, driveUrls.slot4, driveUrls.slot5
  ];
  
  sheet.appendRow(row);
  return jsonResponse({ status: "ok", submissionId: p.submissionId, driveUrls });
}

function handleGetSubmissions(p, user) {
  const sheet = getSheet(TABS.BIC);
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  
  let rows = values
    .map((row, index) => {
      const obj = { rowIndex: index + 2 };
      headers.forEach((h, i) => {
        const key = h.charAt(0).toLowerCase() + h.slice(1).replace(/\s+/g, '');
        obj[key] = row[i];
      });
      // Flatten slots back to predicted object structure
      obj.slots = { slot1: row[11], slot2: row[12], slot3: row[13], slot4: row[14], slot5: row[15] };
      return obj;
    })
    .filter(r => r.userId === user.userId);

  // Filters
  if (p.filters) {
    if (p.filters.shopName) {
      const q = p.filters.shopName.toLowerCase();
      rows = rows.filter(r => r.shopName.toLowerCase().includes(q));
    }
    // Date filters could be added here
  }

  const pageSize = 15;
  const page = p.page || 1;
  const totalCount = rows.length;
  const totalPages = Math.ceil(totalCount / pageSize);
  const paginatedRows = rows.reverse().slice((page - 1) * pageSize, page * pageSize);

  return jsonResponse({ status: "ok", rows: paginatedRows, totalCount, page, totalPages });
}

function handleUpdateSubmission(p, user) {
  const sheet = getSheet(TABS.BIC);
  const rowIdx = p.rowIndex;
  
  // Ownership Check
  if (sheet.getRange(rowIdx, 3).getValue() !== user.userId) {
    return jsonResponse({ status: "error", message: "Permission denied" });
  }

  // Shop Edits (Cols G-K: 7,8,9,10,11)
  if (p.shopEdits) {
    const edits = [
      p.shopEdits.shopName, p.shopEdits.city, p.shopEdits.area,
      p.shopEdits.channel, p.shopEdits.subChannel
    ];
    sheet.getRange(rowIdx, 7, 1, 5).setValues([edits]);
  }

  // Slot Edits
  const updatedUrls = {};
  if (p.slotEdits) {
    Object.entries(p.slotEdits).forEach(([slotKey, dataUrl]) => {
      const colIdx = 11 + parseInt(slotKey.replace("slot", ""));
      const oldUrl = sheet.getRange(rowIdx, colIdx).getValue();
      
      // Delete Old
      if (oldUrl) {
        const match = oldUrl.match(/[?&]id=([^&]+)/);
        if (match) try { DriveApp.getFileById(match[1]).setTrashed(true); } catch(e){}
      }

      // Upload New
      if (dataUrl) {
        const folder = getOrCreateFolder(DRIVE_ROOT + "/Edits/" + p.submissionId);
        const newUrl = saveImage(dataUrl, `updated_${slotKey}.jpg`, folder);
        sheet.getRange(rowIdx, colIdx).setValue(newUrl);
        updatedUrls[slotKey] = newUrl;
      } else {
        sheet.getRange(rowIdx, colIdx).setValue("");
      }
    });
  }

  return jsonResponse({ status: "ok", updatedUrls });
}

function handleDeleteSubmission(p, user) {
  const sheet = getSheet(TABS.BIC);
  const rowIdx = p.rowIndex;
  if (sheet.getRange(rowIdx, 3).getValue() !== user.userId) {
    return jsonResponse({ status: "error", message: "Permission denied" });
  }

  // Trash files
  for (let i = 12; i <= 16; i++) {
    const url = sheet.getRange(rowIdx, i).getValue();
    if (url) {
      const match = url.match(/[?&]id=([^&]+)/);
      if (match) try { DriveApp.getFileById(match[1]).setTrashed(true); } catch(e){}
    }
  }

  sheet.deleteRow(rowIdx);
  return jsonResponse({ status: "ok" });
}

// ── HELPERS ────────────────────────────────────────────────

function getSheet(name) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  return ss.getSheetByName(name);
}

function getOrCreateFolder(path) {
  let folder = DriveApp.getRootFolder();
  const parts = path.split("/").filter(Boolean);
  parts.forEach(part => {
    const iter = folder.getFoldersByName(part);
    folder = iter.hasNext() ? iter.next() : folder.createFolder(part);
  });
  return folder;
}

function saveImage(dataUrl, filename, folder) {
  const match = dataUrl.match(/^data:([^;]+);base64,(.+)$/);
  if (!match) return "";
  const blob = Utilities.newBlob(Utilities.base64Decode(match[2]), match[1], filename);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return `https://drive.google.com/uc?export=view&id=${file.getId()}`;
}

function sanitize(name) {
  return (name || "unknown").replace(/[^\w\s-]/g, "").replace(/\s+/g, "_");
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function initializeSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  if (!ss.getSheetByName(TABS.USERS)) {
    const s = ss.insertSheet(TABS.USERS);
    const h = ["UserId", "Full Name", "Email", "Password Hash", "Role", "Distributor", "CreatedAt"];
    s.appendRow(h);
    s.getRange(1,1,1,h.length).setBackground("#0F172A").setFontColor("#94A3B8").setFontWeight("bold");
    s.setFrozenRows(1);
  }

  if (!ss.getSheetByName(TABS.BIC)) {
    const s = ss.insertSheet(TABS.BIC);
    const h = [
      "SubmissionId", "Timestamp", "UserId", "Submitted By", "Role", "Distributor",
      "Shop Name", "City", "Area", "Channel", "Sub-Channel",
      "Slot 1 Url", "Slot 2 Url", "Slot 3 Url", "Slot 4 Url", "Slot 5 Url"
    ];
    s.appendRow(h);
    s.getRange(1,1,1,h.length).setBackground("#0F172A").setFontColor("#94A3B8").setFontWeight("bold");
    s.setFrozenRows(1);
  }
}
