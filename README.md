# HawkSpot — BIC Execution

A field-execution web app for collecting and reviewing BIC (brand-in-channels) activity.

## What is in the project

- A mobile-focused HawkSpot interface in `index.html`
- A Google Apps Script backend in `code.gs`
- The backend is structured around user and BIC Execution sheets
- Setup notes in the source describe spreadsheet initialization and web-app deployment

## Current progress

The BIC execution front end and Apps Script endpoints are present, with placeholders for the spreadsheet ID and deployed script URL. Configure those values and deploy the script before expecting submissions to persist. The repository README previously contained only generic AI Studio instructions.

## Setup outline

1. Create or select the Google Sheet and set its ID in `code.gs`.
2. Run `initializeSheets()` once in Apps Script.
3. Deploy the script as a web app with the access policy appropriate to your organization.
4. Set the deployed `/exec` URL in `index.html`.
5. Verify login and submission behavior with test data before live use.

Do not commit production secrets or real user credentials to the repository.
