# Lending Business Manager

Mobile- and laptop-friendly web app for managing lending records, monthly interest calculations, payment settlements, borrower summaries, and WhatsApp/SMS reminders.

## Features
- Automatic monthly interest calculation & overdue tracking
- 1-tap settlement (`Interest Only`, `Part Principal`, `Full Close`) with payment history log
- Consolidated borrower view with saved phone numbers
- Hinglish / Hindi / English WhatsApp & SMS reminder templates (with optional UPI ID)
- Excel-compatible CSV export/import & JSON backup/restore
- Optional free two-way Google Sheets sync using `google-apps-script.js`

## Two-Device Cloud Sync (Optional)
1. Create a Google Sheet named `LENDING BUSINESS`
2. Open **Extensions → Apps Script**, paste `google-apps-script.js`, and **Deploy → New deployment → Web app** (`Execute as: Me`, `Who has access: Anyone`)
3. Paste the generated `/exec` URL into **History & Sync** inside the app on both your mobile and laptop
