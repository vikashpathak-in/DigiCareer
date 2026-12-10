# DigiCareer LinkedIn Premium CRM: Google Sheets setup

## What this provides
- Google Sheets tabs for Leads, Customers, Orders, Affiliate_Revenue and Settings.
- Website enquiry intake endpoint.
- Admin API for lead status, order tracking and affiliate revenue entries.
- Dashboard summary metrics.

## Setup
1. Create a dedicated Google Sheet for DigiCareer Premium CRM.
2. Open Extensions → Apps Script.
3. Copy `Code.gs` from this repository's `sheets-integration/Code.gs` into the Apps Script editor.
4. Replace `PASTE_GOOGLE_SHEET_ID_HERE` with the ID from the Sheet URL.
5. Replace `REPLACE_WITH_A_LONG_RANDOM_SECRET` with a long random admin secret. Keep it private; never commit it to the public website.
6. Run `setupSheets` once and approve the requested Google Sheets permissions.
7. Deploy → New deployment → Web app. Execute as: Me. Access: Anyone. Deploy and copy the Web App URL.
8. Configure the website's Apps Script endpoint in the DigiCareer Premium settings. Keep the admin secret in a private admin-only environment, not public JavaScript.

## Affiliate compliance
Do not publish an affiliate price, commission, tracked link, or claim of LinkedIn affiliation until the relevant programme has accepted DigiCareer and supplied approved tracking links and terms. LinkedIn plan purchases and payments must remain on LinkedIn's official checkout. This tool does not activate subscriptions, handle payment credentials, or guarantee commissions.

## Data protection
Collect only necessary contact and enquiry data. Publish a privacy notice and retention policy. Restrict Sheet sharing to authorized staff. Do not collect LinkedIn passwords, OTPs, card data or identity documents. The Apps Script example is a starter integration; before public production use, add stronger authentication, abuse controls, audit logging, consent and deletion workflows. The admin secret shown in source must be replaced and not exposed in public frontend code.
