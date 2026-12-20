MOUNTAIN TRAIL MANALI — FINAL GUEST WEBSITE + TEAM LEAD CRM
Setup guide for GitHub + Google Sheets + Google Apps Script

ACCOUNT CHECK
- GitHub connection is available for account artvarma.
- The connected GitHub account currently has no repositories visible to this connection.
- Create the first repository manually in GitHub (steps below). After it exists, the connected GitHub tools can manage files.
- Google Apps Script must be deployed by you while signed in to the hotel's Google account. ChatGPT cannot approve Google's account permissions or deploy into your private Google account.

A. CREATE THE PRIVATE TEAM CRM + PUBLIC FORM BACKEND
1. Sign in to the hotel's Google account.
2. Open https://sheets.new
3. Name the sheet: Mountain Trail Manali — Guest Enquiries
4. Click Share and add only hotel staff Google email addresses as Editors. Do NOT make the Sheet public.
5. In the Sheet choose Extensions > Apps Script.
6. Replace the editor contents with all code from google-apps-script.gs and Save.
7. Click Deploy > New deployment > gear icon > Web app.
8. Description: Mountain Trail guest enquiry form.
9. Execute as: Me.
10. Who has access: Anyone. This allows website guests to submit without signing in. The spreadsheet remains private.
11. Click Deploy and complete Google's authorisation.
12. Copy the Web app URL ending in /exec.

B. CONNECT THE WEB FORM
1. Open index.html in Notepad or VS Code.
2. Find:
   const GOOGLE_SHEETS_WEB_APP_URL = "PASTE_YOUR_GOOGLE_APPS_SCRIPT_WEB_APP_URL_HERE";
3. Replace the text inside the quotes with the /exec URL from Apps Script.
4. Save index.html.
5. Do not share the Apps Script /exec URL separately in public posts. It is embedded in the website to receive enquiries.

C. CREATE THE GITHUB REPOSITORY
1. Open https://github.com/new and sign in as artvarma.
2. Repository name: mountain-trail-manali-guest-crm
3. Choose Public (GitHub Pages on GitHub Free normally requires a public repository).
4. Leave "Add a README", .gitignore and licence unchecked so the repository is empty.
5. Click Create repository.
6. On the empty repository page choose "uploading an existing file".
7. Upload index.html and (optionally) google-apps-script.gs and README.txt.
   Better security: do NOT upload google-apps-script.gs if you prefer to keep backend implementation private; the public website only needs index.html. Never upload guest data, sheet IDs, passwords, tokens or private guest records.
8. Commit changes.

D. PUBLISH WITH GITHUB PAGES
1. In the repository open Settings > Pages.
2. Under Build and deployment, choose Deploy from a branch.
3. Branch: main. Folder: /(root).
4. Click Save.
5. Wait for GitHub Pages to publish. The expected address is:
   https://artvarma.github.io/mountain-trail-manali-guest-crm/
   Confirm this exact URL in the Pages section; do not promote it until GitHub shows the site is published.

E. TEST END TO END
1. Open the published website link.
2. Submit a test enquiry using your own test details.
3. Check the private Google Sheet. A new row should appear in "Guest Enquiries".
4. Check that WhatsApp opens to +91 80914 58091 with the enquiry text.
5. Delete the test row if you do not want it retained.

HOW HOTEL STAFF USE THE SHEET
Everyone uses the same private Google Sheet link.
- Lead Status: New Lead → Contacted → Follow-up → Quote Sent → Awaiting Advance → Confirmed / Lost / Cancelled.
- Assigned To: staff member responsible.
- Quoted Amount and Advance Received: update after guest communication/payment.
- Follow-up Date: next call/message date.
- Booking Ref: add after availability and payment are verified.
- Team Notes: record short call notes and guest needs.

DAILY TEAM ROUTINE
1. Filter for New Lead, Follow-up, Quote Sent and Awaiting Advance.
2. Assign each lead to a staff member.
3. Contact guest and send a quote.
4. Set the next follow-up date.
5. Confirm only after room availability and payment are verified.
6. Review open leads and overdue follow-ups at end of day.

IMPORTANT
- The HTML uses a no-cors POST to Apps Script. Browsers do not expose a confirmation response to the page; test the actual Google Sheet to verify each enquiry was saved.
- The form opens WhatsApp, but the guest must press Send in WhatsApp. Opening WhatsApp is not proof of a sent message.
- Apps Script's public web app endpoint can receive spam. This is a basic MVP; add CAPTCHA/rate limits before large paid campaigns.
- Keep the Google Sheet private. Share it only with authorised staff.
- The Google Sheet is the central record. Make regular separate copies in Drive for an independent backup.
- Replace the sample hero photo with approved actual hotel photography before major promotion.
- Confirm address, facilities, room categories, meal plans and booking policies before public launch.
- Exact room count is intentionally omitted because the previously supplied total (35) and category sum (36) conflict.
