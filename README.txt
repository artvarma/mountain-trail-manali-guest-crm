MOUNTAIN TRAIL MANALI — GUEST WEBSITE + STAFF VOUCHER DESK

The staff voucher page is available in TWO places:
A) Inside Google Sheets: refresh the spreadsheet, then click MTM Booking Desk > Open Booking Confirmation & Voucher Page.
B) As a separate staff web page: use the Hotel Staff Login link on the public website after deploying the updated Apps Script Web App.

FINAL INSTALL
1. Google Sheet > Extensions > Apps Script.
2. Replace Code.gs with the complete current google-apps-script.gs from GitHub.
3. Remove old duplicate .gs files containing old doPost/helper functions. Keep one .gs file only.
4. Click + > HTML. Create a file named exactly Staff (or replace existing Staff.html).
5. Paste the complete current Staff.html from GitHub into it. Save.
6. Select setStaffPassphrase in the function selector > Run. Set a strong private passphrase of 12+ characters.
7. Approve Google permissions once as the spreadsheet owner.
8. Deploy > Manage deployments > edit existing Web App > New version > Deploy. Keep Execute as Me and access Anyone.
9. Refresh the Google Sheet. If the menu is missing, close and reopen the spreadsheet.
10. If deployment URL changes, update index.html on GitHub with the new /exec URL and allow GitHub Pages to publish.

IN-SHEET ACCESS
MTM Booking Desk > Open Booking Confirmation & Voucher Page.
Staff sign in with the private passphrase, search bookings, and generate vouchers.
Only Confirmed bookings with Advance Received (INR) greater than zero can generate.
The PDF is saved once in the private Google Drive voucher folder. Its filename begins with the check-in date (YYYY-MM-DD), followed by guest name and voucher ID. Voucher ID, Drive PDF URL and generated time are written to Guest Enquiries. Staff get separate View PDF (new tab) and Download PDF links. Clicking Generate / Open again reuses the existing Drive file and does not create a duplicate.

BRANDING
Voucher design uses Mountain Trail Manali forest green and warm gold, with a premium typographic wordmark, guest details, stay details, payment summary and contact details. Official logo artwork has not been supplied in this repository, so the wordmark is text-based.

WHATSAPP
Download the PDF, open the guest WhatsApp message, attach the PDF and send. WhatsApp links cannot attach PDFs automatically.

PRIVACY
Keep the Sheet and Drive voucher folder private. The passphrase is shared access control; only share it with authorised hotel staff. Test with a dummy booking first.
Voucher is a room booking confirmation, not a tax invoice or payment receipt.
