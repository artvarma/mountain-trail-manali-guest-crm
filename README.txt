MOUNTAIN TRAIL MANALI — GUEST WEBSITE + PRIVATE STAFF VOUCHER DESK

PUBLIC GUEST WEBSITE
https://artvarma.github.io/mountain-trail-manali-guest-crm/

STAFF PORTAL
The website footer has a Hotel Staff Login link. It opens the Apps Script staff desk. A private passphrase is required before guest bookings can be viewed or vouchers generated.

SECURITY
Do not put the staff passphrase in GitHub or send it to unauthorised people. Use a strong passphrase of at least 12 characters. Anyone who knows it can access the staff desk. Keep the Google Sheet and Drive voucher folder private.

ONE-TIME APPS SCRIPT SETUP
1. Open the private Google Sheet > Extensions > Apps Script.
2. Replace Code.gs completely with google-apps-script.gs from this repository.
3. Remove old duplicate .gs files such as MTM WEB GUEST.gs if they contain old doPost/helpers. Keep one .gs file only.
4. Click + next to Files > HTML. Name the HTML file exactly Staff.
5. Open Staff.html in this repository, copy all its contents into the Apps Script HTML file named Staff, then Save.
6. In the Apps Script function selector choose setStaffPassphrase and click Run.
7. Enter a strong passphrase (at least 12 characters) in the prompt. Keep it private; never commit it to GitHub.
8. Approve the Google permissions as the spreadsheet owner. This is required once so the script can read/write the Sheet and create voucher PDFs in Drive.
9. Deploy > Manage deployments > edit existing Web App > Version: New version > Deploy.
10. Keep Execute as: Me and Who has access: Anyone. The guest enquiry form uses the same endpoint; the staff portal is separately protected by the passphrase. If Google gives a new /exec URL, update the URL in index.html.
11. GitHub Pages publishes the updated guest website and Hotel Staff Login footer link.

STAFF USE
1. Open guest website and click Hotel Staff Login.
2. Enter the private staff passphrase.
3. Search guest booking. The page shows recent rows from the same Guest Enquiries sheet.
4. Generate voucher is enabled only when Lead Status is Confirmed and Advance Received (INR) is greater than zero.
5. Click Generate voucher. PDF downloads to the staff device; Voucher ID, PDF URL and Generated At are saved to the same Sheet.
6. Click Open guest WhatsApp message, attach the downloaded PDF and press Send.

WHATSAPP
A normal WhatsApp link cannot attach a PDF automatically. Staff must attach the downloaded PDF manually.

TEST
Use a dummy booking first. Verify the staff passphrase, guest details, stay dates, room, payment amounts, PDF download, and the voucher fields saved in the Sheet. The voucher is a booking confirmation, not a tax invoice or payment receipt.

Hotel address, phone +91 80914 58091, check-in 11:00 AM and check-out 10:00 AM are included from prior hotel details; verify before sending vouchers.
