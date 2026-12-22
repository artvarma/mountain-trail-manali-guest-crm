MOUNTAIN TRAIL MANALI — GUEST WEBSITE + TEAM CRM + VOUCHER

FIXED SCRIPT:
Use google-apps-script.gs in this repository. It fixes the previous invalid regular expression by checking the first character directly (no problematic character-class hyphen).

INSTALL IN GOOGLE APPS SCRIPT:
1. Open the private Google Sheet: Mountain Trail Manali — Guest Enquiries.
2. Extensions > Apps Script.
3. Keep one script file only. Open Code.gs, press Ctrl+A, paste the complete contents of google-apps-script.gs from this repository, then Save.
4. If another file such as "MTM WEB GUEST.gs" contains old duplicate doPost/helper functions, delete that file using its three-dot menu > Delete. The new Code.gs already contains the website doPost receiver and voucher functions.
5. Deploy > Manage deployments > edit the existing Web App deployment (pencil) > Version: New version > Deploy.
6. Keep Execute as: Me and Who has access: Anyone. Approve permissions.
7. Return to the Google Sheet and refresh. The MTM Booking Tools menu should appear.

GUEST ENQUIRY:
The existing website sends enquiries to the doPost function. It adds each enquiry to the Guest Enquiries sheet as New Lead.

VOUCHER:
1. Staff verifies room availability and advance payment.
2. Enter Quoted Amount (INR) and Advance Received (INR).
3. Set Lead Status exactly to Confirmed.
4. Select any cell in that guest's row.
5. Click MTM Booking Tools > Generate voucher for selected booking.
6. The PDF is saved in the private Google Drive folder "Mountain Trail Manali - Guest Confirmation Vouchers"; Voucher ID, Voucher PDF URL and Voucher Generated At are recorded in the row.
7. Open/download the PDF, then attach it manually in WhatsApp and send.

VOUCHER SAFETY:
Voucher generation is blocked unless Lead Status is Confirmed and Advance Received (INR) is greater than zero.

WHATSAPP:
A wa.me link cannot automatically attach a PDF. Staff must download the voucher, attach it in WhatsApp and press Send.

PRIVACY:
Keep the Google Sheet and Drive voucher folder private. Share only with authorised hotel staff. Test with a dummy booking before sending real vouchers.

The voucher is a room booking confirmation, not a tax invoice or payment receipt. Check-in 11:00 AM, check-out 10:00 AM and the hotel address are included from earlier hotel details; verify before sending.
