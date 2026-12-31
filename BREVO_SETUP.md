# Enable Brevo for verification emails

The site uses Google MailApp until both Brevo Script Properties are set. Keep the Brevo API key out of the source files, spreadsheets, and chat.

1. Create or sign in to a Brevo account and enable transactional email.
2. Authenticate the sender domain in Brevo by adding the DNS records Brevo provides. Choose an address on that authenticated domain for verification emails.
3. Create a Brevo API key.
4. In the CEU Apps Script project, open **Project Settings** and add these **Script Properties**:

   - `BREVO_API_KEY` — the API key from Brevo
   - `BREVO_SENDER_EMAIL` — the verified sender address

5. Request one verification code. If Brevo accepts it, the existing Google quota number disappears from the login screen. If either property is missing, the site continues using Google MailApp and keeps showing its quota.

Brevo's API documentation for sending transactional email is at <https://developers.brevo.com/reference/send-transac-email>.
