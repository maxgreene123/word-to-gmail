# Word to Gmail: privacy

Word to Gmail is a private tool that runs entirely on your own PC. Nobody other than you and Google is involved.

- **No data is collected.** The program has no server of its own, no analytics, no advertising and no update checks. Its author receives nothing.
- **What it sends, and where.** When you choose "Attach a copy" in Word, the document, its file name, any subject, text or recipients Word supplies, and your signature are sent to Google's Gmail service over HTTPS, to create a draft in your own Gmail account. It contacts only `oauth2.googleapis.com` and `gmail.googleapis.com`.
- **What it can access in your Google account.** Two permissions. Create drafts and send email (`gmail.compose`): it only ever creates drafts; you press Send yourself. And see and change Gmail settings (`gmail.settings.basic`): used only to read your signature, so that it can be added to the draft; the program never changes a setting. The second is optional. Neither lets it read your inbox.
- **What it stores on your PC.** A sign-in token in `%LOCALAPPDATA%\WordToGmail\token.bin`, encrypted by Windows for your account, and the Google Cloud client file you supplied (`client.json`). Your Google password is never seen or stored.
- **The document.** A temporary copy is kept in `%LOCALAPPDATA%\WordToGmail\outbox` while it uploads and is deleted straight afterwards, whether or not the upload worked. If the PC is switched off in the middle, the leftover copy is deleted the next time the program runs.
- **Removing access.** Click **Sign out** in the Word to Gmail window, uninstall it, or remove it at <https://myaccount.google.com/connections>.

Google's handling of your mail is covered by Google's own privacy policy.
