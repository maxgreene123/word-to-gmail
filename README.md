# Word to Gmail

In Microsoft Word, **Share → Attach a copy instead** normally opens Outlook. With this installed, it opens **Gmail in your browser with a new message and the document already attached**, ready to address and send.

It is deliberately small: about 1,500 lines of code plus tests, no third-party libraries, and nothing running in the background.

## What it can and cannot do

| | |
|---|---|
| Password | Never seen and never stored. Sign-in happens on Google's own page in your browser. |
| Permissions requested from Google | Two. *"Manage drafts and send emails"* (`gmail.compose`), which it needs to create the draft. And *"See, edit, create or change your email settings and filters"* (`gmail.settings.basic`), which it uses for one thing only: reading your Gmail signature so it can be put at the bottom of the message. Google offers no narrower permission for reading a signature; this one would also allow changing settings, which the program never does. You can leave its box unticked when signing in: everything works, just without the signature. **Neither permission can read the inbox** or any existing mail. |
| What is stored on the PC | One sign-in token in `%LOCALAPPDATA%\WordToGmail\token.bin`, encrypted by Windows so only that Windows user can use it. |
| Sending | It only ever creates a **draft** and opens it. Nothing is sent until you press Send in Gmail. |
| Where data goes | Only to Google (`oauth2.googleapis.com` and `gmail.googleapis.com`), over HTTPS. No other server, no analytics, no update checks. |
| The document | Copied to a private folder for the few seconds it takes to upload, then deleted, whether or not the upload worked. If the PC is switched off in the middle, the leftover copy is deleted the next time the program runs. |
| Installation | Everything goes into `Documents\Word to Gmail` and applies to your Windows account only. No administrator rights are used and nothing system-wide is changed. |

To take the permission away at any time: open **Word to Gmail** from the Start menu and click **Sign out**, or remove it at <https://myaccount.google.com/connections>.

## How it works

```
Word ──► WordToGmailMapi.dll ──► WordToGmail.exe ──► Gmail (creates a draft) ──► your browser opens the draft
         mapi\  (C, ~350 lines)   app\  (C#)
```

Windows lets one program be the "mail program" that other programs hand attachments to (an old interface called Simple MAPI). `WordToGmailMapi.dll` is that program. It runs inside Word, so it does almost nothing: it copies the document to a private folder and starts `WordToGmail.exe`, which signs in to Google, uploads the draft and opens the browser.

## Setup, part 1: a Google Cloud project (once, about 10 minutes)

Google requires every program that uses Gmail to be registered. You register your own private copy, so no outside developer is ever involved.

**For a Google Workspace account (an address at your own domain):** do this while signed in as that account, or as the Workspace administrator. Menu names in the Google Cloud console change from time to time; the items to find are the same.

1. Go to <https://console.cloud.google.com/> and create a new project, for example "Word to Gmail".
2. **APIs & Services → Library** → search for **Gmail API** → **Enable**.
3. **APIs & Services → OAuth consent screen** (also called "Google Auth Platform") → **Get started**:
   - App name: `Word to Gmail`; support email: yours.
   - Audience: **Internal**. This means only accounts in your own organisation can ever sign in, there is no "unverified app" warning, and the sign-in does not expire.
4. **Data access → Add or remove scopes** → add `https://www.googleapis.com/auth/gmail.compose` and `https://www.googleapis.com/auth/gmail.settings.basic` → Save.
5. **Clients → Create client** → Application type: **Desktop app** → Create → **Download JSON**.
6. Rename the downloaded file to **`client.json`**.

If your Workspace administrator restricts third-party apps, they need to mark this app as trusted in the Admin console (Security → API controls).

**For a personal @gmail.com account** (or when the project belongs to a different account than the one that will sign in) the steps are the same, except that Audience has to be **External**. An External project starts in *Testing* mode, where only listed test users can sign in and every sign-in expires after 7 days. To make it permanent:

1. On the **Branding** page fill in the home page (`https://github.com/<you>/word-to-gmail`), the privacy policy link (`https://github.com/<you>/word-to-gmail/blob/main/PRIVACY.md`) and the authorized domain `github.com`. Terms of service can stay empty.
2. On the **Audience** page press **Publish app**. Do not submit it for verification; that is only for public apps.

The first sign-in then shows "Google hasn't verified this app": choose **Advanced → Go to Word to Gmail**. That warning is expected for a private app.

**If sign-in says "Access blocked: Word to Gmail has not completed the Google verification process" (Error 403: access_denied):** the project is still in *Testing* and the account signing in is not on its list of test users. Either publish it as above, or, for a quick test, add the address under **Audience → Test users** (that sign-in expires after 7 days). Then click Sign in again.

Keep `client.json` private. It identifies your Google Cloud project; it is not a password and gives no access to mail by itself. The program only reads two values from it and always signs in at Google's own fixed addresses, so the file cannot send a sign-in anywhere else.

## Setup, part 2: install

1. Download `WordToGmail.zip` from the [Releases](../../releases) page and extract it (right-click → Extract All).
2. Put your `client.json` in the extracted folder, next to `Install.cmd`.
3. Double-click **`Install.cmd`**. Windows may show "Windows protected your PC" because the files are not code-signed: choose **More info → Run anyway**. There is no administrator prompt.
4. A small window opens. Click **Sign in to Gmail**, sign in on Google's page, and allow the two permissions (tick both boxes if Google shows boxes).

The installer copies everything, including `client.json`, into **`Documents\Word to Gmail`**; the extracted folder can be deleted afterwards. If you run it without a `client.json`, it opens `Documents\Word to Gmail` so you can put the file there, and you then sign in from **Word to Gmail** in the Start menu.
5. Close Word if it was open, and open it again.

`install.ps1` is short and says at the top exactly what it changes. In brief: it copies the program to `Documents\Word to Gmail`, registers it for your Windows account as a mail program, and makes it **your default mail program for "send as attachment"** (your previous choice is remembered and restored on removal). It picks the 64-bit or 32-bit DLL to match the Word that is installed.

Because the program lives in your Documents folder, do not move, rename or delete that folder: Word would no longer find it. If you later switch OneDrive backup of the Documents folder on or off, Windows moves the folder: run `Install.cmd` again afterwards so that Word finds it in its new place.

## Using it

In Word: **Share → Attach a copy instead → Word document** (or **PDF**). After a few seconds Gmail opens with the message. The subject is left empty for you to fill in. Add the recipient, the subject and your note, then press Send.

Your Gmail signature (the one set in Gmail's settings for new messages) is added at the bottom automatically. If you signed in with an earlier version, sign out and sign in again once to allow this.

Attachments are limited to 25 MB by Gmail.

## Signing out or turning it off

Open **Word to Gmail** from the Start menu. The window has two switches:

- **Sign out** forgets the Gmail sign-in on this PC and asks Google to cancel the permission. If Google cannot be reached at that moment (no internet), the window says so and tells you where to cancel it yourself. Sign in again whenever you like.
- **Turn off** hands "Attach a copy" back to the mail program Word used before (for example Outlook), without removing anything. **Turn on** switches it back. Close and reopen Word after changing this.

## Removing it

**Settings → Apps → Installed apps → Word to Gmail → Uninstall**, or run `Uninstall.cmd` in `Documents\Word to Gmail`. This signs out (asking Google to cancel the permission), restores the previous default mail program, and deletes the program, its registry entries and its data folder. Your `client.json` is left in `Documents\Word to Gmail`; delete it yourself if you no longer want it.

## Building from source

Requires only *Visual Studio 2022 Build Tools* with the C++ tools, a Windows SDK and the .NET Framework 4.8 targeting pack. Nothing is downloaded during the build.

```powershell
.\build.ps1          # builds into .\dist and runs all tests
.\build.ps1 -Zip     # also creates WordToGmail.zip
```

Every push is built and tested by GitHub Actions (`.github/workflows/build.yml`), and the zip on the Releases page is produced there from the tagged source, not on anyone's own computer.

| Folder | Contents |
|---|---|
| `mapi\` | The DLL that Word loads (C). Built for 64-bit and 32-bit Office. |
| `app\` | `WordToGmail.exe` (C#, .NET Framework 4.8, which is part of Windows 10 and 11). |
| `install\` | Install and uninstall scripts. |
| `tests\` | Tests for both parts; run by `build.ps1`. |

## Known limits

- The files are not code-signed, so Windows shows a warning at install.
- The program files are in Documents, which any program running under your account can change (a folder under Program Files would need an administrator). In exchange, installing needs no administrator rights and touches nothing outside your account.
- It is installed for one Windows account. Another person using the same PC runs `Install.cmd` under their own account.
- Works with the desktop version of Word (and other programs that use "send as attachment", such as Excel). It does not affect Word's link-sharing through OneDrive.
- The link that opens a draft directly in Gmail's compose window is not an officially documented Google feature. If Google changes it, the message will still be in Gmail's **Drafts** folder.

## License

Copyright (C) 2026 Max Greene. Word to Gmail is free software: you can redistribute it and/or modify it under the terms of the GNU General Public License as published by the Free Software Foundation, either version 3 of the License, or (at your option) any later version. See [LICENSE](LICENSE).
