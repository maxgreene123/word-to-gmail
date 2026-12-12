using System;
using System.IO;
using System.Net;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace WordToGmail
{
    static class Program
    {
        /// <summary>Gmail refuses attachments above 25 MB.</summary>
        const long MaxAttachmentBytes = 25 * 1000 * 1000;

        /// <summary>
        /// WordToGmail.exe                 the small sign-in / sign-out window
        /// WordToGmail.exe --send FOLDER   create a Gmail draft from an outbox folder (started by the DLL in Word)
        /// WordToGmail.exe --signout       sign out without showing a window (used by the uninstaller)
        /// </summary>
        [STAThread]
        static int Main(string[] args)
        {
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try
            {
                Outbox.DeleteLeftovers();
                if (args.Length == 0)
                {
                    Application.Run(new MainForm());
                    return 0;
                }
                if (args.Length == 2 && args[0] == "--send")
                {
                    string folder = Outbox.Validate(args[1]);
                    bool done = Ui.RunWithProgress("Preparing your document…",
                        (status, cancel) => SendAsync(folder, status, cancel),
                        "\n\nNothing was sent. You can try again from Word.");
                    return done ? 0 : 1;
                }
                if (args.Length == 1 && args[0] == "--signout")
                {
                    // 3 tells the uninstaller that Google could not be reached to cancel the permission.
                    return Task.Run(() => GoogleAuth.SignOutAsync(CancellationToken.None)).GetAwaiter().GetResult() ? 0 : 3;
                }
                Ui.Show("This program is started by Word. To sign in or out, open \"Word to Gmail\" from the Start menu.", MessageBoxIcon.Information);
                return 2;
            }
            catch (Exception ex)
            {
                Ui.ShowError(ex);
                return 1;
            }
        }

        /// <summary>Folder from Word -> draft in Gmail -> browser. The private copy is removed whatever happens.</summary>
        static async Task SendAsync(string folder, IProgress<string> status, CancellationToken cancel)
        {
            try
            {
                MailRequest mail = MailRequest.Load(folder);
                // Word proposes the file name as the subject. The subject is left empty instead,
                // for the person to write; the attachment keeps its file name.
                mail.Subject = "";

                long total = 0;
                foreach (Attachment attachment in mail.Attachments) total += attachment.Size;
                if (total > MaxAttachmentBytes)
                    throw new UserMessageException(string.Format(
                        "This document is {0:0.#} MB. Gmail only accepts attachments up to 25 MB, so it cannot be emailed this way.",
                        total / 1e6));

                Session session = await GoogleAuth.GetSessionAsync(status, cancel);
                mail.SignatureHtml = await Gmail.GetSignatureAsync(session.AccessToken, cancel);

                status.Report("Creating your Gmail message…");
                string draftThread;
                // Built off the window's thread, so a large document does not freeze the window.
                using (MemoryStream email = await Task.Run(() => MimeBuilder.Build(mail), cancel))
                    draftThread = await Gmail.CreateDraftAsync(session.AccessToken, email, cancel);

                status.Report("Opening Gmail…");
                try
                {
                    // Windows only lets the program in front hand the front to another one. So: come
                    // to the front, open the browser, and stay until the browser has taken over.
                    // Leaving at once would put Word back in front and the browser behind it.
                    Ui.ComeToFront();
                    Browser.Open(Gmail.DraftUrl(session.Email, draftThread));
                    await Ui.WaitForAnotherWindowAsync(TimeSpan.FromSeconds(6));
                }
                catch (UserMessageException ex)
                {
                    // The draft exists, so this is not a failure: say where it is rather than "try again".
                    Ui.Show(ex.Message + "\n\nYour message is saved: open Gmail and look in Drafts.", MessageBoxIcon.Information);
                }
            }
            finally
            {
                Outbox.Delete(folder);
            }
        }
    }
}
