using System;
using System.Drawing;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace WordToGmail
{
    static class Ui
    {
        public const string Title = "Word to Gmail";

        /// <summary>Shows a small "working" window while the task runs. Returns true if it finished.</summary>
        public static bool RunWithProgress(string text, Func<IProgress<string>, CancellationToken, Task> work, string onFailure = "")
        {
            using (var form = new ProgressForm(text, work))
            {
                form.ShowDialog();
                if (form.Error == null) return true;
                if (!(form.Error is OperationCanceledException)) ShowError(form.Error, onFailure);
                return false;
            }
        }

        public static void ShowError(Exception error, string suffix = "")
        {
            string text = error is UserMessageException ? error.Message
                : error is GoogleException ? "Google reported a problem:\n\n" + error.Message
                : "Something went wrong.\n\nDetails: " + error.Message;
            Show(text + suffix, MessageBoxIcon.Warning);
        }

        public static void Show(string text, MessageBoxIcon icon)
        {
            // An invisible always-on-top owner keeps the message from hiding behind Word.
            using (var owner = new Form { TopMost = true, ShowInTaskbar = false, StartPosition = FormStartPosition.CenterScreen })
                MessageBox.Show(owner, text, Title, MessageBoxButtons.OK, icon);
        }

        public static Font Font { get { return SystemFonts.MessageBoxFont; } }
    }

    /// <summary>"Creating your Gmail draft..." with a Cancel button.</summary>
    sealed class ProgressForm : Form
    {
        readonly Func<IProgress<string>, CancellationToken, Task> work;
        readonly CancellationTokenSource cancel = new CancellationTokenSource();
        readonly Label label;
        bool finished;

        public Exception Error;

        public ProgressForm(string text, Func<IProgress<string>, CancellationToken, Task> work)
        {
            this.work = work;
            Text = Ui.Title;
            Font = Ui.Font;
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(440, 150);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;

            label = new Label { Text = text, Location = new Point(20, 18), Size = new Size(400, 48) };
            var bar = new ProgressBar { Style = ProgressBarStyle.Marquee, Location = new Point(20, 72), Size = new Size(400, 18) };
            var button = new Button { Text = "Cancel", Location = new Point(330, 106), Size = new Size(90, 30) };
            button.Click += (sender, e) => Close();
            Controls.AddRange(new Control[] { label, bar, button });
            CancelButton = button;
        }

        protected override async void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Activate();
            try
            {
                await work(new Progress<string>(text => label.Text = text), cancel.Token);
            }
            catch (Exception ex)
            {
                Error = ex;
            }
            finished = true;
            Close();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // Closing early means "cancel": ask the task to stop and wait for it to say so.
            if (!finished)
            {
                cancel.Cancel();
                label.Text = "Cancelling…";
                e.Cancel = true;
            }
            base.OnFormClosing(e);
        }
    }

    /// <summary>The window shown when the program is opened from the Start menu.</summary>
    sealed class MainForm : Form
    {
        readonly Label status;
        readonly Button signIn, signOut;

        public MainForm()
        {
            Text = Ui.Title;
            Font = Ui.Font;
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(460, 210);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;

            var help = new Label
            {
                Text = "In Word, choose Share, then \"Attach a copy instead\".\n" +
                       "A new Gmail message opens in your browser with the document attached, ready to address and send.",
                Location = new Point(20, 18),
                Size = new Size(420, 70),
            };
            status = new Label { Location = new Point(20, 98), Size = new Size(420, 44), Font = new Font(Ui.Font, FontStyle.Bold) };
            signIn = new Button { Text = "Sign in to Gmail", Location = new Point(20, 158), Size = new Size(150, 32) };
            signOut = new Button { Text = "Sign out", Location = new Point(20, 158), Size = new Size(150, 32) };
            var close = new Button { Text = "Close", Location = new Point(350, 158), Size = new Size(90, 32) };

            signIn.Click += (sender, e) =>
            {
                Ui.RunWithProgress("Opening your browser…", (progress, cancel) => GoogleAuth.SignInAsync(progress, cancel));
                Activate();
                ShowStatus(null);
            };
            signOut.Click += (sender, e) =>
            {
                Ui.RunWithProgress("Signing out…", (progress, cancel) => GoogleAuth.SignOutAsync());
                ShowStatus("Signed out. This PC can no longer create Gmail drafts until you sign in again.");
            };
            close.Click += (sender, e) => Close();

            Controls.AddRange(new Control[] { help, status, signIn, signOut, close });
            AcceptButton = close;
            ShowStatus(null);
        }

        void ShowStatus(string message)
        {
            string email = TokenStore.Email;
            status.Text = message ?? (email != null ? "Signed in as " + email : "Not signed in yet.");
            signIn.Visible = email == null;
            signOut.Visible = email != null;
        }
    }
}
