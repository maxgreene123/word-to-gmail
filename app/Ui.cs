using System;
using System.Drawing;
using System.Runtime.InteropServices;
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

        // Window layouts below are written for a normal display (100% scaling, standard text
        // size, where the system font is 16 pixels high) and multiplied up here. Going by the
        // font's real height covers both Windows settings that enlarge things: display scaling
        // (125%, 150%, 200%...) and Accessibility > Text size.
        static float scale;

        public static int Scale(int pixels)
        {
            if (scale == 0)
                using (Graphics screen = Graphics.FromHwnd(IntPtr.Zero))
                    scale = Math.Max(screen.DpiX / 96f, Font.GetHeight(screen) / 16f);
            return (int)Math.Round(pixels * scale);
        }

        /// <summary>The "working" window while one is showing.</summary>
        public static Form Progress;

        /// <summary>Puts the "working" window in front and lets the next program started take the front from it.</summary>
        public static void ComeToFront()
        {
            Form form = Progress;
            if (form == null || form.IsDisposed) return;
            form.TopMost = false;                       // so the browser can cover it
            IntPtr front = GetForegroundWindow();
            if (front != form.Handle)
            {
                // Windows refuses a plain request from a program that is not in front; joining the
                // input queue of the one that is (usually Word) makes the request acceptable.
                uint unused, other = GetWindowThreadProcessId(front, out unused), mine = GetCurrentThreadId();
                bool joined = other != 0 && other != mine && AttachThreadInput(mine, other, true);
                BringWindowToTop(form.Handle);
                SetForegroundWindow(form.Handle);
                if (joined) AttachThreadInput(mine, other, false);
            }
            AllowSetForegroundWindow(-1);               // -1: any program may take the front next
        }

        /// <summary>Waits until a window of another program is in front, or the time is up.</summary>
        public static async Task WaitForAnotherWindowAsync(TimeSpan limit)
        {
            uint me = (uint)System.Diagnostics.Process.GetCurrentProcess().Id;
            DateTime end = DateTime.UtcNow + limit;
            while (DateTime.UtcNow < end)
            {
                await Task.Delay(100);
                uint owner;
                IntPtr front = GetForegroundWindow();
                if (front != IntPtr.Zero && GetWindowThreadProcessId(front, out owner) != 0 && owner != me) return;
            }
        }

        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr window);
        [DllImport("user32.dll")] static extern bool AllowSetForegroundWindow(int processId);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
        [DllImport("user32.dll")] static extern bool AttachThreadInput(uint thread, uint attachTo, bool attach);
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();

        public static Point At(int x, int y) { return new Point(Scale(x), Scale(y)); }
        public static Size Area(int width, int height) { return new Size(Scale(width), Scale(height)); }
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
            AutoScaleMode = AutoScaleMode.None;
            ClientSize = Ui.Area(440, 150);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;

            label = new Label { Text = text, Location = Ui.At(20, 18), Size = Ui.Area(400, 48) };
            var bar = new ProgressBar { Style = ProgressBarStyle.Marquee, Location = Ui.At(20, 72), Size = Ui.Area(400, 18) };
            var button = new Button { Text = "Cancel", Location = Ui.At(330, 106), Size = Ui.Area(90, 30) };
            button.Click += (sender, e) => Close();
            Controls.AddRange(new Control[] { label, bar, button });
            CancelButton = button;
        }

        protected override async void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Ui.Progress = this;
            Activate();
            // Always-on-top only long enough to appear in front of Word; after that it must not
            // sit over the browser while the person signs in to Google.
            var front = new System.Windows.Forms.Timer { Interval = 1500 };
            front.Tick += (sender, args) => { front.Dispose(); if (!IsDisposed) TopMost = false; };
            front.Start();
            try
            {
                await work(new Progress<string>(text => label.Text = text), cancel.Token);
            }
            catch (Exception ex)
            {
                Error = ex;
            }
            finished = true;
            Ui.Progress = null;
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

    /// <summary>The window shown when the program is opened from the Start menu: sign in or out, turn on or off.</summary>
    sealed class MainForm : Form
    {
        readonly Label account, power, note;
        readonly Button signIn, signOut, turnOn, turnOff;

        public MainForm()
        {
            Text = Ui.Title;
            Font = Ui.Font;
            AutoScaleMode = AutoScaleMode.None;
            ClientSize = Ui.Area(460, 312);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            var bold = new Font(Ui.Font, FontStyle.Bold);

            var help = new Label
            {
                Text = "In Word, choose Share, then \"Attach a copy instead\".\n" +
                       "A new Gmail message opens in your browser with the document attached, ready to address and send.",
                Location = Ui.At(20, 18),
                Size = Ui.Area(420, 66),
            };

            account = new Label { Location = Ui.At(20, 98), Size = Ui.Area(420, 22), Font = bold };
            signIn = new Button { Text = "Sign in to Gmail", Location = Ui.At(20, 124), Size = Ui.Area(150, 30) };
            signOut = new Button { Text = "Sign out", Location = Ui.At(20, 124), Size = Ui.Area(150, 30) };

            power = new Label { Location = Ui.At(20, 176), Size = Ui.Area(420, 22), Font = bold };
            turnOn = new Button { Text = "Turn on", Location = Ui.At(20, 202), Size = Ui.Area(150, 30) };
            turnOff = new Button { Text = "Turn off", Location = Ui.At(20, 202), Size = Ui.Area(150, 30) };

            note = new Label { Location = Ui.At(20, 250), Size = Ui.Area(310, 50) };
            var close = new Button { Text = "Close", Location = Ui.At(350, 266), Size = Ui.Area(90, 30) };

            signIn.Click += (sender, e) =>
            {
                Ui.RunWithProgress("Opening your browser\u2026", (progress, cancel) => GoogleAuth.SignInAsync(progress, cancel));
                Activate();
                ShowState("");
            };
            signOut.Click += (sender, e) =>
            {
                bool cancelled = true;
                Ui.RunWithProgress("Signing out\u2026", async (progress, cancel) => cancelled = await GoogleAuth.SignOutAsync(cancel));
                ShowState(cancelled
                    ? "Signed out. Google has cancelled this PC's permission."
                    : "Signed out on this PC. Google could not be reached: to cancel the permission, visit myaccount.google.com/connections");
            };
            turnOn.Click += (sender, e) => Switch(Registration.TurnOn);
            turnOff.Click += (sender, e) => Switch(Registration.TurnOff);
            close.Click += (sender, e) => Close();

            Controls.AddRange(new Control[] { help, account, signIn, signOut, power, turnOn, turnOff, note, close });
            AcceptButton = close;
            ShowState("");
        }

        void Switch(Action change)
        {
            try
            {
                change();
                ShowState("If Word is open, close it and open it again for this to take effect.");
            }
            catch (Exception ex) when (ex is UnauthorizedAccessException || ex is System.Security.SecurityException || ex is System.IO.IOException)
            {
                Ui.ShowError(new UserMessageException("Windows did not allow the setting to be changed.", ex));
            }
        }

        void ShowState(string message)
        {
            string email = TokenStore.Email;
            account.Text = email != null ? "Signed in as " + email : "Not signed in yet.";
            signIn.Visible = email == null;
            signOut.Visible = email != null;

            bool installed = Registration.IsInstalled, on = Registration.IsOn;
            power.Text = !installed ? "Not installed for this Windows account yet. Run Install.cmd."
                : on ? "On: Word sends attached copies to Gmail."
                : "Off: Word uses the mail program it used before.";
            turnOn.Visible = installed && !on;
            turnOff.Visible = installed && on;
            note.Text = message != "" || email == null || TokenStore.CanReadSignature ? message
                : "To have your Gmail signature added to messages: sign out, then sign in again.";
        }
    }
}
