using System;
using Microsoft.Win32;

namespace WordToGmail
{
    /// <summary>
    /// Turning Word to Gmail on and off. "On" means it is this Windows account's default mail
    /// program for "send as attachment"; "off" puts the previous default back, without removing
    /// anything. Uses the same registry entries as install.ps1 and uninstall.ps1, all of them
    /// under the current user's own account.
    /// </summary>
    static class Registration
    {
        const string MailKey = @"Software\Clients\Mail";
        const string ClientName = "WordToGmail";
        const string SavedKey = @"Software\WordToGmail";
        const string SavedValue = "PreviousDefaultMail";

        /// <summary>True once install.ps1 has registered the program for this account.</summary>
        public static bool IsInstalled
        {
            get { using (RegistryKey key = Registry.CurrentUser.OpenSubKey(MailKey + "\\" + ClientName)) return key != null; }
        }

        public static bool IsOn
        {
            get
            {
                using (RegistryKey mail = Registry.CurrentUser.OpenSubKey(MailKey))
                    return mail != null && string.Equals(mail.GetValue("") as string, ClientName, StringComparison.OrdinalIgnoreCase);
            }
        }

        public static void TurnOn()
        {
            if (IsOn) return;
            using (RegistryKey mail = Registry.CurrentUser.CreateSubKey(MailKey))
            using (RegistryKey saved = Registry.CurrentUser.CreateSubKey(SavedKey))
            {
                saved.SetValue(SavedValue, mail.GetValue("") as string ?? "");
                mail.SetValue("", ClientName);
            }
        }

        public static void TurnOff()
        {
            if (!IsOn) return;
            using (RegistryKey mail = Registry.CurrentUser.CreateSubKey(MailKey))
            using (RegistryKey saved = Registry.CurrentUser.OpenSubKey(SavedKey))
            {
                string previous = saved == null ? null : saved.GetValue(SavedValue) as string;
                if (string.IsNullOrEmpty(previous)) mail.DeleteValue("", false);   // back to the PC-wide default
                else mail.SetValue("", previous);
            }
        }
    }
}
