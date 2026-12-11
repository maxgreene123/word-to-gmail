using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace WordToGmail
{
    sealed class Attachment
    {
        public readonly string Path, FileName;
        public readonly long Size;

        public Attachment(string path)
        {
            Path = path;
            FileName = System.IO.Path.GetFileName(path);
            Size = new FileInfo(path).Length;
        }
    }

    /// <summary>One "send this" request, as left in the outbox folder by the DLL inside Word.</summary>
    sealed class MailRequest
    {
        public string Subject = "", Body = "";
        public List<string> To = new List<string>(), Cc = new List<string>(), Bcc = new List<string>();
        public List<Attachment> Attachments = new List<Attachment>();

        public static MailRequest Load(string folder)
        {
            var mail = new MailRequest
            {
                Subject = ReadText(folder, "subject.txt").Trim(),
                Body = ReadText(folder, "body.txt"),
                To = Addresses.Clean(ReadText(folder, "to.txt").Split('\n')),
                Cc = Addresses.Clean(ReadText(folder, "cc.txt").Split('\n')),
                Bcc = Addresses.Clean(ReadText(folder, "bcc.txt").Split('\n')),
            };
            for (int i = 0; ; i++)
            {
                string sub = Path.Combine(folder, "a" + i);
                if (!Directory.Exists(sub)) break;
                string[] files = Directory.GetFiles(sub);
                if (files.Length != 1) throw new UserMessageException("The document could not be prepared. Please try again from Word.");
                mail.Attachments.Add(new Attachment(files[0]));
            }
            return mail;
        }

        static string ReadText(string folder, string name)
        {
            string path = Path.Combine(folder, name);
            return File.Exists(path) ? File.ReadAllText(path, Encoding.UTF8) : "";
        }
    }

    static class Outbox
    {
        /// <summary>Accepts only a folder directly inside this user's own outbox; returns its full path.</summary>
        public static string Validate(string folder)
        {
            string full = Path.GetFullPath(folder).TrimEnd('\\');
            if (!string.Equals(Path.GetDirectoryName(full), AppPaths.OutboxFolder, StringComparison.OrdinalIgnoreCase) || !Directory.Exists(full))
                throw new UserMessageException("There is no document to send. Please try again from Word.");
            return full;
        }

        /// <summary>Removes the private copy of the document. Failing to do so must never hide the real outcome.</summary>
        public static void Delete(string folder)
        {
            try { Directory.Delete(folder, true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        /// <summary>Clears out copies left behind by a run that was interrupted (a day old or more).</summary>
        public static void DeleteLeftovers()
        {
            if (!Directory.Exists(AppPaths.OutboxFolder)) return;
            foreach (string folder in Directory.GetDirectories(AppPaths.OutboxFolder))
                if (Directory.GetCreationTimeUtc(folder) < DateTime.UtcNow.AddDays(-1)) Delete(folder);
        }
    }

    static class Addresses
    {
        // Deliberately strict: plain name@domain.tld, nothing that could smuggle in extra header text.
        static readonly Regex Pattern = new Regex(@"^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]{1,64}@[A-Za-z0-9-]{1,63}(\.[A-Za-z0-9-]{1,63})+$");

        public static bool IsValid(string address)
        {
            return address != null && address.Length <= 254 && Pattern.IsMatch(address);
        }

        /// <summary>Keeps the usable email addresses from what the calling program supplied.</summary>
        public static List<string> Clean(IEnumerable<string> raw)
        {
            var result = new List<string>();
            foreach (string item in raw)
            {
                string address = item.Trim();
                if (address.StartsWith("SMTP:", StringComparison.OrdinalIgnoreCase)) address = address.Substring(5);
                address = address.Trim(' ', '<', '>', '\'', '"');
                if (IsValid(address) && !result.Contains(address)) result.Add(address);
            }
            return result;
        }
    }
}
