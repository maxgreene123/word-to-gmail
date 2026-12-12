using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace WordToGmail.Tests
{
    /// <summary>
    /// Plain checks with no test framework: build.ps1 compiles this together with the
    /// app's own source files and runs it. Exit code 0 means everything passed.
    /// </summary>
    static class Tests
    {
        static int failures;

        static int Main()
        {
            Run("addresses", TestAddresses);
            Run("header text", TestHeaderText);
            Run("email with attachments", TestEmail);
            Run("outbox folder check", TestOutboxValidation);
            Run("request folder", TestRequestFolder);
            Run("draft link", TestDraftUrl);
            Run("signature", TestSignature);
            Run("browser allow-list", TestBrowserAllowList);
            Run("sign-in challenge", TestChallenge);
            Console.WriteLine(failures == 0 ? "All tests passed." : failures + " test(s) FAILED.");
            return failures == 0 ? 0 : 1;
        }

        static void TestAddresses()
        {
            List<string> clean = Addresses.Clean(new[]
            {
                "SMTP:anna@example.com", " <bob@firm.co.uk> ", "'carol@example.org'", "anna@example.com",
                "", "not an address", "evil@example.com\r\nBcc: spy@example.net", "a@b", "x@@example.com",
            });
            Equal("anna@example.com|bob@firm.co.uk|carol@example.org", string.Join("|", clean));
        }

        static void TestHeaderText()
        {
            Equal("Lease agreement (final).docx", MimeBuilder.HeaderText("Lease agreement (final).docx"));
            // Line breaks must never survive: they would let a document name add its own headers.
            Equal("Hello  Bcc: spy@example.net", MimeBuilder.HeaderText("Hello\r\nBcc: spy@example.net"));

            string original = "Vertrag \u00fcber die Zusammenarbeit \u2013 \u5951\u7d04\u66f8 \U0001F4C4 " + new string('\u00e9', 80);
            string encoded = MimeBuilder.HeaderText(original);
            foreach (string word in encoded.Split(new[] { "\r\n " }, StringSplitOptions.None))
            {
                True(word.Length <= 75, "encoded word too long: " + word.Length);
                True(Regex.IsMatch(word, @"^=\?UTF-8\?B\?[A-Za-z0-9+/=]+\?=$"), "bad encoded word: " + word);
            }
            Equal(original, DecodeWords(encoded));
        }

        static void TestEmail()
        {
            string folder = NewTempFolder();
            try
            {
                var random = new Random(1);
                byte[] first = new byte[200000], second = new byte[1];
                random.NextBytes(first);
                string plainName = Path.Combine(folder, "Smith v. Jones - Motion.docx");
                string accentName = Path.Combine(folder, "R\u00e9sum\u00e9 \u5951\u7d04.pdf");
                File.WriteAllBytes(plainName, first);
                File.WriteAllBytes(accentName, second);

                var mail = new MailRequest { Subject = "Smith v. Jones", Body = "Please see attached.\nRegards" };
                mail.To.Add("anna@example.com");
                mail.To.Add("bob@example.com");
                mail.Cc.Add("carol@example.com");
                mail.Attachments.Add(new Attachment(plainName));
                mail.Attachments.Add(new Attachment(accentName));

                byte[] bytes;
                using (MemoryStream stream = MimeBuilder.Build(mail)) bytes = stream.ToArray();
                foreach (byte b in bytes) if (b > 126) { True(false, "non-ASCII byte in email"); break; }
                string text = Encoding.ASCII.GetString(bytes);
                foreach (string line in text.Split(new[] { "\r\n" }, StringSplitOptions.None))
                    True(line.Length <= 998, "line too long");
                True(!Regex.IsMatch(text, "(?<!\r)\n"), "bare line feed");

                Match boundary = Regex.Match(text, "boundary=\"([^\"]+)\"");
                True(boundary.Success, "no boundary");
                string[] parts = text.Split(new[] { "--" + boundary.Groups[1].Value }, StringSplitOptions.None);
                Equal(5, parts.Length);                       // headers, body, 2 attachments, closing "--"
                Equal("--\r\n", parts[4]);

                True(parts[0].Contains("To: anna@example.com,\r\n bob@example.com\r\n"), "To header");
                True(parts[0].Contains("Cc: carol@example.com\r\n"), "Cc header");
                True(!parts[0].Contains("Bcc:"), "unexpected Bcc header");
                True(!parts[0].Contains("From:"), "From must be left to Gmail");
                True(parts[0].Contains("Subject: Smith v. Jones\r\n"), "Subject header");

                Equal("Please see attached.\r\nRegards", Encoding.UTF8.GetString(PartBody(parts[1])));

                True(parts[2].Contains("Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document;"), "docx type");
                True(parts[2].Contains("filename=\"Smith v. Jones - Motion.docx\""), "plain file name");
                Equal(Convert.ToBase64String(first), Convert.ToBase64String(PartBody(parts[2])));

                True(parts[3].Contains("Content-Type: application/pdf;"), "pdf type");
                Match name = Regex.Match(parts[3], "filename=\"([^\"]+)\"");
                Equal("R\u00e9sum\u00e9 \u5951\u7d04.pdf", DecodeWords(name.Groups[1].Value));
                Equal(1, PartBody(parts[3]).Length);
            }
            finally
            {
                Directory.Delete(folder, true);
            }
        }

        static void TestOutboxValidation()
        {
            string inside = Path.Combine(AppPaths.OutboxFolder, "test-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(inside);
            try
            {
                Equal(inside, Outbox.Validate(inside + "\\"));
                Throws(() => Outbox.Validate(Path.Combine(inside, "..", "..")));                  // the data folder itself
                Throws(() => Outbox.Validate(AppPaths.OutboxFolder));
                Throws(() => Outbox.Validate(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)));
                Throws(() => Outbox.Validate(Path.Combine(AppPaths.OutboxFolder, "does-not-exist")));
                Throws(() => Outbox.Validate(Path.Combine(inside, "sub")));
            }
            finally
            {
                Directory.Delete(inside, true);
            }
        }

        static void TestRequestFolder()
        {
            string folder = NewTempFolder();
            try
            {
                var utf8 = new UTF8Encoding(false);
                File.WriteAllText(Path.Combine(folder, "subject.txt"), "Vertrag \u00fc\n", utf8);
                File.WriteAllText(Path.Combine(folder, "body.txt"), "line one\r\nline two", utf8);
                File.WriteAllText(Path.Combine(folder, "to.txt"), "SMTP:anna@example.com\nbob@example.com\n", utf8);
                Directory.CreateDirectory(Path.Combine(folder, "a0"));
                Directory.CreateDirectory(Path.Combine(folder, "a1"));
                File.WriteAllText(Path.Combine(folder, "a0", "one.docx"), "1");
                File.WriteAllText(Path.Combine(folder, "a1", "two.pdf"), "22");

                MailRequest mail = MailRequest.Load(folder);
                Equal("Vertrag \u00fc", mail.Subject);
                Equal("line one\r\nline two", mail.Body);
                Equal("anna@example.com|bob@example.com", string.Join("|", mail.To));
                Equal(0, mail.Cc.Count);
                Equal(2, mail.Attachments.Count);
                Equal("one.docx", mail.Attachments[0].FileName);
                Equal(2L, mail.Attachments[1].Size);

                File.WriteAllText(Path.Combine(folder, "a1", "extra.txt"), "x");
                Throws(() => MailRequest.Load(folder));          // exactly one file per attachment folder
            }
            finally
            {
                Directory.Delete(folder, true);
            }
        }

        static void TestDraftUrl()
        {
            // A real pair of ids and the code Gmail itself showed for that draft.
            const string token = "CqMvqmcrfQLVcDMHlFCgzvWpcdxmvKVQVmkXDqwPkFkQjHltWvZVMXFRFWFPfTqwxMptXhlTSvB";
            Equal(token, Gmail.ComposeToken("1a26785e4a93f620", "r-3510176454646271542"));
            const string drafts = "https://mail.google.com/mail/u/?authuser=anna%40example.com#drafts";
            Equal(drafts + "?compose=" + token, Gmail.DraftUrl("anna@example.com",
                new Draft { Id = "r-3510176454646271542", MessageId = "1a26785e4a93f620", ThreadId = "1a26785e4a93f620" }));

            // An unexpected draft id: fall back to the older link with the plain message id.
            Equal(drafts + "?compose=18c2f0a9b3d4e5f6", Gmail.DraftUrl("anna@example.com",
                new Draft { Id = "something-new", MessageId = "18c2f0a9b3d4e5f6", ThreadId = "18c2f0a9b3d4e5f6" }));
            // Anything that is not a plain id is left out of the link altogether.
            Equal(drafts, Gmail.DraftUrl("anna@example.com",
                new Draft { Id = "r-1&x=y", MessageId = "abc&next=https://evil.example", ThreadId = "zz" }));
            Equal(drafts, Gmail.DraftUrl("anna@example.com", new Draft()));
        }

        static void TestSignature()
        {
            // Which signature is used: the default "send mail as" address, else the primary one.
            var primary = new Dictionary<string, object> { { "sendAsEmail", "a@example.com" }, { "isPrimary", true }, { "signature", "<div>Primary</div>" } };
            var other = new Dictionary<string, object> { { "sendAsEmail", "b@example.com" }, { "isDefault", true }, { "signature", "<div>Default</div>" } };
            var none = new Dictionary<string, object> { { "sendAsEmail", "c@example.com" }, { "isPrimary", true }, { "signature", "" } };
            Equal("<div>Default</div>", Gmail.PickSignature(new Dictionary<string, object> { { "sendAs", new object[] { primary, other } } }));
            Equal("<div>Primary</div>", Gmail.PickSignature(new Dictionary<string, object> { { "sendAs", new object[] { primary } } }));
            Equal(null, Gmail.PickSignature(new Dictionary<string, object> { { "sendAs", new object[] { none } } }));
            Equal(null, Gmail.PickSignature(new Dictionary<string, object>()));
            Equal(null, Gmail.PickSignature(Json.Parse("{\"sendAs\":\"unexpected\"}")));
            Equal("<b>J</b>", Gmail.PickSignature(Json.Parse("{\"sendAs\":[{\"isPrimary\":true,\"isDefault\":true,\"signature\":\"<b>J</b>\"}]}")));

            const string signature = "<div><b>Jane Doe</b></div><div>Doe &amp; Partners<br>Tel: 555-0100</div>";
            Equal("Jane Doe\r\nDoe & Partners\r\nTel: 555-0100", MimeBuilder.PlainText(signature));
            string html = MimeBuilder.Html("a < b\r\nnext", signature);
            True(html.Contains("<div>a &lt; b<br>next</div>"), "message text must be escaped: " + html);
            True(html.Contains("class=\"gmail_signature\" data-smartmail=\"gmail_signature\">" + signature + "</div>"), "signature block");

            // A whole email with a signature: plain and formatted text first, then the attachment.
            string folder = NewTempFolder();
            try
            {
                string file = Path.Combine(folder, "doc.docx");
                File.WriteAllBytes(file, new byte[] { 1, 2, 3 });
                var mail = new MailRequest { Subject = "s", Body = "", SignatureHtml = signature };
                mail.Attachments.Add(new Attachment(file));
                string text;
                using (MemoryStream stream = MimeBuilder.Build(mail)) text = Encoding.ASCII.GetString(stream.ToArray());
                string outer = Regex.Match(text, "multipart/mixed; boundary=\"([^\"]+)\"").Groups[1].Value;
                string inner = Regex.Match(text, "multipart/alternative; boundary=\"([^\"]+)\"").Groups[1].Value;
                True(outer.Length > 0 && inner.Length > 0 && outer != inner, "two different boundaries");
                string[] parts = text.Split(new[] { "--" + outer }, StringSplitOptions.None);
                Equal(4, parts.Length);                       // headers, text block, attachment, closing
                string[] texts = parts[1].Split(new[] { "--" + inner }, StringSplitOptions.None);
                Equal(4, texts.Length);                       // block header, plain, formatted, closing
                True(texts[1].Contains("Content-Type: text/plain; charset=UTF-8"), "plain part");
                Equal("\r\n\r\n-- \r\nJane Doe\r\nDoe & Partners\r\nTel: 555-0100", Encoding.UTF8.GetString(PartBody(texts[1])));
                True(texts[2].Contains("Content-Type: text/html; charset=UTF-8"), "formatted part");
                Equal(MimeBuilder.Html("", signature), Encoding.UTF8.GetString(PartBody(texts[2])));
                Equal(3, PartBody(parts[2]).Length);
            }
            finally
            {
                Directory.Delete(folder, true);
            }
        }

        static void TestBrowserAllowList()
        {
            Throws(() => Browser.Open("https://example.com/"));
            Throws(() => Browser.Open("https://mail.google.com.example.com/"));
            Throws(() => Browser.Open("C:\\Windows\\System32\\calc.exe"));
            Throws(() => Browser.Open("http://mail.google.com/"));
        }

        static void TestChallenge()
        {
            // The worked example from RFC 7636, appendix B.
            Equal("E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM",
                GoogleAuth.Challenge("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk"));
        }

        // ---------- helpers ----------

        static byte[] PartBody(string part)
        {
            int start = part.IndexOf("\r\n\r\n", StringComparison.Ordinal);
            return Convert.FromBase64String(part.Substring(start + 4));
        }

        static string DecodeWords(string encoded)
        {
            var bytes = new List<byte>();
            foreach (Match word in Regex.Matches(encoded, @"=\?UTF-8\?B\?([A-Za-z0-9+/=]+)\?="))
                bytes.AddRange(Convert.FromBase64String(word.Groups[1].Value));
            return Encoding.UTF8.GetString(bytes.ToArray());
        }

        static string NewTempFolder()
        {
            string folder = Path.Combine(Path.GetTempPath(), "WordToGmailTests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            return folder;
        }

        static void Run(string name, Action test)
        {
            int before = failures;
            try { test(); }
            catch (Exception ex) { failures++; Console.WriteLine("  " + ex.GetType().Name + ": " + ex.Message); }
            Console.WriteLine((failures == before ? "ok    " : "FAIL  ") + name);
        }

        static void True(bool condition, string message)
        {
            if (!condition) { failures++; Console.WriteLine("  failed: " + message); }
        }

        static void Equal<T>(T expected, T actual)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
            {
                failures++;
                Console.WriteLine("  expected: " + expected + "\n  actual:   " + actual);
            }
        }

        static void Throws(Action action)
        {
            try { action(); }
            catch (Exception) { return; }
            failures++;
            Console.WriteLine("  expected an error but there was none");
        }
    }
}
