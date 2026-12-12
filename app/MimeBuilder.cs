using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace WordToGmail
{
    /// <summary>Turns a request into the standard text form of an email (MIME), which is what Gmail accepts.</summary>
    static class MimeBuilder
    {
        static readonly Dictionary<string, string> ContentTypes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
            { ".docm", "application/vnd.ms-word.document.macroEnabled.12" },
            { ".doc", "application/msword" },
            { ".dotx", "application/vnd.openxmlformats-officedocument.wordprocessingml.template" },
            { ".rtf", "application/rtf" },
            { ".odt", "application/vnd.oasis.opendocument.text" },
            { ".pdf", "application/pdf" },
            { ".xps", "application/vnd.ms-xpsdocument" },
            { ".txt", "text/plain" },
            { ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
            { ".pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation" },
        };

        public static MemoryStream Build(MailRequest mail)
        {
            string boundary = "wordtogmail_" + Guid.NewGuid().ToString("N");
            var output = new MemoryStream();
            var text = new StringBuilder();

            text.Append("MIME-Version: 1.0\r\n");
            AppendAddresses(text, "To", mail.To);
            AppendAddresses(text, "Cc", mail.Cc);
            AppendAddresses(text, "Bcc", mail.Bcc);
            text.Append("Subject: ").Append(HeaderText(mail.Subject)).Append("\r\n");
            text.Append("Content-Type: multipart/mixed; boundary=\"").Append(boundary).Append("\"\r\n\r\n");

            string body = mail.Body.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", "\r\n");
            text.Append("--").Append(boundary).Append("\r\n");
            if (string.IsNullOrEmpty(mail.SignatureHtml))
            {
                AppendTextPart(text, "text/plain", body);
            }
            else
            {
                // With a signature the message text is given twice, as email requires: once plain
                // and once formatted. Gmail shows the formatted one.
                string inner = "wordtogmail_text_" + Guid.NewGuid().ToString("N");
                text.Append("Content-Type: multipart/alternative; boundary=\"").Append(inner).Append("\"\r\n\r\n");
                text.Append("--").Append(inner).Append("\r\n");
                AppendTextPart(text, "text/plain", body + "\r\n\r\n-- \r\n" + PlainText(mail.SignatureHtml));
                text.Append("--").Append(inner).Append("\r\n");
                AppendTextPart(text, "text/html", Html(body, mail.SignatureHtml));
                text.Append("--").Append(inner).Append("--\r\n");
            }
            Flush(output, text);

            foreach (Attachment attachment in mail.Attachments)
            {
                if (!ContentTypes.TryGetValue(Path.GetExtension(attachment.FileName), out string type))
                    type = "application/octet-stream";
                string name = QuotedParameter(attachment.FileName);
                text.Append("--").Append(boundary).Append("\r\n");
                text.Append("Content-Type: ").Append(type).Append(";\r\n name=").Append(name).Append("\r\n");
                text.Append("Content-Disposition: attachment;\r\n filename=").Append(name).Append("\r\n");
                text.Append("Content-Transfer-Encoding: base64\r\n\r\n");
                text.Append(Base64(File.ReadAllBytes(attachment.Path))).Append("\r\n");
                Flush(output, text);
            }

            text.Append("--").Append(boundary).Append("--\r\n");
            Flush(output, text);
            output.Position = 0;
            return output;
        }

        static void AppendTextPart(StringBuilder text, string type, string content)
        {
            text.Append("Content-Type: ").Append(type).Append("; charset=UTF-8\r\n");
            text.Append("Content-Transfer-Encoding: base64\r\n\r\n");
            text.Append(Base64(Encoding.UTF8.GetBytes(content))).Append("\r\n");
        }

        /// <summary>
        /// The message as Gmail's own editor would lay it out: the text, an empty line to type
        /// on, then the signature marked the way Gmail marks it, so that Gmail treats it as the
        /// signature (and can swap it if another one is chosen in the message window).
        /// </summary>
        public static string Html(string body, string signatureHtml)
        {
            string bodyHtml = WebUtility.HtmlEncode(body).Replace("\r\n", "<br>");
            return "<div dir=\"ltr\"><div>" + (bodyHtml.Length > 0 ? bodyHtml : "<br>") + "</div><div><br></div>"
                + "<span class=\"gmail_signature_prefix\">-- </span><br>"
                + "<div dir=\"ltr\" class=\"gmail_signature\" data-smartmail=\"gmail_signature\">" + signatureHtml + "</div></div>";
        }

        /// <summary>A readable plain-text version of the signature for mail programs that do not show formatting.</summary>
        public static string PlainText(string html)
        {
            string text = Regex.Replace(html, @"<\s*(br|/div|/p|/tr|/li|/h[1-6])\b[^>]*>", "\n", RegexOptions.IgnoreCase);
            text = WebUtility.HtmlDecode(Regex.Replace(text, "<[^>]+>", ""));
            text = Regex.Replace(text.Replace("\r", ""), @"[ \t\u00a0]*\n[ \t\u00a0]*", "\n");
            return Regex.Replace(text, "\n{3,}", "\n\n").Trim().Replace("\n", "\r\n");
        }

        static void AppendAddresses(StringBuilder text, string header, List<string> addresses)
        {
            if (addresses.Count > 0)
                text.Append(header).Append(": ").Append(string.Join(",\r\n ", addresses)).Append("\r\n");
        }

        /// <summary>
        /// Makes text safe for an email header: line breaks and control characters are removed
        /// (so nothing can add headers of its own) and non-English text is encoded per RFC 2047.
        /// </summary>
        public static string HeaderText(string value)
        {
            string clean = WithoutControlCharacters(value);
            return IsPlain(clean) ? clean : string.Join("\r\n ", EncodedWords(clean));
        }

        /// <summary>A file name as a quoted header value.</summary>
        static string QuotedParameter(string value)
        {
            string clean = WithoutControlCharacters(value);
            return "\"" + (IsPlain(clean)
                ? clean.Replace("\\", "\\\\").Replace("\"", "\\\"")
                : string.Join("\r\n ", EncodedWords(clean))) + "\"";
        }

        static string WithoutControlCharacters(string value)
        {
            var clean = new StringBuilder();
            foreach (char c in value ?? "") clean.Append(char.IsControl(c) ? ' ' : c);
            return clean.ToString();
        }

        /// <summary>True when the text can go into a header exactly as it is.</summary>
        static bool IsPlain(string value)
        {
            foreach (char c in value) if (c > 126) return false;
            return value.Length <= 900;
        }

        /// <summary>Splits text into "=?UTF-8?B?...?=" pieces of legal length without cutting a character in half.</summary>
        static List<string> EncodedWords(string value)
        {
            var words = new List<string>();
            var chunk = new StringBuilder();
            TextElementEnumerator elements = StringInfo.GetTextElementEnumerator(value);
            while (elements.MoveNext())
            {
                string element = (string)elements.Current;
                if (chunk.Length > 0 && Encoding.UTF8.GetByteCount(chunk.ToString() + element) > 39)
                {
                    words.Add(EncodedWord(chunk.ToString()));
                    chunk.Clear();
                }
                chunk.Append(element);
            }
            if (chunk.Length > 0 || words.Count == 0) words.Add(EncodedWord(chunk.ToString()));
            return words;
        }

        static string EncodedWord(string value)
        {
            return "=?UTF-8?B?" + Convert.ToBase64String(Encoding.UTF8.GetBytes(value)) + "?=";
        }

        static string Base64(byte[] bytes)
        {
            return Convert.ToBase64String(bytes, Base64FormattingOptions.InsertLineBreaks);
        }

        static void Flush(Stream output, StringBuilder text)
        {
            byte[] bytes = Encoding.ASCII.GetBytes(text.ToString());
            output.Write(bytes, 0, bytes.Length);
            text.Clear();
        }
    }
}
