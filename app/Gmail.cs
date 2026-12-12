using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Numerics;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace WordToGmail
{
    /// <summary>The two Gmail calls this program makes.</summary>
    static class Gmail
    {
        const string Api = "https://gmail.googleapis.com";

        /// <summary>The address of the signed-in account.</summary>
        public static async Task<string> GetEmailAsync(string accessToken, CancellationToken cancel)
        {
            var request = new HttpRequestMessage(HttpMethod.Get, Api + "/gmail/v1/users/me/profile");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            string email = (await Http.SendAsync(request, cancel)).Text("emailAddress");
            if (!Addresses.IsValid(email)) throw new UserMessageException("Google did not say which account signed in. Please try again.");
            return email;
        }

        /// <summary>
        /// The signature Gmail itself would put on a new message, as HTML. Null if there is none,
        /// or if the person did not allow reading it (the draft is then made without one).
        /// </summary>
        public static async Task<string> GetSignatureAsync(string accessToken, CancellationToken cancel)
        {
            var request = new HttpRequestMessage(HttpMethod.Get, Api + "/gmail/v1/users/me/settings/sendAs");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            try
            {
                return PickSignature(await Http.SendAsync(request, cancel));
            }
            catch (GoogleException)
            {
                return null;   // typically "insufficient permission": signed in before this was asked for
            }
        }

        /// <summary>From Gmail's list of "send mail as" addresses: the signature of the default one.</summary>
        public static string PickSignature(Dictionary<string, object> json)
        {
            object list;
            if (json == null || !json.TryGetValue("sendAs", out list) || !(list is System.Collections.IEnumerable)) return null;
            string chosen = null;
            foreach (object item in (System.Collections.IEnumerable)list)
            {
                var address = item as Dictionary<string, object>;
                if (address == null) continue;
                object flag;
                bool isDefault = address.TryGetValue("isDefault", out flag) && flag is bool && (bool)flag;
                bool isPrimary = address.TryGetValue("isPrimary", out flag) && flag is bool && (bool)flag;
                if (isDefault) { chosen = address.Text("signature"); break; }
                if (isPrimary) chosen = address.Text("signature");
            }
            return string.IsNullOrWhiteSpace(chosen) || chosen.Length > 200000 ? null : chosen;
        }

        /// <summary>Saves the finished email as a draft (it is not sent) and returns Gmail's ids for it.</summary>
        public static async Task<Draft> CreateDraftAsync(string accessToken, Stream email, CancellationToken cancel)
        {
            var request = new HttpRequestMessage(HttpMethod.Post, Api + "/upload/gmail/v1/users/me/drafts?uploadType=media");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            request.Content = new StreamContent(email);
            request.Content.Headers.ContentType = new MediaTypeHeaderValue("message/rfc822");
            Dictionary<string, object> draft = await Http.SendAsync(request, cancel);
            Dictionary<string, object> message = draft.Child("message");
            return new Draft { Id = draft.Text("id"), MessageId = message.Text("id"), ThreadId = message.Text("threadId") };
        }

        /// <summary>The Gmail page that opens the draft ready to address and send.</summary>
        public static string DraftUrl(string email, Draft draft)
        {
            string url = "https://mail.google.com/mail/u/?authuser=" + Uri.EscapeDataString(email) + "#drafts";
            string token = ComposeToken(draft.ThreadId, draft.Id);
            if (token != null) return url + "?compose=" + token;
            // Older form of the same link. Some Gmail accounts open an empty message for it,
            // so it is only used if Gmail's ids ever stop looking the way ComposeToken expects.
            return draft.MessageId != null && Regex.IsMatch(draft.MessageId, "^[0-9a-fA-F]{1,32}$")
                ? url + "?compose=" + draft.MessageId
                : url;
        }

        /// <summary>
        /// The code Gmail itself puts after "compose=" when you click a draft. It is the text
        /// "f:[thread id as a decimal number]+msg-a:[draft id]", base64-encoded and then rewritten
        /// from base 64 into a 40-letter alphabet without vowels. Returns null unless both ids
        /// have exactly the expected shape, so nothing else can ever end up in the link.
        /// </summary>
        public static string ComposeToken(string threadId, string draftId)
        {
            const string Base64Digits = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
            const string GmailDigits = "BCDFGHJKLMNPQRSTVWXZbcdfghjklmnpqrstvwxz";
            if (threadId == null || !Regex.IsMatch(threadId, "^[0-9a-fA-F]{1,16}$")) return null;
            if (draftId == null || !Regex.IsMatch(draftId, "^r-?[0-9]{1,25}$")) return null;

            string text = "f:" + Convert.ToUInt64(threadId, 16) + "+msg-a:" + draftId;
            string base64 = Convert.ToBase64String(Encoding.ASCII.GetBytes(text)).TrimEnd('=');
            BigInteger number = BigInteger.Zero;
            foreach (char digit in base64) number = number * 64 + Base64Digits.IndexOf(digit);

            var token = new StringBuilder();
            for (; number > 0; number /= 40) token.Insert(0, GmailDigits[(int)(number % 40)]);
            return token.ToString();
        }
    }

    /// <summary>Gmail's ids for a draft that was just created.</summary>
    sealed class Draft
    {
        public string Id, MessageId, ThreadId;
    }

    static class Browser
    {
        /// <summary>Opens a Google web page in the default browser.</summary>
        public static void Open(string url)
        {
            if (!url.StartsWith("https://accounts.google.com/", StringComparison.Ordinal) &&
                !url.StartsWith("https://mail.google.com/", StringComparison.Ordinal))
                throw new InvalidOperationException("Refusing to open " + url);
            try
            {
                using (Process.Start(new ProcessStartInfo(url) { UseShellExecute = true })) { }
            }
            catch (Exception ex) when (ex is System.ComponentModel.Win32Exception || ex is InvalidOperationException)
            {
                throw new UserMessageException("Could not open the web browser. Check that a default browser is set in Windows.", ex);
            }
        }
    }
}
