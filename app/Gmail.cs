using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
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

        /// <summary>Saves the finished email as a draft (it is not sent) and returns the id of its conversation.</summary>
        public static async Task<string> CreateDraftAsync(string accessToken, Stream email, CancellationToken cancel)
        {
            var request = new HttpRequestMessage(HttpMethod.Post, Api + "/upload/gmail/v1/users/me/drafts?uploadType=media");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            request.Content = new StreamContent(email);
            request.Content.Headers.ContentType = new MediaTypeHeaderValue("message/rfc822");
            Dictionary<string, object> draft = await Http.SendAsync(request, cancel);
            return draft.Child("message").Text("threadId");
        }

        /// <summary>
        /// The Gmail page that opens the draft ready to address and send.
        ///
        /// It is a link to the draft's conversation ("#drafts/[id]"). Gmail fetches that
        /// conversation from Google, sees that it is an unsent draft and opens it for editing.
        /// The shorter "#drafts?compose=[id]" kind of link is NOT used: it only works when the
        /// Gmail page already has the draft loaded, and in a large mailbox it has not, so Gmail
        /// silently opens an empty new message instead and leaves the real one in Drafts.
        /// </summary>
        public static string DraftUrl(string email, string threadId)
        {
            string url = "https://mail.google.com/mail/u/?authuser=" + Uri.EscapeDataString(email) + "#drafts";
            // Only a plain hexadecimal id is ever placed in the link.
            return threadId != null && Regex.IsMatch(threadId, "^[0-9a-fA-F]{1,16}$") ? url + "/" + threadId : url;
        }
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
