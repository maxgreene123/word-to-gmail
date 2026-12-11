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

        /// <summary>Saves the finished email as a draft (it is not sent) and returns its message id.</summary>
        public static async Task<string> CreateDraftAsync(string accessToken, Stream email, CancellationToken cancel)
        {
            var request = new HttpRequestMessage(HttpMethod.Post, Api + "/upload/gmail/v1/users/me/drafts?uploadType=media");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            request.Content = new StreamContent(email);
            request.Content.Headers.ContentType = new MediaTypeHeaderValue("message/rfc822");
            Dictionary<string, object> draft = await Http.SendAsync(request, cancel);
            return draft.Child("message").Text("id");
        }

        /// <summary>The Gmail page that opens the draft ready to address and send.</summary>
        public static string DraftUrl(string email, string messageId)
        {
            string url = "https://mail.google.com/mail/u/?authuser=" + Uri.EscapeDataString(email);
            // Only a plain hexadecimal id is ever placed in the link.
            return messageId != null && Regex.IsMatch(messageId, "^[0-9a-fA-F]{1,32}$")
                ? url + "#drafts?compose=" + messageId
                : url + "#drafts";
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
