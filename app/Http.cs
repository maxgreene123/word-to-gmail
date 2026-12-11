using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;

namespace WordToGmail
{
    /// <summary>The only place this program talks to the network.</summary>
    static class Http
    {
        // Every request must go to one of these two Google hosts over HTTPS.
        static readonly string[] AllowedHosts = { "oauth2.googleapis.com", "gmail.googleapis.com" };

        static readonly HttpClient Client = new HttpClient(new HttpClientHandler
        {
            AllowAutoRedirect = false,   // a redirect must never carry the sign-in somewhere else
            UseCookies = false,
        })
        {
            Timeout = TimeSpan.FromMinutes(10),
        };

        /// <summary>Sends the request and returns Google's JSON answer.</summary>
        public static async Task<Dictionary<string, object>> SendAsync(HttpRequestMessage request, CancellationToken cancel)
        {
            Uri uri = request.RequestUri;
            if (uri.Scheme != Uri.UriSchemeHttps || Array.IndexOf(AllowedHosts, uri.Host) < 0)
                throw new InvalidOperationException("Refusing to contact " + uri.Host);

            try
            {
                using (HttpResponseMessage response = await Client.SendAsync(request, cancel))
                {
                    Dictionary<string, object> json = Json.Parse(await response.Content.ReadAsStringAsync());
                    if (response.IsSuccessStatusCode) return json;

                    // Sign-in errors look like  {"error":"invalid_grant","error_description":"..."}
                    // Gmail errors look like    {"error":{"message":"...","status":"PERMISSION_DENIED"}}
                    Dictionary<string, object> detail = json.Child("error");
                    string code = detail != null ? detail.Text("status") : json.Text("error");
                    string message = detail != null ? detail.Text("message") : json.Text("error_description");
                    throw new GoogleException((int)response.StatusCode, code,
                        message ?? code ?? "HTTP " + (int)response.StatusCode);
                }
            }
            catch (HttpRequestException ex)
            {
                throw new UserMessageException("Could not reach Google. Check the internet connection and try again.", ex);
            }
            catch (TaskCanceledException ex) when (!cancel.IsCancellationRequested)
            {
                throw new UserMessageException("Google took too long to answer. Check the internet connection and try again.", ex);
            }
        }
    }
}
