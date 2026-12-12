using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace WordToGmail
{
    /// <summary>A signed-in Gmail account, good for the next hour.</summary>
    sealed class Session
    {
        public readonly string AccessToken;
        public readonly string Email;
        public Session(string accessToken, string email) { AccessToken = accessToken; Email = email; }
    }

    /// <summary>
    /// What is remembered between runs. No password is ever seen or stored: only a
    /// "refresh token" that lets this program create drafts, encrypted by Windows (DPAPI)
    /// so that only this Windows user on this PC can read it.
    /// </summary>
    static class TokenStore
    {
        public static string RefreshToken { get { return Load().Text("refresh_token"); } }
        public static string Email { get { return Load().Text("email"); } }

        /// <summary>True if the person also allowed reading the Gmail signature when signing in.</summary>
        public static bool CanReadSignature
        {
            get { return Array.IndexOf((Load().Text("scope") ?? "").Split(' '), GoogleAuth.SignatureScope) >= 0; }
        }

        static Dictionary<string, object> Load()
        {
            try
            {
                if (!File.Exists(AppPaths.TokenFile)) return null;
                byte[] plain = ProtectedData.Unprotect(File.ReadAllBytes(AppPaths.TokenFile), null, DataProtectionScope.CurrentUser);
                return Json.Parse(Encoding.UTF8.GetString(plain));
            }
            catch (CryptographicException) { return null; }
            catch (IOException) { return null; }
        }

        public static void Save(string refreshToken, string email, string scope)
        {
            string json = Json.Write(new Dictionary<string, object> { { "refresh_token", refreshToken }, { "email", email }, { "scope", scope } });
            byte[] secret = ProtectedData.Protect(Encoding.UTF8.GetBytes(json), null, DataProtectionScope.CurrentUser);
            Directory.CreateDirectory(AppPaths.DataFolder);
            File.WriteAllBytes(AppPaths.TokenFile, secret);
        }

        public static void Delete()
        {
            File.Delete(AppPaths.TokenFile);
        }
    }

    /// <summary>Google sign-in for a desktop program: system browser, authorization code, PKCE.</summary>
    static class GoogleAuth
    {
        // Fixed addresses; nothing in client.json can change where sign-in data goes.
        const string AuthPage = "https://accounts.google.com/o/oauth2/v2/auth";
        const string TokenEndpoint = "https://oauth2.googleapis.com/token";
        const string RevokeEndpoint = "https://oauth2.googleapis.com/revoke";

        /// <summary>The permission the program cannot work without: create drafts and send. It cannot read the inbox.</summary>
        public const string Scope = "https://www.googleapis.com/auth/gmail.compose";

        /// <summary>
        /// A second, optional permission, used for one thing only: reading the person's Gmail
        /// signature so that it can be put at the bottom of the draft. (Google has no narrower
        /// permission for that; this one would also allow changing Gmail settings, which this
        /// program never does.) Without it everything works, just without the signature.
        /// </summary>
        public const string SignatureScope = "https://www.googleapis.com/auth/gmail.settings.basic";

        static readonly TimeSpan SignInTimeout = TimeSpan.FromMinutes(5);

        /// <summary>Returns a usable session, asking the person to sign in only if needed.</summary>
        public static async Task<Session> GetSessionAsync(IProgress<string> status, CancellationToken cancel)
        {
            ClientConfig client = ClientConfig.Load();
            string refreshToken = TokenStore.RefreshToken, email = TokenStore.Email;
            if (refreshToken != null && email != null)
            {
                try
                {
                    Dictionary<string, object> token = await PostTokenAsync(client, cancel,
                        "grant_type", "refresh_token", "refresh_token", refreshToken);
                    return new Session(RequireText(token, "access_token"), email);
                }
                catch (GoogleException ex) when (ex.Code == "invalid_grant")
                {
                    TokenStore.Delete();   // access was removed at Google; sign in again below
                }
            }
            return await SignInAsync(client, status, cancel);
        }

        public static Task<Session> SignInAsync(IProgress<string> status, CancellationToken cancel)
        {
            return SignInAsync(ClientConfig.Load(), status, cancel);
        }

        static async Task<Session> SignInAsync(ClientConfig client, IProgress<string> status, CancellationToken cancel)
        {
            string state = RandomText(), verifier = RandomText();
            string redirect = "http://127.0.0.1:" + FreePort() + "/";
            string code;

            using (var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancel))
            using (var listener = new HttpListener())
            {
                // Google sends the browser back to this address on this PC only.
                listener.Prefixes.Add(redirect);
                listener.Start();
                timeout.CancelAfter(SignInTimeout);

                Browser.Open(AuthPage + "?response_type=code&access_type=offline&prompt=consent"
                    + "&client_id=" + Uri.EscapeDataString(client.Id)
                    + "&redirect_uri=" + Uri.EscapeDataString(redirect)
                    + "&scope=" + Uri.EscapeDataString(Scope + " " + SignatureScope)
                    + "&state=" + state
                    + "&code_challenge=" + Challenge(verifier) + "&code_challenge_method=S256");
                status.Report("Sign in to Google in the browser window that just opened.\nThis is only needed once.");

                try
                {
                    code = await WaitForCodeAsync(listener, state, timeout.Token);
                }
                catch (OperationCanceledException) when (!cancel.IsCancellationRequested)
                {
                    throw new UserMessageException("Sign-in was not finished in time. Please try again.");
                }
            }

            status.Report("Finishing sign-in…");
            Dictionary<string, object> token = await PostTokenAsync(client, cancel,
                "grant_type", "authorization_code", "code", code, "redirect_uri", redirect, "code_verifier", verifier);
            string accessToken = RequireText(token, "access_token"), refreshToken = RequireText(token, "refresh_token");

            string granted = token.Text("scope") ?? "";
            if (Array.IndexOf(granted.Split(' '), Scope) < 0)
                throw new UserMessageException(
                    "Google did not give permission to create drafts. Please sign in again and leave the box for drafts ticked.");

            string email = await Gmail.GetEmailAsync(accessToken, cancel);
            TokenStore.Save(refreshToken, email, granted);
            return new Session(accessToken, email);
        }

        /// <summary>
        /// Forgets the sign-in on this PC, then asks Google to cancel the permission.
        /// Returns false if Google could not be reached (the PC is signed out either way, but the
        /// permission then still exists at Google until it is removed there or expires).
        /// </summary>
        public static async Task<bool> SignOutAsync(CancellationToken cancel)
        {
            string refreshToken = TokenStore.RefreshToken;
            TokenStore.Delete();
            if (refreshToken == null) return true;
            using (var limit = CancellationTokenSource.CreateLinkedTokenSource(cancel))
            {
                limit.CancelAfter(TimeSpan.FromSeconds(20));
                try
                {
                    var request = new HttpRequestMessage(HttpMethod.Post, RevokeEndpoint)
                    {
                        Content = new FormUrlEncodedContent(new Dictionary<string, string> { { "token", refreshToken } }),
                    };
                    await Http.SendAsync(request, limit.Token);
                    return true;
                }
                catch (GoogleException) { return true; }             // Google says it is no longer valid
                catch (UserMessageException) { return false; }       // offline
                catch (OperationCanceledException) { return false; } // too slow, or cancelled
            }
        }

        /// <summary>The PKCE challenge for a verifier (RFC 7636): base64url(SHA-256(verifier)).</summary>
        public static string Challenge(string verifier)
        {
            using (SHA256 sha = SHA256.Create())
                return Base64Url(sha.ComputeHash(Encoding.ASCII.GetBytes(verifier)));
        }

        static async Task<string> WaitForCodeAsync(HttpListener listener, string state, CancellationToken cancel)
        {
            using (cancel.Register(listener.Stop))
            {
                while (true)
                {
                    HttpListenerContext context;
                    try { context = await listener.GetContextAsync(); }
                    catch (Exception ex) when (ex is HttpListenerException || ex is ObjectDisposedException || ex is InvalidOperationException)
                    {
                        cancel.ThrowIfCancellationRequested();
                        throw;
                    }

                    var query = context.Request.QueryString;
                    string code = query["code"], error = query["error"];
                    // Anything without our random state value did not come from the sign-in we started.
                    bool ours = context.Request.Url.AbsolutePath == "/" && query["state"] == state && (code != null || error != null);

                    string page = !ours ? "Not found."
                        : error == null ? "Signed in. You can close this tab and go back to Word."
                        : "Sign-in was not completed. You can close this tab.";
                    byte[] body = Encoding.UTF8.GetBytes(
                        "<!doctype html><meta charset=utf-8><title>Word to Gmail</title>" +
                        "<body style=\"font:20px Segoe UI,sans-serif;margin:4em\">" + page);
                    try
                    {
                        context.Response.StatusCode = ours ? 200 : 404;
                        context.Response.ContentType = "text/html; charset=utf-8";
                        context.Response.ContentLength64 = body.Length;
                        await context.Response.OutputStream.WriteAsync(body, 0, body.Length);
                        context.Response.Close();
                    }
                    catch (Exception ex) when (ex is HttpListenerException || ex is ObjectDisposedException || ex is System.IO.IOException)
                    {
                        // The browser went away before reading the page. The sign-in answer itself is already in hand.
                    }

                    if (!ours) continue;
                    if (error != null)
                        throw new UserMessageException(error == "access_denied"
                            ? "Sign-in was cancelled, so nothing was sent to Gmail."
                            : "Google could not complete the sign-in. Please try again.");
                    return code;
                }
            }
        }

        static Task<Dictionary<string, object>> PostTokenAsync(ClientConfig client, CancellationToken cancel, params string[] pairs)
        {
            var form = new Dictionary<string, string> { { "client_id", client.Id } };
            if (!string.IsNullOrEmpty(client.Secret)) form["client_secret"] = client.Secret;
            for (int i = 0; i < pairs.Length; i += 2) form[pairs[i]] = pairs[i + 1];
            var request = new HttpRequestMessage(HttpMethod.Post, TokenEndpoint) { Content = new FormUrlEncodedContent(form) };
            return Http.SendAsync(request, cancel);
        }

        static string RequireText(Dictionary<string, object> json, string key)
        {
            string value = json.Text(key);
            if (string.IsNullOrEmpty(value)) throw new UserMessageException("Google's sign-in answer was incomplete. Please try again.");
            return value;
        }

        static string RandomText()
        {
            byte[] bytes = new byte[32];
            using (var random = RandomNumberGenerator.Create()) random.GetBytes(bytes);
            return Base64Url(bytes);
        }

        static string Base64Url(byte[] bytes)
        {
            return Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
        }

        static int FreePort()
        {
            var probe = new TcpListener(IPAddress.Loopback, 0);
            probe.Start();
            int port = ((IPEndPoint)probe.LocalEndpoint).Port;
            probe.Stop();
            return port;
        }
    }

    /// <summary>
    /// The Google Cloud "OAuth client" this copy of the program signs in through.
    /// It comes from client.json in the user's Documents\Word to Gmail folder, never from the
    /// source code. The file only names the Google Cloud project: where sign-in data is sent
    /// is fixed in GoogleAuth above, so editing the file cannot redirect it.
    /// </summary>
    sealed class ClientConfig
    {
        public string Id, Secret;

        public static ClientConfig Load()
        {
            if (!File.Exists(AppPaths.ClientFile))
                throw new UserMessageException("Setup is not finished: the file client.json is missing from\n"
                    + Path.GetDirectoryName(AppPaths.ClientFile) + "\n\nSee the README for how to create it.");

            Dictionary<string, object> installed = Json.Parse(File.ReadAllText(AppPaths.ClientFile)).Child("installed");
            var config = new ClientConfig { Id = installed.Text("client_id"), Secret = installed.Text("client_secret") };
            if (string.IsNullOrEmpty(config.Id))
                throw new UserMessageException("client.json is not a Google \"Desktop app\" client file. See the README.");
            return config;
        }
    }
}
