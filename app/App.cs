using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Script.Serialization;

namespace WordToGmail
{
    /// <summary>Where things live on disk.</summary>
    static class AppPaths
    {
        public static readonly string DataFolder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordToGmail");

        /// <summary>The DLL inside Word drops documents here; see mapi\WordToGmailMapi.c.</summary>
        public static readonly string OutboxFolder = Path.Combine(DataFolder, "outbox");

        /// <summary>The encrypted Google sign-in for this Windows user.</summary>
        public static readonly string TokenFile = Path.Combine(DataFolder, "token.bin");

        /// <summary>The OAuth client file downloaded from Google Cloud: Documents\Word to Gmail\client.json.</summary>
        public static readonly string ClientFile = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Word to Gmail", "client.json");
    }

    /// <summary>An error whose message is written for the person at the keyboard and shown as-is.</summary>
    sealed class UserMessageException : Exception
    {
        public UserMessageException(string message, Exception inner = null) : base(message, inner) { }
    }

    /// <summary>Google answered a request with an error.</summary>
    sealed class GoogleException : Exception
    {
        public readonly int Status;
        public readonly string Code;

        public GoogleException(int status, string code, string message) : base(message)
        {
            Status = status;
            Code = code ?? "";
        }
    }

    static class Json
    {
        public static Dictionary<string, object> Parse(string text)
        {
            try
            {
                return new JavaScriptSerializer().DeserializeObject(text) as Dictionary<string, object>
                    ?? new Dictionary<string, object>();
            }
            catch (ArgumentException) { return new Dictionary<string, object>(); }
            catch (InvalidOperationException) { return new Dictionary<string, object>(); }
        }

        public static string Write(Dictionary<string, object> value)
        {
            return new JavaScriptSerializer().Serialize(value);
        }

        public static string Text(this Dictionary<string, object> json, string key)
        {
            return json != null && json.TryGetValue(key, out object value) ? value as string : null;
        }

        public static Dictionary<string, object> Child(this Dictionary<string, object> json, string key)
        {
            return json != null && json.TryGetValue(key, out object value) ? value as Dictionary<string, object> : null;
        }
    }
}
