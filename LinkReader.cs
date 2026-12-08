// LinkReader.cs
// Downloads an HTTP(S) webpage and converts its HTML to readable plain text.
// This is a lightweight extractor; pages that require JavaScript or login
// may not expose their full article text to a simple HTTP request.

using System;
using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;

namespace WordAddIn1
{
    public static class LinkReader
    {
        public static string ReadText(string input)
        {
            Uri uri = NormalizeAndValidateUrl(input);

            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;

            string html;
            using (var handler = new HttpClientHandler())
            using (var client = new HttpClient(handler))
            {
                client.Timeout = TimeSpan.FromSeconds(35);
                client.MaxResponseContentBufferSize = 5 * 1024 * 1024;
                client.DefaultRequestHeaders.UserAgent.ParseAdd(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36");
                client.DefaultRequestHeaders.Accept.ParseAdd("text/html,application/xhtml+xml");

                using (HttpResponseMessage response = client.GetAsync(uri).GetAwaiter().GetResult())
                {
                    response.EnsureSuccessStatusCode();
                    html = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                }
            }

            string text = ConvertHtmlToText(html);

            if (String.IsNullOrWhiteSpace(text))
                throw new InvalidOperationException(
                    "The page was downloaded, but no readable text was found. It may require JavaScript, login, or browser verification.");

            const int maxCharacters = 12000;
            if (text.Length > maxCharacters)
                text = text.Substring(0, maxCharacters);

            return text;
        }

        private static Uri NormalizeAndValidateUrl(string input)
        {
            if (String.IsNullOrWhiteSpace(input))
                throw new ArgumentException("Enter a webpage URL.");

            string value = input.Trim();
            if (!value.Contains("://"))
                value = "https://" + value;

            Uri uri;
            if (!Uri.TryCreate(value, UriKind.Absolute, out uri))
                throw new ArgumentException("The URL is not valid.");

            if (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps)
                throw new ArgumentException("Only HTTP and HTTPS webpage addresses are supported.");

            if (!String.IsNullOrEmpty(uri.UserInfo))
                throw new ArgumentException("URLs containing embedded usernames or passwords are not supported.");

            return uri;
        }

        private static string ConvertHtmlToText(string html)
        {
            if (String.IsNullOrEmpty(html))
                return String.Empty;

            // Remove non-content blocks before stripping the remaining tags.
            html = Regex.Replace(html, "<(script|style|noscript|svg|iframe)[^>]*>[\\s\\S]*?</\\1>",
                                 " ", RegexOptions.IgnoreCase);
            html = Regex.Replace(html, "<(head|nav|footer)[^>]*>[\\s\\S]*?</\\1>",
                                 " ", RegexOptions.IgnoreCase);

            // Add line boundaries around common block elements so paragraphs
            // do not collapse into one long sentence.
            html = Regex.Replace(html, "</(p|div|article|section|h[1-6]|li|tr|br)>",
                                 "\n", RegexOptions.IgnoreCase);
            html = Regex.Replace(html, "<br\\s*/?>", "\n", RegexOptions.IgnoreCase);
            html = Regex.Replace(html, "<[^>]+>", " ");

            html = WebUtility.HtmlDecode(html);
            html = html.Replace('\u00A0', ' ');
            html = Regex.Replace(html, "[ \\t\\x0B\\f]+", " ");
            html = Regex.Replace(html, " *\\r?\\n *", "\n");
            html = Regex.Replace(html, "\\n{3,}", "\n\n");

            return html.Trim();
        }
    }
}
