// AiClient.cs вЂ” talks to any OpenAI-compatible chat API
// (Mistral, OpenAI, DeepSeek, Groq, local tools that mimic the API, ...).

using System;
using System.Collections.Generic;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace WordAddIn1
{
    public class AiClient
    {
        private readonly Settings settings;

        public AiClient(Settings settings)
        {
            this.settings = settings;
        }

        // Runs on a background thread so Word stays responsive.
        public Task<string> CompleteAsync(string systemPrompt, string userPrompt)
        {
            return Task.Run(delegate { return Complete(systemPrompt, userPrompt); });
        }

        public string Complete(string systemPrompt, string userPrompt)
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;

            var body = new Dictionary<string, object>();
            body["model"] = settings.Model;
            body["temperature"] = 0.4;
            body["messages"] = new object[]
            {
                new Dictionary<string, string> { { "role", "system" }, { "content", systemPrompt } },
                new Dictionary<string, string> { { "role", "user" }, { "content", userPrompt } }
            };

            string json = new JavaScriptSerializer().Serialize(body);

            string url = settings.Endpoint.TrimEnd('/') + "/chat/completions";
            string responseText;

            using (var client = new HttpClient())
            {
                client.Timeout = TimeSpan.FromMinutes(3);
                client.DefaultRequestHeaders.Authorization =
                    new AuthenticationHeaderValue("Bearer", settings.ApiKey);

                var content = new StringContent(json, Encoding.UTF8, "application/json");
                var response = client.PostAsync(url, content).GetAwaiter().GetResult();
                responseText = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();

                if (!response.IsSuccessStatusCode)
                {
                        throw new Exception("AI request failed (" + (int)response.StatusCode + "): " + Shorten(responseText, 400));
                }
            }

            var parsed = new JavaScriptSerializer().Deserialize<ChatResponse>(responseText);
            if (parsed == null || parsed.choices == null || parsed.choices.Length == 0 || parsed.choices[0].message == null)
            {
                throw new Exception("Unexpected AI response: " + Shorten(responseText, 400));
            }
            return parsed.choices[0].message.content;
        }

        private static string Shorten(string text, int max)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Length <= max ? text : text.Substring(0, max) + "...";
        }

        // Shapes of the OpenAI-compatible response (only what we need).
        public class ChatResponse
        {
            public Choice[] choices { get; set; }
        }

        public class Choice
        {
            public ChatMessage message { get; set; }
        }

        public class ChatMessage
        {
            public string content { get; set; }
        }
    }
}


