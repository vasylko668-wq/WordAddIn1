// SettingsStore.cs вЂ” saves the API endpoint, key and model to
// %APPDATA%\WordAIAddin\settings.json (no external JSON library needed).

using System;
using System.IO;
using System.Web.Script.Serialization;

namespace WordAddIn1
{
    public class Settings
    {
        public Settings()
        {
            Endpoint = "https://api.mistral.ai/v1";
            ApiKey = "";
            Model = "mistral-small-latest";
        }

        public string Endpoint { get; set; }
        public string ApiKey { get; set; }
        public string Model { get; set; }
    }

    public static class SettingsStore
    {
        private static string FolderPath
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordAIAddin"); }
        }

        private static string FilePath
        {
            get { return Path.Combine(FolderPath, "settings.json"); }
        }

        public static Settings Load()
        {
            try
            {
                if (File.Exists(FilePath))
                {
                    var loaded = new JavaScriptSerializer().Deserialize<Settings>(File.ReadAllText(FilePath));
                    if (loaded != null) return loaded;
                }
            }
            catch
            {
                // Corrupt settings file вЂ” fall back to defaults.
            }
            return new Settings();
        }

        public static void Save(Settings settings)
        {
            Directory.CreateDirectory(FolderPath);
            File.WriteAllText(FilePath, new JavaScriptSerializer().Serialize(settings));
        }
    }
}

