using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Text;

namespace Fromly.Core
{
    /// <summary>Choice for one Outlook profile.</summary>
    [DataContract]
    internal sealed class ProfileSettings
    {
        /// <summary>SMTP address of the default sender; empty means "leave Outlook's default".</summary>
        [DataMember(Name = "defaultSender", Order = 1)]
        public string DefaultSender { get; set; } = "";

        [DataMember(Name = "applyToRepliesAndForwards", Order = 2)]
        public bool ApplyToRepliesAndForwards { get; set; }

        [DataMember(Name = "manualAddresses", Order = 3)]
        public List<string> ManualAddresses { get; set; } = new List<string>();

        internal bool HasDefault => !string.IsNullOrWhiteSpace(DefaultSender);

        [OnDeserialized]
        private void FillNulls(StreamingContext _)
        {
            // The file may be edited by hand or roam from another PC: keep only what the
            // dialog itself could have saved.
            DefaultSender = (DefaultSender ?? "").Trim();
            if (DefaultSender.Length > Address.MaxLength)
            {
                DefaultSender = "";
            }
            ManualAddresses = (ManualAddresses ?? new List<string>())
                .Where(Address.IsValid)
                .Select(a => a.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }
    }

    /// <summary>All profiles, keyed by Outlook profile name, so two profiles keep separate defaults.</summary>
    [DataContract]
    internal sealed class SettingsFile
    {
        [DataMember(Name = "profiles", Order = 1)]
        public Dictionary<string, ProfileSettings> Profiles { get; set; } =
            new Dictionary<string, ProfileSettings>(StringComparer.OrdinalIgnoreCase);

        [OnDeserialized]
        private void FillNulls(StreamingContext _)
        {
            // A null entry ("Work": null) would otherwise reach the dialog as a null profile.
            Profiles = (Profiles ?? new Dictionary<string, ProfileSettings>())
                .Where(p => p.Value != null)
                .GroupBy(p => p.Key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.First().Value, StringComparer.OrdinalIgnoreCase);
        }
    }

    /// <summary>Reads and writes %APPDATA%\Fromly\settings.json.</summary>
    internal sealed class SettingsStore
    {
        // The dialog writes a few hundred bytes per profile; anything this large is not ours.
        private const long MaxFileBytes = 1024 * 1024;

        private readonly string _path;

        internal SettingsStore(string path = null)
        {
            _path = path ?? Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "Fromly", "settings.json");
        }

        /// <summary>A missing or broken file yields defaults, so a bad file never stops Outlook.</summary>
        internal ProfileSettings Load(string profile)
        {
            var file = ReadFile();
            return file.Profiles.TryGetValue(profile ?? "", out var settings) ? settings : new ProfileSettings();
        }

        internal void Save(string profile, ProfileSettings settings)
        {
            var file = ReadFile();
            file.Profiles[profile ?? ""] = settings;
            Directory.CreateDirectory(Path.GetDirectoryName(_path));
            // Write to a temp file first so a crash never leaves half a file behind.
            var temp = _path + ".tmp";
            File.WriteAllText(temp, Json.Write(file), new UTF8Encoding(false));
            if (File.Exists(_path))
            {
                File.Replace(temp, _path, null);
            }
            else
            {
                File.Move(temp, _path);
            }
        }

        private SettingsFile ReadFile()
        {
            try
            {
                var file = new FileInfo(_path);
                if (!file.Exists)
                {
                    return new SettingsFile();
                }
                if (file.Length > MaxFileBytes)
                {
                    Log.Info($"Settings file is {file.Length} bytes, more than {MaxFileBytes}: using defaults");
                    return new SettingsFile();
                }
                return Json.Parse<SettingsFile>(File.ReadAllText(_path)) ?? new SettingsFile();
            }
            catch (Exception ex)
            {
                Log.Error("Settings file unreadable, using defaults", ex);
                return new SettingsFile();
            }
        }
    }
}
