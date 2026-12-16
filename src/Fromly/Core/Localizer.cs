using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;

namespace Fromly.Core
{
    /// <summary>
    /// Language packs are JSON files from src/Fromly/lang/, embedded at build time. English is the
    /// reference pack and the fallback for every missing key.
    /// </summary>
    internal sealed class Localizer
    {
        internal const string FallbackLanguage = "en";
        private const string ResourcePrefix = "Fromly.lang.";

        private readonly Dictionary<string, string> _strings;
        private readonly Dictionary<string, string> _fallback;

        internal string Language { get; }

        internal Localizer(string language, Dictionary<string, string> strings, Dictionary<string, string> fallback)
        {
            Language = language;
            _strings = strings;
            _fallback = fallback;
        }

        /// <summary>Languages that have an embedded pack, e.g. "en", "de".</summary>
        internal static IReadOnlyList<string> AvailableLanguages() =>
            typeof(Localizer).Assembly.GetManifestResourceNames()
                .Where(n => n.StartsWith(ResourcePrefix, StringComparison.Ordinal) && n.EndsWith(".json", StringComparison.Ordinal))
                .Select(n => n.Substring(ResourcePrefix.Length, n.Length - ResourcePrefix.Length - ".json".Length))
                .OrderBy(n => n, StringComparer.Ordinal)
                .ToList();

        internal static Dictionary<string, string> LoadPack(string language)
        {
            var assembly = typeof(Localizer).Assembly;
            using (var stream = assembly.GetManifestResourceStream(ResourcePrefix + language + ".json"))
            {
                return stream == null ? null : Json.Read<Dictionary<string, string>>(stream);
            }
        }

        /// <summary>Picks the first culture with a pack (exact, then neutral), else English.</summary>
        internal static Localizer For(params CultureInfo[] preferred)
        {
            var available = AvailableLanguages();
            var language = preferred
                .Where(c => c != null)
                .SelectMany(c => new[] { c.Name, c.TwoLetterISOLanguageName })
                .Select(n => n.ToLowerInvariant())
                .FirstOrDefault(n => available.Contains(n)) ?? FallbackLanguage;

            var fallback = LoadPack(FallbackLanguage) ?? new Dictionary<string, string>();
            var strings = language == FallbackLanguage ? fallback : LoadPack(language) ?? fallback;
            return new Localizer(language, strings, fallback);
        }

        /// <summary>Text for a key; a missing key shows the English text, or the key itself.</summary>
        internal string this[string key] =>
            _strings.TryGetValue(key, out var text) || _fallback.TryGetValue(key, out text) ? text : key;

        internal string Format(string key, params object[] args) =>
            string.Format(CultureInfo.CurrentCulture, this[key], args);
    }
}
