using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace Fromly.Core
{
    /// <summary>
    /// Replaces names, addresses, host names and file paths in a diagnostics report with
    /// placeholders. The same value always gets the same placeholder, and an address keeps its
    /// domain placeholder, so the report still shows which mailboxes belong together.
    /// A disabled instance returns every value unchanged.
    /// </summary>
    internal sealed class Anonymizer
    {
        /// <summary>Bound for every report regex: they run on Outlook's UI thread.</summary>
        internal static readonly TimeSpan MatchTimeout = TimeSpan.FromSeconds(2);

        private static readonly Regex AddressPattern = new Regex(
            @"(?<![A-Za-z0-9._%+'-])([A-Za-z0-9._%+'-]+)@([A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,})",
            RegexOptions.CultureInvariant, MatchTimeout);

        // Lower or upper case: entry IDs carry server names in capitals (EXCH01.CORP.EXAMPLE.COM).
        // A mixed-case last label (Session.DefaultStore) is a member name, not a host; .NET type
        // names are skipped in Host.
        private static readonly Regex HostPattern = new Regex(
            @"(?<![A-Za-z0-9.@-])([A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.(?:[a-z]{2,24}|[A-Z]{2,24}))(?![A-Za-z0-9-])",
            RegexOptions.CultureInvariant, MatchTimeout);

        // A data file path inside free text, such as an error message for a damaged .pst.
        private static readonly Regex DataFilePattern = new Regex(
            @"(?:[A-Za-z]:\\|\\\\)[^""<>|\r\n]*?\.(?:pst|ost|nst)\b", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, MatchTimeout);

        // Exchange DNs end in "/cn=<32 hex digits>-<alias>", and the alias is usually the person's
        // name; "/o=<organization>" names the company. Entry IDs cut these runs off anywhere.
        private static readonly Regex DnAliasPattern = new Regex(
            @"(?<=/cn=[0-9a-f]{32}-)[^/|]+?(?=\s*(?:\||/|$))", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, MatchTimeout);

        // Older DNs name the mailbox directly ("/cn=Recipients/cn=jsmith") and the server
        // ("/cn=Servers/cn=EXCH01").
        private static readonly Regex DnRecipientPattern = new Regex(
            @"(?<=/cn=Recipients/cn=)(?![0-9a-f]{32}-)[^/|]+?(?=\s*(?:\||/|$))", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, MatchTimeout);

        private static readonly Regex DnServerPattern = new Regex(
            @"(?<=/cn=Servers/cn=)[^/|]+?(?=\s*(?:\||/|$))", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, MatchTimeout);

        private static readonly Regex DnOrganizationPattern = new Regex(
            @"(?<=/o=)[^/|]+?(?=\s*(?:\||/|$))", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, MatchTimeout);

        private static readonly Regex UserFolderPattern = new Regex(
            @"(?<=\\Users\\)[^\\\s]+", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase, MatchTimeout);

        // Public Microsoft hosts say which service a store uses and identify no one.
        // Namespaces in exception messages (System.Runtime.InteropServices.COMException) look like hosts.
        private static readonly string[] TypeNamePrefixes = { "System.", "Microsoft.Office.", "Microsoft.Win32.", "Fromly." };

        private static readonly string[] PublicHosts =
        {
            "office365.com", "outlook.com", "office.com", "microsoft.com", "exchangelabs.com", "outlook.office.com",
        };

        // File extensions match the host pattern but are not hosts.
        private static readonly HashSet<string> FileExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "pst", "ost", "nst", "txt", "log", "json", "xml", "dll", "exe",
        };

        // Every name and path handed in so far, mapped to its placeholder, for Text.
        private readonly Dictionary<string, string> _known = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _users = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _domains = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _aliases = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _servers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _organizations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        internal Anonymizer(bool enabled)
        {
            Enabled = enabled;
        }

        internal bool Enabled { get; }

        /// <summary>
        /// A display name. Addresses in it become address placeholders and the rest "nameN", so
        /// "Sales (sales@contoso.com)" becomes "name1 (user1@domain1.example)". Each name is also
        /// replaced wherever it shows up later in <see cref="Text"/>.
        /// </summary>
        internal string Name(string value)
        {
            if (!Enabled || string.IsNullOrWhiteSpace(value))
            {
                return value;
            }
            var masked = Addresses(value.Trim());
            foreach (var part in AddressPattern.Split(value.Trim()).Where((_, i) => i % 3 == 0))
            {
                var name = part.Trim(NameSeparators);
                if (name.Length > 0)
                {
                    masked = masked.Replace(name, Remember(name, Token(_names, name, "name")));
                }
            }
            return masked;
        }

        // Around an address in a display name: "Name <a@b.c>", "Archive - a@b.c", "a@b.c (Name)".
        private static readonly char[] NameSeparators = { ' ', '-', '(', ')', '<', '>', '[', ']', ',', ';', ':', '"', '\'' };

        /// <summary>A file path: keeps whether it is local or on a share, and its extension.</summary>
        internal string Path(string value)
        {
            if (!Enabled || string.IsNullOrWhiteSpace(value))
            {
                return value;
            }
            var extension = System.IO.Path.GetExtension(value);
            var root = value.StartsWith(@"\\", StringComparison.Ordinal) ? @"\\share\" : value.Length > 1 && value[1] == ':' ? value.Substring(0, 3) : "";
            return Remember(value, root + @"...\" + Token(_files, value, "file") + extension);
        }

        /// <summary>
        /// Any text, such as a whole report line: replaces registered names and paths, addresses,
        /// non-public host names and the user folder in Windows paths.
        /// </summary>
        internal string Text(string value)
        {
            if (!Enabled || string.IsNullOrEmpty(value))
            {
                return value;
            }
            // Longest first, so a name that contains another is replaced as a whole.
            foreach (var pair in _known.OrderByDescending(p => p.Key.Length).ToList())
            {
                value = Regex.Replace(value, Regex.Escape(pair.Key), pair.Value.Replace("$", "$$"), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, MatchTimeout);
            }
            value = DataFilePattern.Replace(value, m => IsToken(m.Value) ? m.Value : Path(m.Value));
            value = DnAliasPattern.Replace(value, m => IsToken(m.Value) ? m.Value : Token(_aliases, m.Value, "alias"));
            value = DnRecipientPattern.Replace(value, m => IsToken(m.Value) ? m.Value : Token(_aliases, m.Value, "alias"));
            value = DnServerPattern.Replace(value, m => IsToken(m.Value) ? m.Value : Token(_servers, m.Value, "server"));
            value = DnOrganizationPattern.Replace(value, m => IsPublicOrganization(m.Value) ? m.Value : Token(_organizations, m.Value, "org"));
            value = UserFolderPattern.Replace(value, "user");
            value = Addresses(value);
            return HostPattern.Replace(value, m => Host(m.Value));
        }

        private string Addresses(string value) =>
            AddressPattern.Replace(value, m => IsPlaceholder(m.Groups[2].Value)
                ? m.Value
                : $"{Token(_users, m.Value, "user")}@{Domain(m.Groups[2].Value)}");

        // Short values such as "AB" would also match inside unrelated words.
        private string Remember(string value, string placeholder)
        {
            if (value.Length >= 3)
            {
                _known[value] = placeholder;
            }
            return placeholder;
        }

        // Exchange Online's organization is the same for every tenant; placeholders are already safe.
        private static bool IsPublicOrganization(string organization) =>
            organization.Equals("ExchangeLabs", StringComparison.OrdinalIgnoreCase) ||
            IsToken(organization);

        // A placeholder written earlier: Text may see it again, for example in a later line.
        private static bool IsToken(string value) =>
            Regex.IsMatch(value, @"(^(name|alias|org|server)\d+$)|(\\\.\.\.\\file\d+\.)", RegexOptions.CultureInvariant, MatchTimeout);

        private static bool IsPlaceholder(string domain) => domain.EndsWith(".example", StringComparison.OrdinalIgnoreCase);

        private string Host(string host)
        {
            var lastDot = host.LastIndexOf('.');
            if (FileExtensions.Contains(host.Substring(lastDot + 1)) || IsPlaceholder(host) ||
                TypeNamePrefixes.Any(t => host.StartsWith(t, StringComparison.Ordinal)) ||
                PublicHosts.Any(p => host.Equals(p, StringComparison.OrdinalIgnoreCase) ||
                                     host.EndsWith("." + p, StringComparison.OrdinalIgnoreCase)))
            {
                return host;
            }
            return Domain(host);
        }

        private string Domain(string domain) =>
            IsPlaceholder(domain) ? domain : Token(_domains, domain, "domain") + ".example";

        private static string Token(Dictionary<string, string> map, string value, string prefix)
        {
            if (!map.TryGetValue(value, out var token))
            {
                token = prefix + (map.Count + 1);
                map[value] = token;
            }
            return token;
        }
    }
}
