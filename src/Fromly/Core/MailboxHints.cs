using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using System.IO;

namespace Fromly.Core
{
    /// <summary>An entry of the AlternateMailboxes list in an Exchange autodiscover response.</summary>
    internal sealed class AlternateMailbox
    {
        public string Type { get; set; } = "";

        public string DisplayName { get; set; } = "";

        public string SmtpAddress { get; set; } = "";

        public string OwnerSmtpAddress { get; set; } = "";

        public string LegacyDn { get; set; } = "";
    }

    /// <summary>
    /// Pure parsers for the clues Outlook gives about a mailbox: store entry IDs and autodiscover XML.
    /// No Outlook calls, so they are unit tested.
    /// </summary>
    internal static class MailboxHints
    {
        private static readonly Regex AddressPattern = new Regex(@"[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}", RegexOptions.CultureInvariant, Anonymizer.MatchTimeout);

        /// <summary>Bytes of a hex string such as Store.StoreID; null when it is not hex.</summary>
        internal static byte[] FromHex(string hex)
        {
            if (string.IsNullOrEmpty(hex) || hex.Length % 2 != 0)
            {
                return null;
            }
            var bytes = new byte[hex.Length / 2];
            for (var i = 0; i < bytes.Length; i++)
            {
                var high = HexValue(hex[2 * i]);
                var low = HexValue(hex[2 * i + 1]);
                if (high < 0 || low < 0)
                {
                    return null;
                }
                bytes[i] = (byte)((high << 4) | low);
            }
            return bytes;
        }

        /// <summary>
        /// Readable text runs (ASCII and UTF-16LE) inside binary data. An Exchange store entry ID
        /// carries the provider DLL, the server and the mailbox DN or SMTP address as plain strings.
        /// </summary>
        internal static List<string> Strings(byte[] data, int minLength = 6)
        {
            var result = new List<string>();
            if (data == null)
            {
                return result;
            }
            AddRuns(result, data, 1, minLength);
            AddRuns(result, data, 2, minLength);
            return result.Distinct(StringComparer.Ordinal).ToList();
        }

        /// <summary>Distinct email addresses inside text runs, in order of first appearance.</summary>
        internal static List<string> Addresses(IEnumerable<string> runs) =>
            runs.SelectMany(r => AddressPattern.Matches(r).Cast<Match>().Select(m => m.Value))
                .Where(Address.IsValid)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

        /// <summary>The AlternateMailbox entries of an autodiscover response; empty when there are none.</summary>
        internal static List<AlternateMailbox> AlternateMailboxes(string autodiscoverXml)
        {
            if (string.IsNullOrWhiteSpace(autodiscoverXml))
            {
                return new List<AlternateMailbox>();
            }
            // Autodiscover answers can come from a spoofed server: no DTDs, no external
            // resolution, bounded size.
            var options = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = 4 * 1024 * 1024,
            };
            XDocument document;
            using (var reader = XmlReader.Create(new StringReader(autodiscoverXml), options))
            {
                document = XDocument.Load(reader);
            }
            // The namespace differs between response schemas, so match by local name.
            return document
                .Descendants()
                .Where(e => e.Name.LocalName == "AlternateMailbox")
                .Select(e => new AlternateMailbox
                {
                    Type = Child(e, "Type"),
                    DisplayName = Child(e, "DisplayName"),
                    SmtpAddress = Child(e, "SmtpAddress"),
                    OwnerSmtpAddress = Child(e, "OwnerSmtpAddress"),
                    LegacyDn = Child(e, "LegacyDN"),
                })
                .ToList();
        }

        private static string Child(XElement parent, string localName) =>
            parent.Elements().FirstOrDefault(e => e.Name.LocalName == localName)?.Value.Trim() ?? "";

        // Collects runs of printable characters, reading characters of `width` bytes (1 = ASCII,
        // 2 = UTF-16LE) at every alignment.
        private static void AddRuns(List<string> result, byte[] data, int width, int minLength)
        {
            for (var offset = 0; offset < width; offset++)
            {
                var run = new StringBuilder();
                for (var i = offset; i + width <= data.Length; i += width)
                {
                    var c = width == 1 ? (char)data[i] : (char)(data[i] | (data[i + 1] << 8));
                    if (c >= 0x20 && c < 0x7F)
                    {
                        run.Append(c);
                        continue;
                    }
                    Flush(result, run, minLength);
                }
                Flush(result, run, minLength);
            }
        }

        private static void Flush(List<string> result, StringBuilder run, int minLength)
        {
            if (run.Length >= minLength)
            {
                result.Add(run.ToString());
            }
            run.Clear();
        }

        private static int HexValue(char c) =>
            c >= '0' && c <= '9' ? c - '0'
            : c >= 'a' && c <= 'f' ? c - 'a' + 10
            : c >= 'A' && c <= 'F' ? c - 'A' + 10
            : -1;
    }
}
