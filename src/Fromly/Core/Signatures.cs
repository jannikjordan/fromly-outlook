using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Text;
using System.Text.RegularExpressions;

namespace Fromly.Core
{
    /// <summary>The signatures one sender address brings: one for new mails, one for replies and forwards.</summary>
    [DataContract]
    internal sealed class SignatureChoice
    {
        /// <summary>Signature name, <see cref="Signature.NoneValue"/>, or null for Outlook's own choice.</summary>
        [DataMember(Name = "newMail", Order = 1, EmitDefaultValue = false)]
        public string NewMail { get; set; }

        /// <summary>Signature name, <see cref="Signature.NoneValue"/>, or null for Outlook's own choice.</summary>
        [DataMember(Name = "reply", Order = 2, EmitDefaultValue = false)]
        public string Reply { get; set; }

        internal bool IsEmpty => NewMail == null && Reply == null;

        internal string For(bool isReplyOrForward) => isReplyOrForward ? Reply : NewMail;
    }

    internal enum SignatureAction
    {
        /// <summary>Leave the body alone.</summary>
        Keep,

        /// <summary>Empty the signature.</summary>
        Remove,

        /// <summary>Put the named signature in.</summary>
        Insert,
    }

    /// <summary>What to do with the signature of a compose item.</summary>
    internal sealed class SignatureTarget
    {
        internal static readonly SignatureTarget Keep = new SignatureTarget(SignatureAction.Keep, null);
        internal static readonly SignatureTarget Remove = new SignatureTarget(SignatureAction.Remove, null);

        private SignatureTarget(SignatureAction action, string name)
        {
            Action = action;
            Name = name;
        }

        internal SignatureAction Action { get; }

        /// <summary>Signature name for <see cref="SignatureAction.Insert"/>.</summary>
        internal string Name { get; }

        internal static SignatureTarget Insert(string name) => new SignatureTarget(SignatureAction.Insert, name);

        public override string ToString() => Action == SignatureAction.Insert ? $"Insert '{Name}'" : Action.ToString();

        internal bool SameAs(SignatureTarget other) =>
            other != null && Action == other.Action && string.Equals(Name, other.Name, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Which signature a sender gets, and the parsing around it. No Outlook calls, so it is unit tested.
    /// </summary>
    internal static class Signature
    {
        /// <summary>Stored for "No signature". Contains characters no file name may have, so no signature is called that.</summary>
        internal const string NoneValue = "<none>";

        private const int MaxNameLength = 255;

        /// <summary>
        /// True for a name that can only mean a file directly inside the signatures folder: no
        /// path parts, no characters Windows forbids in file names.
        /// </summary>
        internal static bool IsValidName(string name) =>
            !string.IsNullOrWhiteSpace(name) &&
            name.Length <= MaxNameLength &&
            name == name.Trim() &&
            !name.EndsWith(".", StringComparison.Ordinal) &&
            name.IndexOfAny(Path.GetInvalidFileNameChars()) < 0 &&
            name.IndexOfAny(new[] { '/', '\\', ':' }) < 0 &&
            !IsDeviceName(name);

        // Windows maps these names to devices, with any extension ("CON.htm" is still the console).
        private static readonly Regex DeviceName = new Regex(@"^(CON|PRN|AUX|NUL|COM[0-9\u00B9\u00B2\u00B3]|LPT[0-9\u00B9\u00B2\u00B3])(\.|$)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static bool IsDeviceName(string name) => DeviceName.IsMatch(name.TrimEnd());

        /// <summary>A stored value as the dialog could have saved it: a valid name, the none marker, or null.</summary>
        internal static string Clean(string value) =>
            value == NoneValue ? NoneValue : IsValidName(value) ? value : null;

        /// <summary>
        /// The signature when a compose item opens. Only a sender the user mapped is touched:
        /// everyone else keeps what Outlook put in.
        /// </summary>
        internal static SignatureTarget OnOpen(ProfileSettings settings, string sender, bool isReplyOrForward, string outlookDefault)
        {
            return IsMapped(settings, sender, isReplyOrForward)
                ? Resolve(settings, sender, isReplyOrForward, outlookDefault)
                : SignatureTarget.Keep;
        }

        /// <summary>
        /// The signature after From changed from <paramref name="oldSender"/> to <paramref name="newSender"/>.
        /// Nothing happens unless one of the two is mapped: between two unmapped senders Outlook's own
        /// behaviour stays.
        /// </summary>
        internal static SignatureTarget OnChange(ProfileSettings settings, string oldSender, string newSender, bool isReplyOrForward,
            string outlookDefault)
        {
            if (!settings.SwitchSignaturesOnFromChange || SameSender(oldSender, newSender))
            {
                return SignatureTarget.Keep;
            }
            if (!IsMapped(settings, oldSender, isReplyOrForward) && !IsMapped(settings, newSender, isReplyOrForward))
            {
                return SignatureTarget.Keep;
            }
            return Resolve(settings, newSender, isReplyOrForward, outlookDefault);
        }

        // outlookDefault is what Outlook itself would use for the sender: a name, NoneValue when
        // Outlook is set to no signature, or null when that is unknown (then nothing changes).
        private static SignatureTarget Resolve(ProfileSettings settings, string sender, bool isReplyOrForward, string outlookDefault)
        {
            var value = Choice(settings, sender)?.For(isReplyOrForward) ?? outlookDefault;
            if (value == NoneValue)
            {
                return SignatureTarget.Remove;
            }
            return IsValidName(value) ? SignatureTarget.Insert(value) : SignatureTarget.Keep;
        }

        private static bool IsMapped(ProfileSettings settings, string sender, bool isReplyOrForward) =>
            Choice(settings, sender)?.For(isReplyOrForward) != null;

        private static SignatureChoice Choice(ProfileSettings settings, string sender)
        {
            if (string.IsNullOrWhiteSpace(sender))
            {
                return null;
            }
            return settings.Signatures.TryGetValue(sender.Trim(), out var choice) ? choice : null;
        }

        private static bool SameSender(string a, string b) =>
            string.Equals((a ?? "").Trim(), (b ?? "").Trim(), StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// A registry string Outlook may store as REG_SZ or as REG_BINARY UTF-16 with a closing NUL.
        /// Null for anything else.
        /// </summary>
        internal static string DecodeRegistryText(object value)
        {
            if (value is string s)
            {
                return s.TrimEnd('\0');
            }
            if (value is byte[] bytes && bytes.Length % 2 == 0)
            {
                return Encoding.Unicode.GetString(bytes).TrimEnd('\0');
            }
            return null;
        }

        /// <summary>A signature name from the registry, or null if it is not a plain file name.</summary>
        internal static string DecodeRegistryName(object value)
        {
            var name = DecodeRegistryText(value);
            return IsValidName(name) ? name : null;
        }

        private static readonly Regex Source = new Regex(
            @"(?<attr>\bsrc\s*=\s*)(?:""(?<url>[^""]*)""|'(?<url>[^']*)'|(?<url>[^\s>""']+))",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>
        /// The signature's HTML with every src attribute value passed through
        /// <paramref name="replace"/>, which gets the decoded URL and returns the new one, or null to
        /// keep it. Used to point the pictures of the signature folder at attachments.
        /// </summary>
        internal static string RewriteSources(string html, Func<string, string> replace)
        {
            return Source.Replace(html ?? "", match =>
            {
                var url = System.Net.WebUtility.HtmlDecode(match.Groups["url"].Value);
                var replacement = replace(url);
                return replacement == null
                    ? match.Value
                    : match.Groups["attr"].Value + "\"" + System.Net.WebUtility.HtmlEncode(replacement) + "\"";
            });
        }

        private static readonly Regex LinkAttribute = new Regex(
            @"(?<attr>\b(?:href|background|lowsrc|dynsrc)\s*=\s*)(?:""(?<url>[^""]*)""|'(?<url>[^']*)'|(?<url>[^\s>""']+))",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex CssUrl = new Regex(
            @"url\(\s*(?:""(?<url>[^""]*)""|'(?<url>[^']*)'|(?<url>[^)""']*))\s*\)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex BaseTag = new Regex(@"<base\b[^>]*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex StyleAttribute = new Regex(
            @"(?<attr>\bstyle\s*=\s*)(?:""(?<css>[^""]*)""|'(?<css>[^']*)'|(?<css>[^\s>""']+))",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex StyleElement = new Regex(
            @"(?<open><style\b[^>]*>)(?<css>.*?)(?<close></style\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

        // A CSS escape: a backslash with up to six hex digits and one optional space, or any other character.
        private static readonly Regex CssEscape = new Regex(@"\\(?:(?<hex>[0-9A-Fa-f]{1,6})\s?|(?<char>[^\r\n]))", RegexOptions.CultureInvariant);

        private static readonly Regex CssResource = new Regex(@"@import|expression\s*\(|image(?:-set)?\s*\(", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>
        /// The HTML without references to local files or network shares outside src attributes
        /// (links, backgrounds, CSS urls, a base tag), so rendering the signature never opens a
        /// path, which for a network share could send Windows credentials.
        /// </summary>
        internal static string DropLocalReferences(string html)
        {
            var result = BaseTag.Replace(html ?? "", "");
            result = LinkAttribute.Replace(result, match =>
                IsLocalPath(System.Net.WebUtility.HtmlDecode(match.Groups["url"].Value)) ? match.Groups["attr"].Value + "\"\"" : match.Value);
            // Style attributes are read after HTML decoding, so they are checked decoded.
            result = StyleAttribute.Replace(result, match =>
                match.Groups["attr"].Value + "\"" + System.Net.WebUtility.HtmlEncode(CleanCss(System.Net.WebUtility.HtmlDecode(match.Groups["css"].Value))) + "\"");
            return StyleElement.Replace(result, match =>
                match.Groups["open"].Value + CleanCss(match.Groups["css"].Value) + match.Groups["close"].Value);
        }

        /// <summary>
        /// CSS whose urls are only web addresses, embedded data or attachments; any other url becomes
        /// "none", which fits every property that takes one. CSS escapes could spell a url the plain
        /// match misses, so the CSS is also read with escapes undone; if that shows any other
        /// resource, the whole CSS is dropped.
        /// </summary>
        internal static string CleanCss(string css)
        {
            var result = CssUrl.Replace(css ?? "", match => IsLinkedSource(Unquote(match.Groups["url"].Value)) ? match.Value : "none");
            var plain = CssEscape.Replace(result, match => match.Groups["hex"].Success ? CodePoint(match.Groups["hex"].Value) : match.Groups["char"].Value);
            var unsafeUrl = CssUrl.Matches(plain).Cast<Match>().Any(match => !IsLinkedSource(Unquote(match.Groups["url"].Value)));
            return unsafeUrl || CssResource.IsMatch(plain) ? "" : result;
        }

        // The character a CSS hex escape stands for; invalid code points become U+FFFD, as in CSS.
        private static string CodePoint(string hex)
        {
            var code = Convert.ToInt32(hex, 16);
            return char.ConvertFromUtf32(code == 0 || code > 0x10FFFF || (code >= 0xD800 && code <= 0xDFFF) ? 0xFFFD : code);
        }

        private static string Unquote(string value) => (value ?? "").Trim().Trim('"', '\'').Trim();

        // A file URL, a drive path, or a network path (\\server or //server).
        private static bool IsLocalPath(string url)
        {
            var value = Unquote(url);
            return value.IndexOf('\\') >= 0 || value.StartsWith("\\", StringComparison.Ordinal) || value.StartsWith("//", StringComparison.Ordinal)
                || value.StartsWith("/\\", StringComparison.Ordinal) || value.StartsWith("\\/", StringComparison.Ordinal)
                || value.StartsWith("file:", StringComparison.OrdinalIgnoreCase)
                || Regex.IsMatch(value, @"^[A-Za-z]:[\\/]");
        }

        /// <summary>
        /// The path below the signature folder that a picture URL in a signature names, or null
        /// unless it is a plain relative path (no scheme, drive, UNC, root, or "..").
        /// </summary>
        internal static string RelativeImagePath(string url)
        {
            if (string.IsNullOrWhiteSpace(url) || url.IndexOf(':') >= 0 || url.StartsWith("/", StringComparison.Ordinal)
                || url.StartsWith("\\", StringComparison.Ordinal))
            {
                return null;
            }
            string path;
            try
            {
                path = Uri.UnescapeDataString(url.Split('?', '#')[0]).Replace('/', '\\');
            }
            catch (UriFormatException)
            {
                return null;
            }
            var parts = path.Split('\\');
            if (parts.Length == 0 || parts.Any(part => part.Length == 0 || part == "." || part == ".." || part.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                || path.IndexOf(':') >= 0)
            {
                return null;
            }
            return path;
        }

        /// <summary>
        /// True for picture URLs Word fetches itself and Outlook keeps as links (web addresses,
        /// embedded data, attachments); every other source in a signature must be a file of the folder.
        /// </summary>
        internal static bool IsLinkedSource(string url)
        {
            return url != null && (url.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                || url.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                || url.StartsWith("cid:", StringComparison.OrdinalIgnoreCase)
                || url.StartsWith("data:", StringComparison.OrdinalIgnoreCase));
        }

        private static readonly Regex Volatile = new Regex(
            @"\sw:rsid\w*=""[^""]*""|\sw14:(paraId|textId)=""[^""]*""|<w:bookmark(Start|End)\b[^>]*/>|<w:lang\b[^>]*/>|<w:proofErr\b[^>]*/>",
            RegexOptions.CultureInvariant);

        // What is left of run properties once only the proofing language was in them.
        private static readonly Regex EmptyProperties = new Regex(@"<w:rPr>\s*</w:rPr>|<w:rPr/>", RegexOptions.CultureInvariant);

        private static readonly Regex Body = new Regex(@"<w:body>.*</w:body>", RegexOptions.Singleline | RegexOptions.CultureInvariant);

        private static readonly Regex Target = new Regex(@"\sTarget=""([^""]*)""", RegexOptions.CultureInvariant);

        private static readonly Regex Binary = new Regex(@"<pkg:binaryData>([^<]*)</pkg:binaryData>", RegexOptions.CultureInvariant);

        /// <summary>
        /// Identifies a signature's content from its range's WordOpenXML (flat package): the
        /// document body without what Word changes on its own (ids renewed on every read, proofing
        /// language and spelling marks, which change when the user types elsewhere), plus link
        /// targets and embedded pictures, so an edit to text, formatting, a link or a picture
        /// changes the result.
        /// </summary>
        internal static string Fingerprint(string wordOpenXml)
        {
            var xml = wordOpenXml ?? "";
            var body = EmptyProperties.Replace(Volatile.Replace(Body.Match(xml).Value, ""), "");
            var targets = Target.Matches(xml).Cast<Match>().Select(m => m.Groups[1].Value).OrderBy(t => t, StringComparer.Ordinal);
            var pictures = Binary.Matches(xml).Cast<Match>().Select(m => m.Groups[1].Value.Trim()).OrderBy(b => b, StringComparer.Ordinal);
            var text = body + "\n" + string.Join("\n", targets) + "\n" + string.Join("\n", pictures);
            using (var sha = System.Security.Cryptography.SHA256.Create())
            {
                return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(text)));
            }
        }

        private static readonly Regex Charset = new Regex(@"charset\s*=\s*[""']?([A-Za-z0-9_\-:.]+)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>
        /// Text of a signature file. Outlook writes the .htm in the charset its meta tag names
        /// (often windows-1252) and the .txt in UTF-16 with a byte order mark; a BOM wins, then the
        /// meta charset, then the system's ANSI code page.
        /// </summary>
        internal static string DecodeFile(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0)
            {
                return "";
            }
            Encoding encoding = null;
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            {
                encoding = Encoding.UTF8;
            }
            else if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            {
                encoding = Encoding.Unicode;
            }
            else if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
            {
                encoding = Encoding.BigEndianUnicode;
            }
            if (encoding != null)
            {
                return encoding.GetString(bytes, encoding.GetPreamble().Length, bytes.Length - encoding.GetPreamble().Length);
            }
            var head = Encoding.ASCII.GetString(bytes, 0, Math.Min(bytes.Length, 2048));
            var match = Charset.Match(head);
            if (match.Success)
            {
                try
                {
                    encoding = Encoding.GetEncoding(match.Groups[1].Value);
                }
                catch (ArgumentException)
                {
                    // An unknown charset name: fall through to the ANSI code page.
                }
            }
            return (encoding ?? Encoding.Default).GetString(bytes);
        }

        /// <summary>Valid signature names, once each, sorted for display.</summary>
        internal static List<string> Names(IEnumerable<string> files) =>
            files.Where(IsValidName).Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase).ToList();
    }
}
