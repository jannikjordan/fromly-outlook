using System;
using System.Text;
using System.Text.RegularExpressions;

namespace Fromly.Core
{
    /// <summary>
    /// Makes a signature's HTML safe to render in Outlook's editor: a small tokenizer walks the real
    /// tags and attributes (also inside Office's conditional comments, which Word renders), so a
    /// reference hidden inside another attribute's value is never mistaken for one. Rendering must
    /// never open a local or network path, which for a network share could send Windows credentials.
    /// </summary>
    internal static class SignatureHtml
    {
        // A CSS escape: a backslash with up to six hex digits and one optional white space, or any other character.
        private static readonly Regex CssEscape = new Regex(@"\\(?:(?<hex>[0-9A-Fa-f]{1,6})[ \t\n]?|(?<char>[^\n]))", RegexOptions.CultureInvariant);

        private static readonly Regex DrivePath = new Regex(@"^[A-Za-z]:[\\/]", RegexOptions.CultureInvariant);

        /// <summary>
        /// The HTML with every src attribute passed through <paramref name="source"/> (decoded value
        /// in, new value out), local and network paths removed from all other attributes, CSS
        /// cleaned (<see cref="CleanCss"/>), and base tags, scripts and plain comments dropped.
        /// </summary>
        internal static string Sanitize(string html, Func<string, string> source)
        {
            var output = new StringBuilder((html ?? "").Length);
            var text = html ?? "";
            var i = 0;
            while (i < text.Length)
            {
                if (text[i] != '<')
                {
                    var next = text.IndexOf('<', i);
                    next = next < 0 ? text.Length : next;
                    output.Append(text, i, next - i);
                    i = next;
                }
                else if (string.CompareOrdinal(text, i, "<!--", 0, 4) == 0)
                {
                    i = Comment(text, i, output, source);
                }
                else if (i + 1 < text.Length && text[i + 1] == '!')
                {
                    // Declarations and Office's revealed conditionals (<![if !vml]>, <![endif]>) carry no attributes.
                    var end = text.IndexOf('>', i);
                    end = end < 0 ? text.Length - 1 : end;
                    output.Append(text, i, end + 1 - i);
                    i = end + 1;
                }
                else if (i + 1 < text.Length && (char.IsLetter(text[i + 1]) || text[i + 1] == '/'))
                {
                    i = Tag(text, i, output, source);
                }
                else
                {
                    output.Append("&lt;");
                    i++;
                }
            }
            return output.ToString();
        }

        // Office's hidden conditionals (<!--[if gte vml 1]> ... <![endif]-->) hold markup Word renders,
        // so their content is sanitized like the rest; other comments are dropped.
        private static int Comment(string text, int start, StringBuilder output, Func<string, string> source)
        {
            var close = text.IndexOf("-->", start + 4, StringComparison.Ordinal);
            var end = close < 0 ? text.Length : close + 3;
            if (string.CompareOrdinal(text, start + 4, "[if", 0, 3) != 0)
            {
                return end;
            }
            var header = text.IndexOf(']', start);
            var endif = text.IndexOf("<![endif]-->", start, StringComparison.OrdinalIgnoreCase);
            if (header < 0 || endif < 0 || text.IndexOf('>', header) != header + 1 || header > endif)
            {
                return end;
            }
            output.Append(text, start, header + 2 - start);
            output.Append(Sanitize(text.Substring(header + 2, endif - header - 2), source));
            output.Append("<![endif]-->");
            return endif + "<![endif]-->".Length;
        }

        private static int Tag(string text, int start, StringBuilder output, Func<string, string> source)
        {
            var i = start + 1;
            var closing = text[i] == '/';
            if (closing)
            {
                i++;
            }
            var nameStart = i;
            while (i < text.Length && !char.IsWhiteSpace(text[i]) && text[i] != '>' && text[i] != '/')
            {
                i++;
            }
            var name = text.Substring(nameStart, i - nameStart);
            var tag = new StringBuilder("<" + (closing ? "/" : "") + name);
            var selfClosing = false;
            while (i < text.Length && text[i] != '>')
            {
                if (char.IsWhiteSpace(text[i]))
                {
                    i++;
                    continue;
                }
                if (text[i] == '/')
                {
                    selfClosing = true;
                    i++;
                    continue;
                }
                var attrStart = i;
                while (i < text.Length && !char.IsWhiteSpace(text[i]) && text[i] != '>' && text[i] != '=' && text[i] != '/')
                {
                    i++;
                }
                var attr = text.Substring(attrStart, i - attrStart);
                while (i < text.Length && char.IsWhiteSpace(text[i]))
                {
                    i++;
                }
                string value = null;
                if (i < text.Length && text[i] == '=')
                {
                    i++;
                    while (i < text.Length && char.IsWhiteSpace(text[i]))
                    {
                        i++;
                    }
                    if (i < text.Length && (text[i] == '"' || text[i] == '\''))
                    {
                        var quote = text[i];
                        var close = text.IndexOf(quote, i + 1);
                        close = close < 0 ? text.Length : close;
                        value = text.Substring(i + 1, close - i - 1);
                        i = Math.Min(text.Length, close + 1);
                    }
                    else
                    {
                        var valueStart = i;
                        while (i < text.Length && !char.IsWhiteSpace(text[i]) && text[i] != '>')
                        {
                            i++;
                        }
                        value = text.Substring(valueStart, i - valueStart);
                    }
                }
                if (attr.Length == 0)
                {
                    i++;
                    continue;
                }
                var kept = Attribute(attr, value == null ? null : System.Net.WebUtility.HtmlDecode(value), source);
                if (kept != null || value == null)
                {
                    tag.Append(' ').Append(attr);
                    if (value != null)
                    {
                        tag.Append("=\"").Append(Encode(kept)).Append('"');
                    }
                }
            }
            var end = Math.Min(text.Length, i + 1);
            var lower = name.ToLowerInvariant();
            if (lower == "base" || lower == "script")
            {
                // A base would redirect every relative reference; scripts never run in a signature.
                return lower == "script" && !closing ? SkipRaw(text, end, "script") : end;
            }
            if (lower == "style" && !closing)
            {
                // HTML ignores "/>" on a style element: its content runs to the closing tag either way.
                output.Append(tag).Append('>');
                var close = RawEnd(text, end, "style");
                output.Append(CleanCss(text.Substring(end, close - end)));
                return close;
            }
            output.Append(tag).Append(selfClosing ? " />" : ">");
            return end;
        }

        // The value an attribute keeps; null drops the attribute.
        private static string Attribute(string name, string value, Func<string, string> source)
        {
            if (value == null)
            {
                return null;
            }
            var local = name.Substring(name.IndexOf(':') + 1).ToLowerInvariant();
            if (local == "src")
            {
                if (Signature.IsLinkedSource(value.Trim()))
                {
                    return value;
                }
                return source?.Invoke(value) ?? "";
            }
            if (local == "srcset")
            {
                return null;
            }
            if (local == "style")
            {
                return CleanCss(value);
            }
            return IsLocalPath(value) ? "" : value;
        }

        /// <summary>
        /// CSS whose urls are only web addresses, embedded data or attachments; any other url becomes
        /// "none", which fits every property that takes one. Comments are dropped. CSS that imports
        /// other CSS or uses another resource function (expression, image, image-set) is dropped
        /// whole. Names are read with their CSS escapes undone, token by token, so an escape cannot
        /// disguise a url.
        /// </summary>
        internal static string CleanCss(string css)
        {
            // CSS reads CR LF, CR and form feed as one line break.
            var text = (css ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Replace('\f', '\n');
            var output = new StringBuilder(text.Length);
            var i = 0;
            while (i < text.Length)
            {
                var c = text[i];
                if (c == '/' && i + 1 < text.Length && text[i + 1] == '*')
                {
                    var close = text.IndexOf("*/", i + 2, StringComparison.Ordinal);
                    i = close < 0 ? text.Length : close + 2;
                    output.Append(' ');
                }
                else if (c == '"' || c == '\'')
                {
                    var end = StringEnd(text, i);
                    output.Append(text, i, end - i);
                    i = end;
                }
                else if (c == '@' && i + 1 < text.Length && IsIdentStart(text, i + 1))
                {
                    var start = i++;
                    if (string.Equals(ReadIdent(text, ref i), "import", StringComparison.OrdinalIgnoreCase))
                    {
                        return "";
                    }
                    output.Append(text, start, i - start);
                }
                else if (IsIdentStart(text, i))
                {
                    var start = i;
                    var name = ReadIdent(text, ref i).ToLowerInvariant();
                    if (i < text.Length && text[i] == '(')
                    {
                        if (name == "expression" || name == "image" || name.EndsWith("image-set", StringComparison.Ordinal))
                        {
                            return "";
                        }
                        if (name == "url")
                        {
                            var end = UrlEnd(text, i, out var value);
                            if (end > 0 && Signature.IsLinkedSource(value.Trim()))
                            {
                                output.Append(text, start, end - start);
                            }
                            else
                            {
                                output.Append("none");
                            }
                            i = end > 0 ? end : text.Length;
                            continue;
                        }
                    }
                    output.Append(text, start, i - start);
                }
                else
                {
                    output.Append(c);
                    i++;
                }
            }
            return output.ToString();
        }

        private static bool IsNameChar(char c) => char.IsLetterOrDigit(c) || c == '-' || c == '_' || c > 0x7F;

        // An identifier starts with a letter, "_", "-", a non-ASCII character, or an escape.
        private static bool IsIdentStart(string css, int i)
        {
            var c = css[i];
            if (c == '\\')
            {
                return i + 1 < css.Length && css[i + 1] != '\n';
            }
            return char.IsLetter(c) || c == '_' || c == '-' || c > 0x7F;
        }

        // Reads an identifier from i, moving i past it, and returns it with its escapes undone.
        private static string ReadIdent(string css, ref int i)
        {
            var name = new StringBuilder();
            while (i < css.Length)
            {
                if (css[i] == '\\' && i + 1 < css.Length && css[i + 1] != '\n')
                {
                    var match = CssEscape.Match(css, i);
                    name.Append(match.Groups["hex"].Success ? CodePoint(match.Groups["hex"].Value) : match.Groups["char"].Value);
                    i += match.Length;
                }
                else if (IsNameChar(css[i]))
                {
                    name.Append(css[i++]);
                }
                else
                {
                    break;
                }
            }
            return name.ToString();
        }

        // The index after a quoted string that starts at i (a line break or the end also ends it).
        private static int StringEnd(string css, int i)
        {
            var quote = css[i];
            var j = i + 1;
            while (j < css.Length && css[j] != quote && css[j] != '\n')
            {
                j += css[j] == '\\' ? 2 : 1;
            }
            return Math.Min(css.Length, j + 1);
        }

        // The index after the url's closing parenthesis, or -1 if there is none; value is the url
        // with its escapes undone. paren is the index of "(".
        private static int UrlEnd(string css, int paren, out string value)
        {
            var j = paren + 1;
            while (j < css.Length && char.IsWhiteSpace(css[j]))
            {
                j++;
            }
            int end;
            string raw;
            if (j < css.Length && (css[j] == '"' || css[j] == '\''))
            {
                var stringEnd = StringEnd(css, j);
                raw = css.Substring(j + 1, Math.Max(0, stringEnd - j - 2));
                j = stringEnd;
                while (j < css.Length && char.IsWhiteSpace(css[j]))
                {
                    j++;
                }
                end = j < css.Length && css[j] == ')' ? j + 1 : -1;
            }
            else
            {
                // An escaped ")" belongs to the url.
                var close = j;
                while (close < css.Length && css[close] != ')')
                {
                    close += css[close] == '\\' ? 2 : 1;
                }
                close = close < css.Length ? close : -1;
                raw = close < 0 ? "" : css.Substring(j, close - j);
                end = close < 0 ? -1 : close + 1;
            }
            value = CssEscape.Replace(raw.Replace("\\\n", ""), match => match.Groups["hex"].Success ? CodePoint(match.Groups["hex"].Value) : match.Groups["char"].Value);
            return end;
        }

        // A file URL, a drive path, or a network path; a backslash anywhere is enough.
        internal static bool IsLocalPath(string url)
        {
            var value = Unquote(url);
            return value.IndexOf('\\') >= 0 || value.StartsWith("//", StringComparison.Ordinal)
                || value.StartsWith("file:", StringComparison.OrdinalIgnoreCase)
                || DrivePath.IsMatch(value);
        }

        // The character a CSS hex escape stands for; invalid code points become U+FFFD, as in CSS.
        private static string CodePoint(string hex)
        {
            var code = Convert.ToInt64(hex, 16);
            return char.ConvertFromUtf32(code == 0 || code > 0x10FFFF || (code >= 0xD800 && code <= 0xDFFF) ? 0xFFFD : (int)code);
        }

        private static string Unquote(string value) => (value ?? "").Trim().Trim('"', '\'').Trim();

        // Quotes, ampersands and angle brackets only, so other characters stay as the author wrote them.
        private static string Encode(string value) =>
            value.Replace("&", "&amp;").Replace("\"", "&quot;").Replace("<", "&lt;").Replace(">", "&gt;");

        // Where raw text ends: the first "</name" followed by white space, "/" or ">", as HTML reads it.
        private static int RawEnd(string text, int start, string name)
        {
            var from = start;
            while (true)
            {
                var close = text.IndexOf("</" + name, from, StringComparison.OrdinalIgnoreCase);
                if (close < 0)
                {
                    return text.Length;
                }
                var after = close + 2 + name.Length;
                if (after >= text.Length || char.IsWhiteSpace(text[after]) || text[after] == '/' || text[after] == '>')
                {
                    return close;
                }
                from = after;
            }
        }

        private static int SkipRaw(string text, int start, string name)
        {
            var close = RawEnd(text, start, name);
            var end = close < text.Length ? text.IndexOf('>', close) : -1;
            return end < 0 ? text.Length : end + 1;
        }
    }
}
