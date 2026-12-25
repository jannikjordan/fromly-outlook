using System.Text;
using Fromly.Core;
using Xunit;

namespace Fromly.Tests
{
    public class SignatureTests
    {
        private static ProfileSettings Mapped(string address, string newMail, string reply, bool switchOnChange = true)
        {
            var settings = new ProfileSettings { SwitchSignaturesOnFromChange = switchOnChange };
            settings.Signatures[address] = new SignatureChoice { NewMail = newMail, Reply = reply };
            return settings;
        }

        [Theory]
        [InlineData("Standard")]
        [InlineData("Support team")]
        [InlineData("Grüße (kurz)")]
        [InlineData("v1.2 final")]
        public void PlainNamesAreValid(string name) => Assert.True(Signature.IsValidName(name));

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("  ")]
        [InlineData("..")]
        [InlineData(".")]
        [InlineData("..\\evil")]
        [InlineData("../evil")]
        [InlineData("C:\\Windows\\win")]
        [InlineData("\\\\server\\share\\x")]
        [InlineData("name.")]
        [InlineData("name ")]
        [InlineData(" name")]
        [InlineData("a:b")]
        [InlineData("a*b")]
        [InlineData("<none>")]
        [InlineData("CON")]
        [InlineData("con.htm")]
        [InlineData("LPT1")]
        [InlineData("NUL.txt")]
        public void UnsafeNamesAreInvalid(string name) => Assert.False(Signature.IsValidName(name));

        [Fact]
        public void TooLongNameIsInvalid() => Assert.False(Signature.IsValidName(new string('a', 256)));

        [Fact]
        public void CleanKeepsTheNoneMarker()
        {
            Assert.Equal(Signature.NoneValue, Signature.Clean(Signature.NoneValue));
            Assert.Equal("Standard", Signature.Clean("Standard"));
            Assert.Null(Signature.Clean("..\\x"));
        }

        [Fact]
        public void OnOpenLeavesUnmappedSendersAlone() =>
            Assert.Equal(SignatureAction.Keep, Signature.OnOpen(new ProfileSettings(), "a@x.com", false, "Standard").Action);

        [Fact]
        public void OnOpenInsertsTheMappedSignature()
        {
            var target = Signature.OnOpen(Mapped("team@x.com", "Team", "Team short"), "TEAM@x.com", false, null);

            Assert.Equal(SignatureAction.Insert, target.Action);
            Assert.Equal("Team", target.Name);
        }

        [Fact]
        public void OnOpenUsesTheReplySignatureForReplies() =>
            Assert.Equal("Team short", Signature.OnOpen(Mapped("team@x.com", "Team", "Team short"), "team@x.com", true, null).Name);

        [Fact]
        public void OnOpenRemovesWhenMappedToNone() =>
            Assert.Equal(SignatureAction.Remove,
                Signature.OnOpen(Mapped("team@x.com", Signature.NoneValue, null), "team@x.com", false, "Standard").Action);

        [Fact]
        public void OnOpenKeepsWhenOnlyTheOtherKindIsMapped() =>
            Assert.Equal(SignatureAction.Keep, Signature.OnOpen(Mapped("team@x.com", null, "Team short"), "team@x.com", false, "Standard").Action);

        [Fact]
        public void OnChangeToAMappedSenderInserts()
        {
            var target = Signature.OnChange(Mapped("team@x.com", "Team", null), "me@x.com", "team@x.com", false, "Standard");

            Assert.Equal(SignatureAction.Insert, target.Action);
            Assert.Equal("Team", target.Name);
        }

        [Fact]
        public void OnChangeBackToAnUnmappedSenderRestoresOutlooksSignature()
        {
            var target = Signature.OnChange(Mapped("team@x.com", "Team", null), "team@x.com", "me@x.com", false, "Standard");

            Assert.Equal(SignatureAction.Insert, target.Action);
            Assert.Equal("Standard", target.Name);
        }

        [Fact]
        public void OnChangeBackToASenderWithoutOutlookSignatureRemoves() =>
            Assert.Equal(SignatureAction.Remove,
                Signature.OnChange(Mapped("team@x.com", "Team", null), "team@x.com", "me@x.com", false, Signature.NoneValue).Action);

        [Fact]
        public void OnChangeKeepsWhenOutlooksSignatureIsUnknown() =>
            Assert.Equal(SignatureAction.Keep,
                Signature.OnChange(Mapped("team@x.com", "Team", null), "team@x.com", "me@x.com", false, null).Action);

        [Fact]
        public void OnChangeBetweenUnmappedSendersKeeps() =>
            Assert.Equal(SignatureAction.Keep,
                Signature.OnChange(Mapped("team@x.com", "Team", null), "me@x.com", "other@x.com", false, "Standard").Action);

        [Fact]
        public void OnChangeToTheSameSenderKeeps() =>
            Assert.Equal(SignatureAction.Keep,
                Signature.OnChange(Mapped("team@x.com", "Team", null), "team@x.com", " TEAM@x.com", false, "Standard").Action);

        [Fact]
        public void OnChangeDoesNothingWhenSwitchingIsOff() =>
            Assert.Equal(SignatureAction.Keep,
                Signature.OnChange(Mapped("team@x.com", "Team", null, switchOnChange: false), "me@x.com", "team@x.com", false, null).Action);

        [Fact]
        public void TargetsCompareByActionAndName()
        {
            Assert.True(SignatureTarget.Insert("Team").SameAs(SignatureTarget.Insert("team")));
            Assert.False(SignatureTarget.Insert("Team").SameAs(SignatureTarget.Insert("Other")));
            Assert.False(SignatureTarget.Remove.SameAs(null));
        }

        [Fact]
        public void RegistryTextReadsStringsAndUtf16Binary()
        {
            Assert.Equal("Standard", Signature.DecodeRegistryText("Standard\0"));
            Assert.Equal("Grüße", Signature.DecodeRegistryText(Encoding.Unicode.GetBytes("Grüße\0")));
            Assert.Null(Signature.DecodeRegistryText(new byte[] { 1, 2, 3 }));
            Assert.Null(Signature.DecodeRegistryText(42));
        }

        [Fact]
        public void RegistryNameRejectsPaths() =>
            Assert.Null(Signature.DecodeRegistryName(Encoding.Unicode.GetBytes("..\\..\\x\0")));

        private static string Clean(string html) => SignatureHtml.Sanitize(html, url => "cid:" + url.Replace("a_files/", ""));

        [Fact]
        public void SourcesAreRewrittenInAnyQuoting() =>
            Assert.Equal("<img src=\"cid:one.png\"><img SRC=\"cid:two%20x.png\"><img src=\"cid:three.png\" alt=\"x\"><v:imagedata src=\"cid:four.png\" />",
                Clean("<img src=\"a_files/one.png\"><img SRC='a_files/two%20x.png'><img src=a_files/three.png alt=x><v:imagedata src=\"a_files/four.png\"/>"));

        [Fact]
        public void LinkedSourcesStay() =>
            Assert.Equal("<img src=\"https://x.com/a.png\"><p>src is text</p>", Clean("<img src='https://x.com/a.png'><p>src is text</p>"));

        [Fact]
        public void SourceUrlsAreHtmlDecoded()
        {
            string seen = null;
            SignatureHtml.Sanitize("<img src=\"a_files/x.png?a=1&amp;b=2\">", url => seen = url);

            Assert.Equal("a_files/x.png?a=1&b=2", seen);
        }

        [Fact]
        public void SourcesWithoutAReplacementAreEmptied() =>
            Assert.Equal("<img src=\"\">", SignatureHtml.Sanitize("<img src=\"file:///C:/x.png\">", url => null));

        [Fact]
        public void AttributesInsideOtherValuesAreText() =>
            Assert.Equal("<img alt=\"src='https://example.test/\" src=\"cid:file://srv/share/x.png\" title=\"'\">",
                Clean("<img alt=\"src='https://example.test/\" src=\"file://srv/share/x.png\" title=\"'\">"));

        [Fact]
        public void ConditionalCommentsAreSanitizedInside() =>
            Assert.Equal("<!--[if gte vml 1]><v:imagedata src=\"cid:x.png\" o:href=\"\" /><![endif]--><![if !vml]><img src=\"cid:x.png\"><![endif]>",
                Clean("<!--[if gte vml 1]><v:imagedata src=\"a_files/x.png\" o:href=\"file:///C:/x.png\"/><![endif]--><![if !vml]><img src=\"a_files/x.png\"><![endif]>"));

        [Fact]
        public void PlainCommentsScriptsAndBaseAreDropped() =>
            Assert.Equal("<head></head><p>x</p>",
                Clean("<head><base href=\"file:///C:/\"><!-- <img src=\"\\\\srv\\x.png\"> --></head><script>var a = '<img src=\"//srv/x\">';</script><p>x</p>"));

        [Theory]
        [InlineData("<a href=\"\\\\srv\\share\\x\">x</a>", "<a href=\"\">x</a>")]
        [InlineData("<a href='file:///C:/x'>x</a>", "<a href=\"\">x</a>")]
        [InlineData("<td background=//srv/x.png>", "<td background=\"\">")]
        [InlineData("<a href=\"&quot;\\\\srv\\x&quot;\">x</a>", "<a href=\"\">x</a>")]
        [InlineData("<p style=\"background:url('\\\\srv\\x.png')\">", "<p style=\"background:none\">")]
        [InlineData("<div style='background-image: url(C:/x.png)'>", "<div style=\"background-image: none\">")]
        [InlineData("<p style=\"background:url(&quot;file://srv/share/x.png&quot;)\">", "<p style=\"background:none\">")]
        [InlineData("<p style=\"background:u&#114;l(file://srv/share/x.png)\">", "<p style=\"background:none\">")]
        [InlineData("<p style=\"background:url(a_files/x.png)\">", "<p style=\"background:none\">")]
        [InlineData("<img srcset=\"//srv/x.png 2x\" src=\"https://x.com/a.png\">", "<img src=\"https://x.com/a.png\">")]
        public void LocalReferencesAreDropped(string html, string expected) => Assert.Equal(expected, Clean(html));

        [Theory]
        [InlineData("p{background:\\75 rl(file://srv/x.png)}")]
        [InlineData("p{background:\\75\r\nrl(file://srv/x.png)}")]
        [InlineData("p{background:\\75\rrl(file://srv/x.png)}")]
        [InlineData("p{background:u\\rl('//srv/x.png')}")]
        [InlineData("p{background:url(\\66 ile://srv/x.png)}")]
        [InlineData("a{content:\"\\\"\"} p{background:\\75 rl(file://srv/share/x.png)}")]
        public void EscapedUrlsAreSeen(string css) => Assert.DoesNotContain("srv", SignatureHtml.CleanCss(css));

        [Theory]
        [InlineData("width:expression(alert(1))")]
        [InlineData("width:\\65 xpression(alert(1))")]
        [InlineData("@import '//srv/x.css';")]
        [InlineData("@\\69mport '//srv/x.css';")]
        [InlineData("background:-webkit-image-set('//srv/x.png' 1x)")]
        public void CssResourceFunctionsDropTheCss(string css) => Assert.Equal("", SignatureHtml.CleanCss(css));

        [Fact]
        public void StyleElementsAreCleaned() =>
            Assert.Equal("<style>@font-face{src:none} p{color:red}</style>",
                Clean("<style>@font-face{src:url(\\\\srv\\f.ttf)} p{color:red}</style>"));

        [Fact]
        public void StyleRunsToItsRealClosingTag() =>
            Assert.Equal("<style>  p{background:none}</style>",
                Clean("<style>/* </stylesheet> */ p{background:url(file://srv/share/x.png)}</style>"));

        [Fact]
        public void CssCommentsCannotHideAUrl() =>
            Assert.Equal("  p{background:none}  ",
                SignatureHtml.CleanCss("/* url('https://example.test/ */ p{background:url(file://srv/share/x.png)} /* ') */"));

        [Fact]
        public void CssStringsCannotHideAUrl() =>
            Assert.Equal("a{content:\"url('https://\"} p{background:none} b{content:\"')\"}",
                SignatureHtml.CleanCss("a{content:\"url('https://\"} p{background:url(file://srv/x.png)} b{content:\"')\"}"));

        [Fact]
        public void EscapedParenthesisStaysInTheUrl() =>
            Assert.Equal("p{background:url(https://x.com/a\\).png)}", SignatureHtml.CleanCss("p{background:url(https://x.com/a\\).png)}"));

        [Fact]
        public void AllowedCssUrlsStay() =>
            Assert.Equal("p{background:url( 'https://x.com/a.png' )} q{background:URL(data:image/png;base64,AA)}",
                SignatureHtml.CleanCss("p{background:url( 'https://x.com/a.png' )} q{background:URL(data:image/png;base64,AA)}"));

        [Fact]
        public void SelfClosedStyleStillHoldsCss() =>
            Assert.Equal("<style>p{background:none}</style>", Clean("<style/>p{background:url(//srv/x.png)}</style>"));

        [Fact]
        public void PlainStylesStay() =>
            Assert.Equal("<p style=\"font-family:&quot;Aptos&quot;;color:#1F2937\">Grüße</p>",
                Clean("<p style=\"font-family:&quot;Aptos&quot;;color:#1F2937\">Grüße</p>"));

        [Fact]
        public void WebAndMailLinksStay()
        {
            const string html = "<a href=\"https://x.com\">a</a><a href=\"mailto:a@x.com\">b</a><link rel=\"File-List\" href=\"Name_files/filelist.xml\"><p style=\"background:url(https://x.com/a.png)\">";

            Assert.Equal(html, Clean(html));
        }

        [Theory]
        [InlineData("Name_files/image001.png", "Name_files\\image001.png")]
        [InlineData("Name%20x_files/image%20001.png", "Name x_files\\image 001.png")]
        [InlineData("logo.png", "logo.png")]
        public void RelativeImagePathsResolve(string url, string expected) =>
            Assert.Equal(expected, Signature.RelativeImagePath(url));

        [Theory]
        [InlineData("../evil.png")]
        [InlineData("a/../../evil.png")]
        [InlineData("a/%2e%2e/evil.png")]
        [InlineData("..%2fevil.png")]
        [InlineData("/etc/x.png")]
        [InlineData("\\\\server\\share\\x.png")]
        [InlineData("//server/share/x.png")]
        [InlineData("file:///C:/x.png")]
        [InlineData("C:\\x.png")]
        [InlineData("https://x.com/a.png")]
        [InlineData("a//b.png")]
        [InlineData("")]
        public void OtherImagePathsAreRefused(string url) => Assert.Null(Signature.RelativeImagePath(url));

        [Theory]
        [InlineData("https://x.com/a.png", true)]
        [InlineData("HTTP://x.com/a.png", true)]
        [InlineData("cid:image001", true)]
        [InlineData("data:image/png;base64,AA", true)]
        [InlineData("file:///C:/x.png", false)]
        [InlineData("\\\\server\\x.png", false)]
        [InlineData("a_files/x.png", false)]
        public void LinkedSourcesAreRecognized(string url, bool linked) => Assert.Equal(linked, Signature.IsLinkedSource(url));

        private const string Package =
            "<pkg:package><pkg:part><pkg:xmlData><w:document><w:body><w:p w:rsidR=\"{0}\" w14:paraId=\"{1}\"><w:bookmarkStart w:id=\"0\" w:name=\"_MailAutoSig\"/>" +
            "<w:r><w:rPr>{2}</w:rPr><w:t>Best regards</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p></w:body></w:document></pkg:xmlData></pkg:part>" +
            "<pkg:part><Relationship Id=\"rId1\" Target=\"{3}\" TargetMode=\"External\"/></pkg:part>" +
            "<pkg:part><pkg:binaryData>{4}</pkg:binaryData></pkg:part></pkg:package>";

        private static string Xml(string rsid = "00A1", string para = "1A2B", string format = "", string link = "https://x.com", string picture = "AAAA") =>
            string.Format(Package, rsid, para, format, link, picture);

        [Fact]
        public void FingerprintIgnoresIdsWordRenews() =>
            Assert.Equal(Signature.Fingerprint(Xml()), Signature.Fingerprint(Xml(rsid: "00B2", para: "3C4D")));

        [Fact]
        public void FingerprintIgnoresProofingMarks() =>
            Assert.Equal(Signature.Fingerprint(Xml(format: "")),
                Signature.Fingerprint(Xml(format: "<w:lang w:val=\"en-US\" w:eastAsia=\"de-DE\"/><w:proofErr w:type=\"spellStart\"/>")));

        [Fact]
        public void FingerprintSeesFormatting() =>
            Assert.NotEqual(Signature.Fingerprint(Xml()), Signature.Fingerprint(Xml(format: "<w:i/>")));

        [Fact]
        public void FingerprintSeesLinkTargets() =>
            Assert.NotEqual(Signature.Fingerprint(Xml()), Signature.Fingerprint(Xml(link: "https://evil.example")));

        [Fact]
        public void FingerprintSeesPictures() =>
            Assert.NotEqual(Signature.Fingerprint(Xml()), Signature.Fingerprint(Xml(picture: "BBBB")));

        [Fact]
        public void FileWithUtf8BomIsUtf8() =>
            Assert.Equal("Grüße", Signature.DecodeFile(Concat(new byte[] { 0xEF, 0xBB, 0xBF }, Encoding.UTF8.GetBytes("Grüße"))));

        [Fact]
        public void FileWithUtf16BomIsUtf16() =>
            Assert.Equal("Grüße", Signature.DecodeFile(Concat(new byte[] { 0xFF, 0xFE }, Encoding.Unicode.GetBytes("Grüße"))));

        [Fact]
        public void HtmlFollowsItsMetaCharset()
        {
            var html = "<html><head><meta http-equiv=Content-Type content=\"text/html; charset=windows-1252\"></head><body>Grüße</body></html>";

            Assert.Contains("Grüße", Signature.DecodeFile(Encoding.GetEncoding(1252).GetBytes(html)));
        }

        [Fact]
        public void HtmlWithUtf8MetaIsUtf8() =>
            Assert.Contains("Grüße", Signature.DecodeFile(Encoding.UTF8.GetBytes("<meta charset=\"utf-8\"><p>Grüße</p>")));

        [Fact]
        public void EmptyFileIsEmpty() => Assert.Equal("", Signature.DecodeFile(new byte[0]));

        private static byte[] Concat(byte[] a, byte[] b)
        {
            var result = new byte[a.Length + b.Length];
            a.CopyTo(result, 0);
            b.CopyTo(result, a.Length);
            return result;
        }
    }
}
