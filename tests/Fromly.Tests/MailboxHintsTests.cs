using System.Linq;
using System.Text;
using Fromly.Core;
using Xunit;

namespace Fromly.Tests
{
    public class MailboxHintsTests
    {
        private static string Hex(byte[] bytes) => string.Concat(bytes.Select(b => b.ToString("X2")));

        [Fact]
        public void FromHexDecodesBothCases() =>
            Assert.Equal(new byte[] { 0x00, 0xAB, 0xff }, MailboxHints.FromHex("00ABff"));

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("ABC")]
        [InlineData("ZZ")]
        public void FromHexRejectsNonHex(string value) => Assert.Null(MailboxHints.FromHex(value));

        [Fact]
        public void StringsFindsAsciiRuns()
        {
            var data = new byte[] { 0x00, 0x01 }
                .Concat(Encoding.ASCII.GetBytes("emsmdb.dll")).Concat(new byte[] { 0x00 })
                .Concat(Encoding.ASCII.GetBytes("/o=Org/cn=team")).Concat(new byte[] { 0x00, 0x7F })
                .ToArray();

            var strings = MailboxHints.Strings(MailboxHints.FromHex(Hex(data)));

            Assert.Contains("emsmdb.dll", strings);
            Assert.Contains("/o=Org/cn=team", strings);
        }

        [Fact]
        public void StringsFindsUtf16Runs()
        {
            var data = new byte[] { 0x05 }.Concat(Encoding.Unicode.GetBytes("team@example.com")).Concat(new byte[] { 0x00, 0x00 }).ToArray();

            Assert.Contains("team@example.com", MailboxHints.Strings(data));
        }

        [Fact]
        public void StringsIgnoresShortRuns() =>
            Assert.Empty(MailboxHints.Strings(Encoding.ASCII.GetBytes("ab\0cd")));

        [Fact]
        public void StringsOfNullIsEmpty() => Assert.Empty(MailboxHints.Strings(null));

        [Fact]
        public void AddressesFindsEachAddressOnce() =>
            Assert.Equal(
                new[] { "team@example.com", "sales@example.co.uk" },
                MailboxHints.Addresses(new[] { "SMTP:team@example.com", "Sales <sales@example.co.uk>; TEAM@example.com" }));

        [Fact]
        public void AddressesIgnoresTextWithoutAddresses() =>
            Assert.Empty(MailboxHints.Addresses(new[] { "emsmdb.dll", "/o=Org/cn=team", "user@host" }));

        [Fact]
        public void AlternateMailboxesReadsEveryEntry()
        {
            const string xml = @"<?xml version=""1.0"" encoding=""utf-8""?>
<Autodiscover xmlns=""http://schemas.microsoft.com/exchange/autodiscover/responseschema/2006"">
  <Response xmlns=""http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a"">
    <Account>
      <AlternateMailboxes>
        <AlternateMailbox>
          <Type>Delegate</Type>
          <DisplayName>Team</DisplayName>
          <LegacyDN>/o=Org/cn=team</LegacyDN>
          <Server>server.example.com</Server>
          <SmtpAddress>team@example.com</SmtpAddress>
          <OwnerSmtpAddress>team@example.com</OwnerSmtpAddress>
        </AlternateMailbox>
        <AlternateMailbox>
          <Type>Archive</Type>
          <DisplayName>Online Archive</DisplayName>
          <SmtpAddress>archive@example.com</SmtpAddress>
        </AlternateMailbox>
      </AlternateMailboxes>
    </Account>
  </Response>
</Autodiscover>";

            var mailboxes = MailboxHints.AlternateMailboxes(xml);

            Assert.Equal(2, mailboxes.Count);
            Assert.Equal("Delegate", mailboxes[0].Type);
            Assert.Equal("Team", mailboxes[0].DisplayName);
            Assert.Equal("team@example.com", mailboxes[0].SmtpAddress);
            Assert.Equal("team@example.com", mailboxes[0].OwnerSmtpAddress);
            Assert.Equal("/o=Org/cn=team", mailboxes[0].LegacyDn);
            Assert.Equal("Archive", mailboxes[1].Type);
            Assert.Equal("", mailboxes[1].LegacyDn);
        }

        [Theory]
        [InlineData(null)]
        [InlineData("  ")]
        [InlineData("<Autodiscover />")]
        public void AlternateMailboxesIsEmptyWithoutEntries(string xml) =>
            Assert.Empty(MailboxHints.AlternateMailboxes(xml));

        [Fact]
        public void AlternateMailboxesRejectsDtd() =>
            Assert.ThrowsAny<System.Xml.XmlException>(() => MailboxHints.AlternateMailboxes(
                "<!DOCTYPE a [<!ENTITY x \"y\">]><a>&x;</a>"));
    }
}
