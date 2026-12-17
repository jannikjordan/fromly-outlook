using Fromly.Core;
using Xunit;

namespace Fromly.Tests
{
    public class AnonymizerTests
    {
        [Fact]
        public void DisabledKeepsEverything()
        {
            var mask = new Anonymizer(false);

            Assert.Equal("Jane Doe", mask.Name("Jane Doe"));
            Assert.Equal(@"C:\Users\jane\mail.pst", mask.Path(@"C:\Users\jane\mail.pst"));
            Assert.Equal("jane@contoso.com", mask.Text("jane@contoso.com"));
        }

        [Fact]
        public void SameAddressGetsSamePlaceholder()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("user1@domain1.example", mask.Text("jane@contoso.com"));
            Assert.Equal("user2@domain1.example", mask.Text("team@contoso.com"));
            Assert.Equal("user1@domain1.example", mask.Text("JANE@contoso.com"));
            Assert.Equal("user3@domain2.example", mask.Text("jane@fabrikam.com"));
        }

        [Fact]
        public void PlaceholdersAreNotReplacedAgain()
        {
            var mask = new Anonymizer(true);
            var once = mask.Text("Store jane@contoso.com on mail.contoso.com");

            Assert.Equal(once, mask.Text(once));
        }

        [Fact]
        public void NameThatIsAnAddressStaysAnAddress()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("user1@domain1.example", mask.Name("jane@contoso.com"));
            Assert.Equal("name1 - user1@domain1.example", mask.Name("Online Archive - jane@contoso.com"));
        }

        [Fact]
        public void NamesAreReplacedInLaterText()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("name1", mask.Name("Sales Team"));
            Assert.Equal("name2", mask.Name("Jane Doe"));
            Assert.Equal("name1", mask.Name("sales team"));
            Assert.Equal("/o=org1/cn=name1 and name2", mask.Text("/o=Org/cn=Sales Team and Jane Doe"));
        }

        [Fact]
        public void PathKeepsRootAndExtension()
        {
            var mask = new Anonymizer(true);

            Assert.Equal(@"C:\...\file1.pst", mask.Path(@"C:\Users\jane\Documents\Archive 2019.pst"));
            Assert.Equal(@"\\share\...\file2.pst", mask.Path(@"\\fs01\home\jane\old.pst"));
            Assert.Equal(@"The file C:\...\file1.pst cannot be found.",
                mask.Text(@"The file C:\Users\jane\Documents\Archive 2019.pst cannot be found."));
        }

        [Fact]
        public void HostsAreReplacedExceptPublicOnesAndFiles()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("domain1.example | outlook.office365.com | emsmdb.dll",
                mask.Text("mail.contoso.com | outlook.office365.com | emsmdb.dll"));
        }

        [Fact]
        public void FieldNamesAndVersionsStay()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("Session.DefaultStore: 16.0.20625.20000", mask.Text("Session.DefaultStore: 16.0.20625.20000"));
        }

        [Fact]
        public void UserFolderIsHidden()
        {
            var mask = new Anonymizer(true);

            Assert.Equal(@"C:\Users\user\AppData\Local\Fromly", mask.Text(@"C:\Users\jane.doe\AppData\Local\Fromly"));
        }

        [Fact]
        public void DnAliasAndOrganizationAreReplaced()
        {
            var mask = new Anonymizer(true);
            var dn = "EMSMDB.DLL | /o=Fabrikam/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=0123456789abcdef0123456789abcdef-Jane Do";
            var upper = "/O=FABRIKAM/OU=EXCHANGE ADMINISTRATIVE GROUP (FYDIBOHF23SPDLT)/CN=RECIPIENTS/CN=0123456789ABCDEF0123456789ABCDEF-JANE DO";

            Assert.Equal("EMSMDB.DLL | /o=org1/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=0123456789abcdef0123456789abcdef-alias1", mask.Text(dn));
            Assert.Equal("/O=org1/OU=EXCHANGE ADMINISTRATIVE GROUP (FYDIBOHF23SPDLT)/CN=RECIPIENTS/CN=0123456789ABCDEF0123456789ABCDEF-alias1", mask.Text(upper));
        }

        [Fact]
        public void CutOffAddressInDnIsReplaced()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("/cn=0123456789abcdef0123456789abcdef-alias1", mask.Text("/cn=0123456789abcdef0123456789abcdef-j@fabrik"));
        }

        [Fact]
        public void ExchangeOnlineOrganizationStays()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("/o=ExchangeLabs/ou=x", mask.Text("/o=ExchangeLabs/ou=x"));
        }

        [Fact]
        public void DataFileInErrorMessageIsReplaced()
        {
            var mask = new Anonymizer(true);
            var message = @"Die Datei ""C:\Users\jane\Downloads\Delivery notes.pst"" ist keine Outlook-Datendatei (.pst).";

            var once = mask.Text(message);

            Assert.Equal(@"Die Datei ""C:\...\file1.pst"" ist keine Outlook-Datendatei (.pst).", once);
            Assert.Equal(once, mask.Text(once));
        }

        [Fact]
        public void NameAroundAnAddressIsReplacedToo()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("name1 (user1@domain1.example)", mask.Name("Sales Team (sales@contoso.com)"));
            Assert.Equal("Owner: name1", mask.Text("Owner: Sales Team"));
        }

        [Fact]
        public void UppercaseAndLongHostsAreReplaced()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("domain1.example | domain2.example", mask.Text("EXCH01.CORP.CONTOSO.COM | mail.contoso.internal"));
        }

        [Fact]
        public void TypeNamesAndPublicHostsInCapitalsStay()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("System.Runtime.InteropServices.COMException at OUTLOOK.OFFICE365.COM",
                mask.Text("System.Runtime.InteropServices.COMException at OUTLOOK.OFFICE365.COM"));
        }

        [Fact]
        public void LegacyDnRecipientAndServerAreReplaced()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("/o=org1/ou=First/cn=Recipients/cn=alias1 | /cn=Configuration/cn=Servers/cn=server1/cn=Microsoft Private MDB",
                mask.Text("/o=Contoso/ou=First/cn=Recipients/cn=jsmith | /cn=Configuration/cn=Servers/cn=EXCH01/cn=Microsoft Private MDB"));
        }
    }
}
