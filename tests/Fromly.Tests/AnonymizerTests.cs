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
            Assert.Equal("Online Archive - user1@domain1.example", mask.Name("Online Archive - jane@contoso.com"));
        }

        [Fact]
        public void NamesAreReplacedInLaterText()
        {
            var mask = new Anonymizer(true);

            Assert.Equal("name1", mask.Name("Sales Team"));
            Assert.Equal("name2", mask.Name("Jane Doe"));
            Assert.Equal("name1", mask.Name("sales team"));
            Assert.Equal("/o=Org/cn=name1 and name2", mask.Text("/o=Org/cn=Sales Team and Jane Doe"));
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
    }
}
