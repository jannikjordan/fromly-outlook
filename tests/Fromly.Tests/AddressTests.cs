using Fromly.Core;
using Xunit;

namespace Fromly.Tests
{
    public class AddressTests
    {
        [Theory]
        [InlineData("a@b.com")]
        [InlineData("  a.b@sub.example.org ")]
        public void ValidAddresses(string value) => Assert.True(Address.IsValid(value));

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("   ")]
        [InlineData("nobody")]
        [InlineData("@b.com")]
        [InlineData("a@")]
        [InlineData("a@b")]
        [InlineData("a@.com")]
        [InlineData("a@b.")]
        [InlineData("a@@b.com")]
        [InlineData("a@b@c.com")]
        [InlineData("a b@c.com")]
        [InlineData("a@b.com, c@d.com")]
        [InlineData("<a@b.com>")]
        public void InvalidAddresses(string value) => Assert.False(Address.IsValid(value));

        [Fact]
        public void SameIgnoresCaseAndWhitespace() => Assert.True(Address.Same(" A@B.com", "a@b.COM "));

        [Fact]
        public void DifferentAddressesAreNotSame() => Assert.False(Address.Same("a@b.com", "c@b.com"));

        [Theory]
        [InlineData("", "")]
        [InlineData(null, null)]
        [InlineData("a@b.com", "")]
        [InlineData(" ", "a@b.com")]
        public void EmptyIsNeverSame(string a, string b) => Assert.False(Address.Same(a, b));
    }
}
