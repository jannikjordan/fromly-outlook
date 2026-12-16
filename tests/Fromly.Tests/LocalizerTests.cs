using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Fromly.Core;
using Xunit;

namespace Fromly.Tests
{
    public class LocalizerTests
    {
        private static readonly Dictionary<string, string> English = Localizer.LoadPack("en");

        public static IEnumerable<object[]> Languages() =>
            Localizer.AvailableLanguages().Select(l => new object[] { l });

        [Fact]
        public void EnglishPackIsEmbedded() => Assert.NotEmpty(English);

        [Theory]
        [MemberData(nameof(Languages))]
        public void PackHasExactlyTheEnglishKeys(string language)
        {
            var pack = Localizer.LoadPack(language);

            Assert.Equal(English.Keys.OrderBy(k => k), pack.Keys.OrderBy(k => k));
        }

        [Theory]
        [MemberData(nameof(Languages))]
        public void PackHasNoEmptyValues(string language)
        {
            var empty = Localizer.LoadPack(language).Where(p => string.IsNullOrWhiteSpace(p.Value)).Select(p => p.Key);

            Assert.Empty(empty);
        }

        [Fact]
        public void ExactCulturePicksItsPack() =>
            Assert.Equal("de", Localizer.For(new CultureInfo("de")).Language);

        [Fact]
        public void RegionalCultureFallsBackToNeutralPack() =>
            Assert.Equal("de", Localizer.For(new CultureInfo("de-AT")).Language);

        [Fact]
        public void FirstPreferredCultureWithAPackWins() =>
            Assert.Equal("fr", Localizer.For(new CultureInfo("ja-JP"), new CultureInfo("fr-CA"), new CultureInfo("de")).Language);

        [Fact]
        public void NullCulturesAreSkipped() =>
            Assert.Equal("de", Localizer.For(null, new CultureInfo("de")).Language);

        [Fact]
        public void UnknownCultureFallsBackToEnglish()
        {
            var localizer = Localizer.For(new CultureInfo("ja-JP"));

            Assert.Equal("en", localizer.Language);
            Assert.Equal(English["dialog.title"], localizer["dialog.title"]);
        }

        [Fact]
        public void NoCultureFallsBackToEnglish() => Assert.Equal("en", Localizer.For().Language);

        [Fact]
        public void PackTextDiffersFromEnglish() =>
            Assert.NotEqual(English["dialog.none"], Localizer.For(new CultureInfo("de"))["dialog.none"]);

        [Fact]
        public void MissingKeyFallsBackToEnglishThenToTheKey()
        {
            var partial = new Localizer("xx", new Dictionary<string, string> { ["a"] = "A-xx" },
                new Dictionary<string, string> { ["a"] = "A-en", ["b"] = "B-en" });

            Assert.Equal("A-xx", partial["a"]);
            Assert.Equal("B-en", partial["b"]);
            Assert.Equal("c", partial["c"]);
        }
    }
}
