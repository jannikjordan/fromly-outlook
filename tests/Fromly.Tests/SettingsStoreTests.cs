using System;
using System.IO;
using Fromly.Core;
using Xunit;

namespace Fromly.Tests
{
    public sealed class SettingsStoreTests : IDisposable
    {
        private readonly string _dir = Path.Combine(Path.GetTempPath(), "fromly-tests-" + Guid.NewGuid().ToString("N"));
        private readonly string _oldLog = Log.FilePath;

        public SettingsStoreTests()
        {
            // A broken settings file is logged; keep that out of the real user log.
            Log.FilePath = Path.Combine(_dir, "addin.log");
        }

        public void Dispose()
        {
            Log.FilePath = _oldLog;
            if (Directory.Exists(_dir))
            {
                Directory.Delete(_dir, true);
            }
        }

        private SettingsStore Store() => new SettingsStore(Path.Combine(_dir, "sub", "settings.json"));

        [Fact]
        public void RoundTripKeepsAllFields()
        {
            Store().Save("Work", new ProfileSettings
            {
                DefaultSender = "team@x.com",
                ApplyToRepliesAndForwards = true,
                ManualAddresses = { "a@x.com", "b@x.com" },
            });

            var loaded = Store().Load("Work");

            Assert.Equal("team@x.com", loaded.DefaultSender);
            Assert.True(loaded.ApplyToRepliesAndForwards);
            Assert.Equal(new[] { "a@x.com", "b@x.com" }, loaded.ManualAddresses);
        }

        [Fact]
        public void SavingTwiceOverwrites()
        {
            Store().Save("Work", new ProfileSettings { DefaultSender = "one@x.com" });
            Store().Save("Work", new ProfileSettings { DefaultSender = "two@x.com" });

            Assert.Equal("two@x.com", Store().Load("Work").DefaultSender);
        }

        [Fact]
        public void MissingFileYieldsDefaults()
        {
            var loaded = Store().Load("Work");

            Assert.False(loaded.HasDefault);
            Assert.False(loaded.ApplyToRepliesAndForwards);
            Assert.Empty(loaded.ManualAddresses);
        }

        [Theory]
        [InlineData("not json at all")]
        [InlineData("{\"profiles\": [1, 2")]
        [InlineData("")]
        public void BrokenFileYieldsDefaults(string content)
        {
            var path = Path.Combine(_dir, "settings.json");
            Directory.CreateDirectory(_dir);
            File.WriteAllText(path, content);

            var loaded = new SettingsStore(path).Load("Work");

            Assert.False(loaded.HasDefault);
        }

        [Fact]
        public void SaveReplacesABrokenFile()
        {
            var path = Path.Combine(_dir, "settings.json");
            Directory.CreateDirectory(_dir);
            File.WriteAllText(path, "garbage");
            var store = new SettingsStore(path);

            store.Save("Work", new ProfileSettings { DefaultSender = "team@x.com" });

            Assert.Equal("team@x.com", store.Load("Work").DefaultSender);
        }

        [Fact]
        public void ProfilesStaySeparate()
        {
            Store().Save("Work", new ProfileSettings { DefaultSender = "work@x.com" });
            Store().Save("Home", new ProfileSettings { DefaultSender = "home@x.com", ApplyToRepliesAndForwards = true });

            var work = Store().Load("Work");
            var home = Store().Load("Home");

            Assert.Equal("work@x.com", work.DefaultSender);
            Assert.False(work.ApplyToRepliesAndForwards);
            Assert.Equal("home@x.com", home.DefaultSender);
            Assert.False(Store().Load("Other").HasDefault);
        }

        [Fact]
        public void ProfileNamesIgnoreCase()
        {
            Store().Save("Work", new ProfileSettings { DefaultSender = "work@x.com" });

            Assert.Equal("work@x.com", Store().Load("WORK").DefaultSender);
        }

        [Fact]
        public void NullFieldsInFileBecomeEmpty()
        {
            var path = Path.Combine(_dir, "settings.json");
            Directory.CreateDirectory(_dir);
            File.WriteAllText(path, "{\"profiles\":{\"Work\":{\"defaultSender\":null,\"manualAddresses\":null}}}");

            var loaded = new SettingsStore(path).Load("Work");

            Assert.Equal("", loaded.DefaultSender);
            Assert.Empty(loaded.ManualAddresses);
        }

        [Fact]
        public void NullProfileAndBadEntriesAreDropped()
        {
            var path = Path.Combine(_dir, "settings.json");
            Directory.CreateDirectory(_dir);
            File.WriteAllText(path, "{\"profiles\":{\"Home\":null,\"Work\":{\"defaultSender\":\" team@x.com \",\"manualAddresses\":[null,\"not an address\",\"a@x.com\",\"A@x.com\"]}}}");

            var store = new SettingsStore(path);
            var work = store.Load("Work");

            Assert.Equal("team@x.com", work.DefaultSender);
            Assert.Equal(new[] { "a@x.com" }, work.ManualAddresses);
            Assert.False(store.Load("Home").HasDefault);
        }

        [Fact]
        public void OversizedFileYieldsDefaults()
        {
            var path = Path.Combine(_dir, "settings.json");
            Directory.CreateDirectory(_dir);
            File.WriteAllText(path, "{\"profiles\":{\"Work\":{\"defaultSender\":\"team@x.com\"}}}" + new string(' ', 1024 * 1024));

            Assert.False(new SettingsStore(path).Load("Work").HasDefault);
        }

        [Fact]
        public void SignaturesRoundTrip()
        {
            var settings = new ProfileSettings { SwitchSignaturesOnFromChange = false };
            settings.Signatures["team@x.com"] = new SignatureChoice { NewMail = "Team", Reply = Signature.NoneValue };
            Store().Save("Work", settings);

            var loaded = Store().Load("Work");

            Assert.False(loaded.SwitchSignaturesOnFromChange);
            Assert.Equal("Team", loaded.Signatures["TEAM@x.com"].NewMail);
            Assert.Equal(Signature.NoneValue, loaded.Signatures["team@x.com"].Reply);
        }

        [Fact]
        public void SwitchingSignaturesIsOnInOlderFiles()
        {
            var path = Path.Combine(_dir, "settings.json");
            Directory.CreateDirectory(_dir);
            File.WriteAllText(path, "{\"profiles\":{\"Work\":{\"defaultSender\":\"a@x.com\"}}}");

            var loaded = new SettingsStore(path).Load("Work");

            Assert.True(loaded.SwitchSignaturesOnFromChange);
            Assert.Empty(loaded.Signatures);
        }

        [Fact]
        public void UnsafeSignatureEntriesAreDropped()
        {
            var path = Path.Combine(_dir, "settings.json");
            Directory.CreateDirectory(_dir);
            File.WriteAllText(path, "{\"profiles\":{\"Work\":{\"signatures\":{" +
                "\"not an address\":{\"newMail\":\"Team\"}," +
                "\"a@x.com\":{\"newMail\":\"..\\\\..\\\\evil\",\"reply\":\"CON\"}," +
                "\"b@x.com\":{\"newMail\":\"Team\",\"reply\":\"C:\\\\x\"}," +
                "\"c@x.com\":null}}}}");

            var loaded = new SettingsStore(path).Load("Work");

            Assert.Single(loaded.Signatures);
            Assert.Equal("Team", loaded.Signatures["b@x.com"].NewMail);
            Assert.Null(loaded.Signatures["b@x.com"].Reply);
        }

        [Fact]
        public void CloneIsDeep()
        {
            var settings = new ProfileSettings { DefaultSender = "a@x.com", ManualAddresses = { "m@x.com" } };
            settings.Signatures["a@x.com"] = new SignatureChoice { NewMail = "One" };

            var copy = settings.Clone();
            copy.Signatures["a@x.com"].NewMail = "Two";
            copy.ManualAddresses.Add("n@x.com");
            copy.SwitchSignaturesOnFromChange = false;

            Assert.Equal("One", settings.Signatures["a@x.com"].NewMail);
            Assert.Single(settings.ManualAddresses);
            Assert.True(settings.SwitchSignaturesOnFromChange);
        }
    }
}
