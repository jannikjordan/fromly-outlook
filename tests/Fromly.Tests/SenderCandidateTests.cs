using System.Linq;
using Fromly.Core;
using Xunit;

namespace Fromly.Tests
{
    public class SenderCandidateTests
    {
        private static SenderCandidate Make(CandidateKind kind, string address) =>
            new SenderCandidate(kind, address, "");

        [Fact]
        public void OrdersAccountsThenSharedThenManual()
        {
            var discovered = new[]
            {
                Make(CandidateKind.Shared, "shared@x.com"),
                Make(CandidateKind.Account, "acc@x.com"),
            };

            var result = SenderCandidate.Merge(discovered, new[] { "manual@x.com" });

            Assert.Equal(new[] { "acc@x.com", "shared@x.com", "manual@x.com" }, result.Select(c => c.Address));
            Assert.Equal(new[] { CandidateKind.Account, CandidateKind.Shared, CandidateKind.Manual }, result.Select(c => c.Kind));
        }

        [Fact]
        public void KeepsDiscoveryOrderWithinAGroup()
        {
            var discovered = new[] { Make(CandidateKind.Account, "b@x.com"), Make(CandidateKind.Account, "a@x.com") };

            var result = SenderCandidate.Merge(discovered, new string[0]);

            Assert.Equal(new[] { "b@x.com", "a@x.com" }, result.Select(c => c.Address));
        }

        [Fact]
        public void ManualEntryDuplicatingAnAccountIsDropped()
        {
            var result = SenderCandidate.Merge(new[] { Make(CandidateKind.Account, "acc@x.com") }, new[] { " ACC@x.com " });

            var only = Assert.Single(result);
            Assert.Equal(CandidateKind.Account, only.Kind);
        }

        [Fact]
        public void SharedDuplicateOfAnAccountKeepsTheAccount()
        {
            var discovered = new[] { Make(CandidateKind.Shared, "same@x.com"), Make(CandidateKind.Account, "same@x.com") };

            var only = Assert.Single(SenderCandidate.Merge(discovered, new string[0]));

            Assert.Equal(CandidateKind.Account, only.Kind);
        }

        [Fact]
        public void BlankAddressesAreDropped()
        {
            var result = SenderCandidate.Merge(new[] { Make(CandidateKind.Shared, "  ") }, new[] { "", "  " });

            Assert.Empty(result);
        }

        [Fact]
        public void LabelShowsNameAndAddressOnlyWhenTheyDiffer()
        {
            Assert.Equal("Team <team@x.com>", new SenderCandidate(CandidateKind.Shared, "team@x.com", "Team").Label);
            Assert.Equal("team@x.com", new SenderCandidate(CandidateKind.Shared, "team@x.com", "TEAM@x.com").Label);
            Assert.Equal("team@x.com", new SenderCandidate(CandidateKind.Shared, "team@x.com", "").Label);
        }
    }
}
