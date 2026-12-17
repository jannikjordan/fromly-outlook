using Fromly.Core;
using Xunit;

namespace Fromly.Tests
{
    public class SenderPolicyTests
    {
        private const string Me = "me@example.com";
        private const string Shared = "team@example.com";

        private static ProfileSettings Settings(string sender = Shared, bool replies = false) =>
            new ProfileSettings { DefaultSender = sender, ApplyToRepliesAndForwards = replies };

        // A fresh new mail in the profile's default account: the case the add-in should change.
        private static ComposeState NewMail() => new ComposeState
        {
            IsMail = true,
            IsNew = true,
            CurrentAccount = Me,
            DefaultAccount = Me,
        };

        private static SenderDecision Decide(ComposeState item, ProfileSettings settings, params string[] accounts) =>
            SenderPolicy.Decide(item, settings, a => System.Array.Exists(accounts, x => Address.Same(x, a)));

        [Fact]
        public void SharedMailboxDefaultUsesOnBehalf() =>
            Assert.Equal(SenderDecision.UseOnBehalf, Decide(NewMail(), Settings(), Me));

        [Fact]
        public void AccountDefaultUsesAccount() =>
            Assert.Equal(SenderDecision.UseAccount, Decide(NewMail(), Settings("other@example.com"), Me, "other@example.com"));

        [Fact]
        public void EmptyCurrentAccountStillApplies()
        {
            var item = NewMail();
            item.CurrentAccount = "";
            Assert.Equal(SenderDecision.UseOnBehalf, Decide(item, Settings(), Me));
        }

        [Fact]
        public void NoSavedDefaultSkips() =>
            Assert.Equal(SenderDecision.Skip, Decide(NewMail(), Settings("")));

        [Fact]
        public void NonMailItemSkips()
        {
            var item = NewMail();
            item.IsMail = false;
            Assert.Equal(SenderDecision.Skip, Decide(item, Settings()));
        }

        [Fact]
        public void ReopenedDraftSkips()
        {
            var item = NewMail();
            item.IsNew = false;
            Assert.Equal(SenderDecision.Skip, Decide(item, Settings()));
        }

        [Fact]
        public void ReplyWithOptionOffSkips()
        {
            var item = NewMail();
            item.IsReplyOrForward = true;
            Assert.Equal(SenderDecision.Skip, Decide(item, Settings(replies: false)));
        }

        [Fact]
        public void ReplyWithOptionOnApplies()
        {
            var item = NewMail();
            item.IsReplyOrForward = true;
            Assert.Equal(SenderDecision.UseOnBehalf, Decide(item, Settings(replies: true)));
        }

        [Fact]
        public void NewMailIgnoresRepliesOption() =>
            Assert.Equal(SenderDecision.UseOnBehalf, Decide(NewMail(), Settings(replies: false)));

        [Fact]
        public void AlreadySentOnBehalfSkips()
        {
            var item = NewMail();
            item.SentOnBehalfOf = "someone@example.com";
            Assert.Equal(SenderDecision.Skip, Decide(item, Settings()));
        }

        [Fact]
        public void CurrentAccountNotDefaultSkips()
        {
            var item = NewMail();
            item.CurrentAccount = "second@example.com";
            Assert.Equal(SenderDecision.Skip, Decide(item, Settings()));
        }

        [Fact]
        public void DefaultAlreadyCurrentSkips() =>
            Assert.Equal(SenderDecision.Skip, Decide(NewMail(), Settings("ME@example.com"), Me));

        [Fact]
        public void DefaultEqualsDefaultAccountWhenNoCurrentSkips()
        {
            var item = NewMail();
            item.CurrentAccount = "";
            Assert.Equal(SenderDecision.Skip, Decide(item, Settings(Me), Me));
        }

        [Fact]
        public void EveryDecisionNamesItsRule()
        {
            var draft = NewMail();
            draft.IsNew = false;
            var reply = NewMail();
            reply.IsReplyOrForward = true;

            SenderPolicy.Decide(draft, Settings(), _ => false, out var draftReason);
            SenderPolicy.Decide(reply, Settings(), _ => false, out var replyReason);
            SenderPolicy.Decide(NewMail(), Settings(), _ => false, out var applyReason);

            Assert.Equal("not a new item", draftReason);
            Assert.Equal("reply or forward, option off", replyReason);
            Assert.Equal("default sender is not an account", applyReason);
        }

        [Fact]
        public void TransportIsTheOnlyExchangeAccount() =>
            Assert.Equal(Me, SenderPolicy.TransportAccount(new[] { Me }, "team@other.org", ""));

        [Fact]
        public void TransportIsTheAccountOnTheMailboxDomain() =>
            Assert.Equal("me@fabrikam.com",
                SenderPolicy.TransportAccount(new[] { Me, "me@fabrikam.com" }, "team@FABRIKAM.com", Me));

        [Fact]
        public void TransportFallsBackToTheCurrentAccount() =>
            Assert.Equal("me@fabrikam.com",
                SenderPolicy.TransportAccount(new[] { Me, "me@fabrikam.com" }, "team@other.org", "me@fabrikam.com"));

        [Fact]
        public void TransportIsUnclearWithoutAMatch() =>
            Assert.Null(SenderPolicy.TransportAccount(new[] { Me, "me@fabrikam.com" }, "team@other.org", ""));

        [Fact]
        public void TransportIsUnclearWithTwoAccountsOnTheDomain() =>
            Assert.Null(SenderPolicy.TransportAccount(new[] { Me, "other@example.com" }, Shared, ""));
    
    [Fact]
    public void PipelineTestMustFail() => Assert.Fail("deliberate failure: auto-merge must not merge this PR");
}
}
