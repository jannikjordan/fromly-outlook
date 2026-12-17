using System;
using System.Collections.Generic;
using System.Linq;

namespace Fromly.Core
{
    /// <summary>What the add-in knows about a compose item when it opens.</summary>
    internal sealed class ComposeState
    {
        /// <summary>A mail item (not a meeting item or response).</summary>
        public bool IsMail { get; set; }

        /// <summary>Not sent and never saved (a reopened draft has an EntryID).</summary>
        public bool IsNew { get; set; }

        public bool IsReplyOrForward { get; set; }

        /// <summary>SMTP address of SendUsingAccount; empty when Outlook has not set one.</summary>
        public string CurrentAccount { get; set; } = "";

        /// <summary>SentOnBehalfOfName; empty unless someone already picked another sender.</summary>
        public string SentOnBehalfOf { get; set; } = "";

        /// <summary>SMTP address of the profile's default account.</summary>
        public string DefaultAccount { get; set; } = "";
    }

    internal enum SenderDecision
    {
        Skip,
        UseAccount,
        UseOnBehalf,
    }

    /// <summary>Decides whether and how to change From; no Outlook calls, so it is unit tested.</summary>
    internal static class SenderPolicy
    {
        internal static SenderDecision Decide(ComposeState item, ProfileSettings settings, Func<string, bool> isAccount) =>
            Decide(item, settings, isAccount, out _);

        /// <summary>Same decision, plus the rule that made it, for the log.</summary>
        internal static SenderDecision Decide(ComposeState item, ProfileSettings settings, Func<string, bool> isAccount, out string reason)
        {
            if (!settings.HasDefault)
            {
                return Skip("no default sender", out reason);
            }
            if (!item.IsMail)
            {
                return Skip("not a mail item", out reason);
            }
            if (!item.IsNew)
            {
                return Skip("not a new item", out reason);
            }
            if (item.IsReplyOrForward && !settings.ApplyToRepliesAndForwards)
            {
                return Skip("reply or forward, option off", out reason);
            }
            // Someone (the user, Outlook or this add-in) already chose a sender: keep it.
            if (!string.IsNullOrWhiteSpace(item.SentOnBehalfOf))
            {
                return Skip("SentOnBehalfOfName already set", out reason);
            }
            if (!string.IsNullOrWhiteSpace(item.CurrentAccount) && !Address.Same(item.CurrentAccount, item.DefaultAccount))
            {
                return Skip("another account already selected", out reason);
            }
            if (Address.Same(settings.DefaultSender, item.CurrentAccount) ||
                (string.IsNullOrWhiteSpace(item.CurrentAccount) && Address.Same(settings.DefaultSender, item.DefaultAccount)))
            {
                return Skip("default sender already selected", out reason);
            }
            if (isAccount(settings.DefaultSender))
            {
                reason = "default sender is an account";
                return SenderDecision.UseAccount;
            }
            reason = "default sender is not an account";
            return SenderDecision.UseOnBehalf;
        }

        /// <summary>
        /// The Exchange account to send a shared mailbox's mail through, or null when that is not
        /// clear. With one Exchange account it is that one. With several, it is the only one on the
        /// mailbox's domain, else the item's current account if it is one of them: guessing could
        /// send through another organization.
        /// </summary>
        internal static string TransportAccount(IReadOnlyList<string> exchangeAccounts, string sender, string currentAccount)
        {
            if (exchangeAccounts.Count == 1)
            {
                return exchangeAccounts[0];
            }
            var domain = Address.Domain(sender);
            var sameDomain = exchangeAccounts
                .Where(a => domain.Length > 0 && string.Equals(Address.Domain(a), domain, StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (sameDomain.Count == 1)
            {
                return sameDomain[0];
            }
            return exchangeAccounts.FirstOrDefault(a => Address.Same(a, currentAccount));
        }

        private static SenderDecision Skip(string why, out string reason)
        {
            reason = why;
            return SenderDecision.Skip;
        }
    }

    internal static class Address
    {
        /// <summary>Longest address the settings accept (RFC 3696 erratum: 254, rounded up).</summary>
        internal const int MaxLength = 320;

        /// <summary>The part after the @, or "" when there is none.</summary>
        internal static string Domain(string value)
        {
            var at = (value ?? "").LastIndexOf('@');
            return at < 0 ? "" : value.Substring(at + 1).Trim();
        }

        internal static bool Same(string a, string b) =>
            !string.IsNullOrWhiteSpace(a) && !string.IsNullOrWhiteSpace(b) &&
            string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase);

        /// <summary>Loose check: one @, something on both sides, a dot in the domain, no spaces.</summary>
        internal static bool IsValid(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return false;
            }
            var v = value.Trim();
            if (v.Length > MaxLength)
            {
                return false;
            }
            var at = v.IndexOf('@');
            return at > 0 && at == v.LastIndexOf('@') && at < v.Length - 1 &&
                   v.IndexOf('.', at) > at + 1 && !v.EndsWith(".", StringComparison.Ordinal) &&
                   v.IndexOfAny(new[] { ' ', '\t', ',', ';', '<', '>' }) < 0;
        }
    }
}
