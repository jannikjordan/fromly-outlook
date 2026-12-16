using System;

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
        internal static SenderDecision Decide(ComposeState item, ProfileSettings settings, Func<string, bool> isAccount)
        {
            if (!settings.HasDefault || !item.IsMail || !item.IsNew)
            {
                return SenderDecision.Skip;
            }
            if (item.IsReplyOrForward && !settings.ApplyToRepliesAndForwards)
            {
                return SenderDecision.Skip;
            }
            // Someone (the user, Outlook or this add-in) already chose a sender: keep it.
            if (!string.IsNullOrWhiteSpace(item.SentOnBehalfOf))
            {
                return SenderDecision.Skip;
            }
            if (!string.IsNullOrWhiteSpace(item.CurrentAccount) && !Address.Same(item.CurrentAccount, item.DefaultAccount))
            {
                return SenderDecision.Skip;
            }
            if (Address.Same(settings.DefaultSender, item.CurrentAccount) ||
                (string.IsNullOrWhiteSpace(item.CurrentAccount) && Address.Same(settings.DefaultSender, item.DefaultAccount)))
            {
                return SenderDecision.Skip;
            }
            return isAccount(settings.DefaultSender) ? SenderDecision.UseAccount : SenderDecision.UseOnBehalf;
        }
    }

    internal static class Address
    {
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
            var at = v.IndexOf('@');
            return at > 0 && at == v.LastIndexOf('@') && at < v.Length - 1 &&
                   v.IndexOf('.', at) > at + 1 && !v.EndsWith(".", StringComparison.Ordinal) &&
                   v.IndexOfAny(new[] { ' ', '\t', ',', ';', '<', '>' }) < 0;
        }
    }
}
