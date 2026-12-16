using System;
using System.Collections.Generic;
using System.Linq;

namespace Fromly.Core
{
    internal enum CandidateKind
    {
        Account,
        Shared,
        Manual,
    }

    /// <summary>One entry of the dialog's sender list.</summary>
    internal sealed class SenderCandidate
    {
        internal SenderCandidate(CandidateKind kind, string address, string displayName, bool resolved = true)
        {
            Kind = kind;
            Address = address ?? "";
            DisplayName = displayName ?? "";
            Resolved = resolved;
        }

        internal CandidateKind Kind { get; }

        /// <summary>SMTP address; for an unresolved shared mailbox the store's display name.</summary>
        internal string Address { get; }

        internal string DisplayName { get; }

        /// <summary>False when the shared mailbox's SMTP address could not be found (offline, cached).</summary>
        internal bool Resolved { get; }

        internal string Label =>
            string.IsNullOrWhiteSpace(DisplayName) || Core.Address.Same(DisplayName, Address)
                ? Address
                : $"{DisplayName} <{Address}>";

        /// <summary>
        /// Accounts first, then shared mailboxes, then manual entries; an address appears once,
        /// in the first group that has it.
        /// </summary>
        internal static List<SenderCandidate> Merge(IEnumerable<SenderCandidate> discovered, IEnumerable<string> manual)
        {
            var result = new List<SenderCandidate>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var all = discovered.Concat(manual.Select(m => new SenderCandidate(CandidateKind.Manual, m.Trim(), "")));
            foreach (var candidate in all.OrderBy(c => c.Kind))
            {
                if (string.IsNullOrWhiteSpace(candidate.Address) || !seen.Add(candidate.Address.Trim()))
                {
                    continue;
                }
                result.Add(candidate);
            }
            return result;
        }
    }
}
