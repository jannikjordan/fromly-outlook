using System;
using System.Collections.Generic;
using System.Linq;
using Fromly.Core;
using Ol = Microsoft.Office.Interop.Outlook;

namespace Fromly.Outlook
{
    /// <summary>Reads accounts and shared mailboxes of the current profile and applies a sender to an item.</summary>
    internal sealed class OutlookProfile
    {
        // PR_MAILBOX_OWNER_ENTRYID: entry ID of the mailbox owner of an Exchange store.
        private const string MailboxOwnerEntryId = "http://schemas.microsoft.com/mapi/proptag/0x661B0102";

        private readonly Ol.Application _app;

        internal OutlookProfile(Ol.Application app)
        {
            _app = app;
        }

        internal string ProfileName => _app.Session.CurrentProfileName ?? "";

        internal IEnumerable<Ol.Account> Accounts() => _app.Session.Accounts.Cast<Ol.Account>();

        internal Ol.Account FindAccount(string smtp) =>
            Accounts().FirstOrDefault(a => Address.Same(a.SmtpAddress, smtp));

        /// <summary>The account whose delivery store is the profile's default store.</summary>
        internal Ol.Account DefaultAccount()
        {
            var defaultStoreId = _app.Session.DefaultStore?.StoreID;
            var accounts = Accounts().ToList();
            return accounts.FirstOrDefault(a => SafeStoreId(a) == defaultStoreId) ?? accounts.FirstOrDefault();
        }

        /// <summary>Accounts plus automapped and added Exchange mailboxes. Runs when the dialog opens, never at startup.</summary>
        internal List<SenderCandidate> Discover()
        {
            var result = new List<SenderCandidate>();
            var deliveryStores = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var account in Accounts())
            {
                result.Add(new SenderCandidate(CandidateKind.Account, account.SmtpAddress, account.DisplayName));
                var id = SafeStoreId(account);
                if (id != null)
                {
                    deliveryStores.Add(id);
                }
            }

            // By index, not foreach: a data file that is missing or damaged throws when it is
            // reached, and inside foreach that would end the loop and hide every later store.
            var stores = _app.Session.Stores;
            var count = stores.Count;
            for (var i = 1; i <= count; i++)
            {
                try
                {
                    var store = stores[i];
                    var type = store.ExchangeStoreType;
                    if (type != Ol.OlExchangeStoreType.olExchangeMailbox &&
                        type != Ol.OlExchangeStoreType.olAdditionalExchangeMailbox)
                    {
                        continue;
                    }
                    if (deliveryStores.Contains(store.StoreID))
                    {
                        continue;
                    }
                    var smtp = OwnerSmtp(store);
                    result.Add(smtp != null
                        ? new SenderCandidate(CandidateKind.Shared, smtp, store.DisplayName)
                        : new SenderCandidate(CandidateKind.Shared, store.DisplayName, store.DisplayName, resolved: false));
                }
                catch (Exception ex)
                {
                    Log.Error($"Skipping store {i} of {count} during discovery", ex);
                }
            }
            return result;
        }

        /// <summary>Snapshot of a compose item for <see cref="SenderPolicy"/>.</summary>
        internal ComposeState Describe(Ol.MailItem mail, Ol.Account defaultAccount, bool? isReplyOrForward = null)
        {
            return new ComposeState
            {
                IsMail = mail.Class == Ol.OlObjectClass.olMail,
                IsNew = !mail.Sent && string.IsNullOrEmpty(mail.EntryID),
                IsReplyOrForward = isReplyOrForward ?? IsReplyOrForward(mail),
                CurrentAccount = SafeSmtp(mail.SendUsingAccount),
                SentOnBehalfOf = mail.SentOnBehalfOfName ?? "",
                DefaultAccount = SafeSmtp(defaultAccount),
            };
        }

        /// <summary>Sets the sender; returns false with a reason when it leaves the item alone.</summary>
        internal bool Apply(Ol.MailItem mail, SenderDecision decision, string sender, out string reason)
        {
            reason = "";
            switch (decision)
            {
                case SenderDecision.UseAccount:
                    mail.SendUsingAccount = FindAccount(sender);
                    return true;
                case SenderDecision.UseOnBehalf:
                    var account = TransportFor(mail, sender);
                    if (account == null)
                    {
                        reason = "no clear Exchange account for this mailbox";
                        return false;
                    }
                    mail.SentOnBehalfOfName = sender;
                    mail.SendUsingAccount = account;
                    return true;
                default:
                    reason = "nothing to apply";
                    return false;
            }
        }

        // A shared mailbox is sent through an Exchange account of its organization. A profile
        // without Exchange keeps the item's account (on behalf then depends on that server).
        private Ol.Account TransportFor(Ol.MailItem mail, string sender)
        {
            var exchange = Accounts().Where(a => a.AccountType == Ol.OlAccountType.olExchange).ToList();
            if (exchange.Count == 0)
            {
                return mail.SendUsingAccount ?? DefaultAccount();
            }
            var smtp = SenderPolicy.TransportAccount(exchange.Select(SafeSmtp).ToList(), sender, SafeSmtp(mail.SendUsingAccount));
            return smtp == null ? null : exchange.First(a => Address.Same(SafeSmtp(a), smtp));
        }

        /// <summary>
        /// Assigns the item's account again. Outlook redraws the From field on that, also when
        /// the account is unchanged; a value set before the window draws is not always shown.
        /// </summary>
        internal static void RedrawFrom(Ol.MailItem mail)
        {
            var account = mail.SendUsingAccount;
            if (account != null)
            {
                mail.SendUsingAccount = account;
            }
        }

        /// <summary>The item's sender fields as text, for the log.</summary>
        internal static string SenderFields(Ol.MailItem mail)
        {
            try
            {
                return $"SendUsingAccount '{SafeSmtp(mail.SendUsingAccount)}', SentOnBehalfOfName '{mail.SentOnBehalfOfName}'";
            }
            catch (Exception ex)
            {
                return "sender fields unreadable: " + ex.Message;
            }
        }

        // A reply or forward carries the conversation index of its parent plus at least one
        // 5-byte child block, so it is longer than the 22-byte header of a new conversation.
        internal static bool IsReplyOrForward(Ol.MailItem mail)
        {
            var index = mail.ConversationIndex ?? "";
            return index.Length > 44;
        }

        private string OwnerSmtp(Ol.Store store)
        {
            try
            {
                var accessor = store.PropertyAccessor;
                var raw = accessor.GetProperty(MailboxOwnerEntryId);
                var entryId = accessor.BinaryToString(raw) as string;
                if (string.IsNullOrEmpty(entryId))
                {
                    return null;
                }
                var entry = _app.Session.GetAddressEntryFromID(entryId);
                var smtp = entry?.GetExchangeUser()?.PrimarySmtpAddress;
                return Address.IsValid(smtp) ? smtp : null;
            }
            catch (Exception ex)
            {
                Log.Info($"No owner address for store '{store.DisplayName}': {ex.Message}");
                return null;
            }
        }

        private static string SafeStoreId(Ol.Account account)
        {
            try
            {
                return account.DeliveryStore?.StoreID;
            }
            catch
            {
                return null;
            }
        }

        private static string SafeSmtp(Ol.Account account)
        {
            try
            {
                return account?.SmtpAddress ?? "";
            }
            catch
            {
                return "";
            }
        }
    }
}
