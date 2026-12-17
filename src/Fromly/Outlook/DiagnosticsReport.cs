using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Fromly.Core;
using Microsoft.Win32;
using Ol = Microsoft.Office.Interop.Outlook;

namespace Fromly.Outlook
{
    /// <summary>
    /// Writes a text report of the profile's accounts and stores, so problems with Exchange
    /// setups can be analyzed without a debugger. Each line is written to disk as soon as it is
    /// known: if Outlook shows a dialog or hangs, the file ends at the call that caused it.
    /// Stores that are not Exchange mailboxes are never opened (no PropertyAccessor on them).
    /// </summary>
    internal sealed class DiagnosticsReport
    {
        private const string PropTag = "http://schemas.microsoft.com/mapi/proptag/";
        private const string MailboxOwnerEntryId = PropTag + "0x661B0102";
        private const string MailboxOwnerName = PropTag + "0x661C001F";

        private readonly Ol.Application _app;
        private readonly OutlookProfile _profile;
        private readonly ProfileSettings _settings;
        private readonly Anonymizer _mask;
        private readonly string _path;

        // Delivery store IDs of Exchange accounts, to show which stores discovery treats as accounts.
        private readonly Dictionary<string, string> _deliveryStores = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        private DiagnosticsReport(Ol.Application app, OutlookProfile profile, ProfileSettings settings, bool anonymize, string path)
        {
            _app = app;
            _profile = profile;
            _settings = settings;
            _mask = new Anonymizer(anonymize);
            _path = path;
        }

        /// <summary>
        /// Writes the report next to the log file and returns its path. Anonymized, every name,
        /// address, host and path is replaced by a placeholder, so the report can be shared.
        /// </summary>
        internal static string Run(Ol.Application app, OutlookProfile profile, ProfileSettings settings, bool anonymize)
        {
            var kind = anonymize ? "-anonymized" : "";
            var path = Path.Combine(Path.GetDirectoryName(Log.FilePath), $"diagnostics-{DateTime.Now:yyyyMMdd-HHmmss}{kind}.txt");
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            Log.Info("Diagnostics started: " + path);
            new DiagnosticsReport(app, profile, settings, anonymize, path).Write();
            Log.Info("Diagnostics finished");
            return path;
        }

        private void Write()
        {
            Section("Fromly diagnostics", () =>
            {
                Line(_mask.Enabled
                    ? "Anonymized: names, addresses, hosts and paths are placeholders; the same value always gets the same placeholder."
                    : "Contains account names, mailbox names and addresses. Review it before you share it.");
                Line("Written: " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                Line("Add-in: " + Assembly.GetExecutingAssembly().GetName().Version);
                Field("Outlook", () => _app.Version);
                Field("Profile", () => _mask.Name(_profile.ProfileName));
                Field("Session.ExchangeConnectionMode", () => _app.Session.ExchangeConnectionMode);
                Field("Session.DefaultStore", () => _mask.Name(_app.Session.DefaultStore?.DisplayName));
                Field("Session.CurrentUser", () => _mask.Name(_app.Session.CurrentUser?.Name));
                Field("CurrentUser SMTP", () => _app.Session.CurrentUser?.AddressEntry?.GetExchangeUser()?.PrimarySmtpAddress);
            });
            Section("Settings", () =>
            {
                Line("Default sender: " + _mask.Text(_settings.DefaultSender));
                Line("Apply to replies and forwards: " + _settings.ApplyToRepliesAndForwards);
                Line("Added addresses: " + _mask.Text(string.Join(", ", _settings.ManualAddresses)));
            });
            Section("Accounts", WriteAccounts);
            Section("Stores", WriteStores);
            Section("Addresses in the profile registry", WriteProfileRegistry);
            Section("Discovery result", () =>
            {
                Line("The dialog's own discovery; it reads DeliveryStore of every account and ExchangeStoreType of every store.");
                foreach (var c in _profile.Discover())
                {
                    var address = c.Resolved ? _mask.Text(c.Address) : _mask.Name(c.Address) + " (address not found)";
                    Line($"{c.Kind}: {address}; name {_mask.Name(c.DisplayName)}");
                }
            });
            Line("");
            Line("End of report.");
        }

        private void WriteAccounts()
        {
            var accounts = _app.Session.Accounts;
            var count = accounts.Count;
            Line("Count: " + count);
            for (var i = 1; i <= count; i++)
            {
                Line("");
                Line($"Account {i}");
                var account = (Ol.Account)Field("  Object", () => accounts[i], show: false);
                if (account == null)
                {
                    continue;
                }
                Field("  DisplayName", () => _mask.Name(account.DisplayName));
                Field("  SmtpAddress", () => account.SmtpAddress);
                var type = Field("  AccountType", () => account.AccountType);
                if (!(type is Ol.OlAccountType accountType) || accountType != Ol.OlAccountType.olExchange)
                {
                    // DeliveryStore of a POP or IMAP account opens its data file.
                    Line("  DeliveryStore: not read (not an Exchange account)");
                    continue;
                }
                Field("  ExchangeConnectionMode", () => account.ExchangeConnectionMode);
                Field("  ExchangeMailboxServerVersion", () => account.ExchangeMailboxServerVersion);
                var store = (Ol.Store)Field("  DeliveryStore", () => account.DeliveryStore, show: false);
                if (store != null)
                {
                    Field("  DeliveryStore.DisplayName", () => _mask.Name(store.DisplayName));
                    var id = Field("  DeliveryStore.StoreID", () => store.StoreID, show: false) as string;
                    if (id != null)
                    {
                        _deliveryStores[id] = Safe(() => account.SmtpAddress);
                    }
                }
                WriteAlternateMailboxes(account);
            }
        }

        // The autodiscover response lists the mailboxes Exchange automaps for the user.
        private void WriteAlternateMailboxes(Ol.Account account)
        {
            var xml = Field("  AutoDiscoverXml", () => account.AutoDiscoverXml, show: false) as string;
            if (xml == null)
            {
                return;
            }
            Line($"  AutoDiscoverXml: {xml.Length} characters");
            try
            {
                var mailboxes = MailboxHints.AlternateMailboxes(xml);
                Line("  AlternateMailboxes: " + mailboxes.Count);
                foreach (var m in mailboxes)
                {
                    Line($"    Type={m.Type}; DisplayName={_mask.Name(m.DisplayName)}; SmtpAddress={_mask.Text(m.SmtpAddress)}; " +
                         $"OwnerSmtpAddress={_mask.Text(m.OwnerSmtpAddress)}; LegacyDN={_mask.Name(m.LegacyDn)}");
                }
            }
            catch (Exception ex)
            {
                Line("  AlternateMailboxes: " + Describe(ex));
            }
        }

        private void WriteStores()
        {
            var stores = _app.Session.Stores;
            var count = stores.Count;
            Line("Count: " + count);
            for (var i = 1; i <= count; i++)
            {
                Line("");
                Line($"Store {i}");
                var store = (Ol.Store)Field("  Object", () => stores[i], show: false);
                if (store == null)
                {
                    continue;
                }
                // Profile values first: they do not need the store to be open.
                Field("  DisplayName", () => _mask.Name(store.DisplayName));
                Field("  FilePath", () => _mask.Path(store.FilePath));
                Field("  IsDataFileStore", () => store.IsDataFileStore);
                var id = Field("  StoreID", () => store.StoreID, show: false) as string;
                if (id != null)
                {
                    Line($"  StoreID: {id.Length / 2} bytes; strings: {BinaryStrings(id)}");
                    if (_deliveryStores.TryGetValue(id, out var owner))
                    {
                        Line("  Delivery store of account: " + _mask.Text(owner));
                    }
                }
                var type = Field("  ExchangeStoreType", () => store.ExchangeStoreType);
                if (!(type is Ol.OlExchangeStoreType storeType) || !IsMailbox(storeType))
                {
                    Line("  Owner: not read (not an Exchange mailbox)");
                    continue;
                }
                Field("  IsCachedExchange", () => store.IsCachedExchange);
                WriteOwner(store);
            }
        }

        private void WriteOwner(Ol.Store store)
        {
            var accessor = (Ol.PropertyAccessor)Field("  PropertyAccessor", () => store.PropertyAccessor, show: false);
            if (accessor == null)
            {
                return;
            }
            Field("  PR_MAILBOX_OWNER_NAME", () => _mask.Name(accessor.GetProperty(MailboxOwnerName) as string));
            var entryId = Field("  PR_MAILBOX_OWNER_ENTRYID", () => accessor.BinaryToString(accessor.GetProperty(MailboxOwnerEntryId)), show: false) as string;
            if (string.IsNullOrEmpty(entryId))
            {
                return;
            }
            Line($"  PR_MAILBOX_OWNER_ENTRYID: {entryId.Length / 2} bytes; strings: {BinaryStrings(entryId)}");
            var entry = (Ol.AddressEntry)Field("  Owner entry", () => _app.Session.GetAddressEntryFromID(entryId), show: false);
            if (entry == null)
            {
                return;
            }
            Field("  Owner.Name", () => _mask.Name(entry.Name));
            Field("  Owner.AddressEntryUserType", () => entry.AddressEntryUserType);
            Field("  Owner.PrimarySmtpAddress", () => entry.GetExchangeUser()?.PrimarySmtpAddress);
        }

        // Outlook does not document where it keeps the From list ("Other email address"), so list
        // every profile value that contains an address. Read only; nothing is opened or written.
        private void WriteProfileRegistry()
        {
            var major = (_app.Version ?? "16").Split('.')[0];
            var path = $@"Software\Microsoft\Office\{major}.0\Outlook\Profiles\{_profile.ProfileName}";
            Line(@"Key: HKCU\" + _mask.Text(path));
            using (var root = Registry.CurrentUser.OpenSubKey(path))
            {
                if (root == null)
                {
                    Line("Not found.");
                    return;
                }
                var found = 0;
                ScanKey(root, "", ref found);
                Line("Values with addresses: " + found);
            }
        }

        private void ScanKey(RegistryKey key, string relative, ref int found)
        {
            foreach (var name in key.GetValueNames())
            {
                var addresses = MailboxHints.Addresses(ValueStrings(key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames)));
                if (addresses.Count == 0)
                {
                    continue;
                }
                found++;
                Line($"  {_mask.Text(relative)}\\{_mask.Text(name)} ({key.GetValueKind(name)}): {_mask.Text(string.Join(", ", addresses))}");
            }
            foreach (var child in key.GetSubKeyNames())
            {
                try
                {
                    using (var sub = key.OpenSubKey(child))
                    {
                        if (sub != null)
                        {
                            ScanKey(sub, relative + "\\" + child, ref found);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Line($"  {_mask.Text(relative)}\\{_mask.Text(child)}: {Describe(ex)}");
                }
            }
        }

        private static IEnumerable<string> ValueStrings(object value)
        {
            switch (value)
            {
                case string text:
                    return new[] { text };
                case string[] lines:
                    return lines;
                case byte[] bytes:
                    return MailboxHints.Strings(bytes);
                default:
                    return Enumerable.Empty<string>();
            }
        }

        // Text runs in an entry ID; they carry server names, mailbox DNs and addresses.
        private string BinaryStrings(string hex) =>
            _mask.Text(string.Join(" | ", MailboxHints.Strings(MailboxHints.FromHex(hex))));

        private static bool IsMailbox(Ol.OlExchangeStoreType type) =>
            type == Ol.OlExchangeStoreType.olPrimaryExchangeMailbox ||
            type == Ol.OlExchangeStoreType.olExchangeMailbox ||
            type == Ol.OlExchangeStoreType.olAdditionalExchangeMailbox;

        private void Section(string title, Action write)
        {
            Line("");
            Line("== " + title + " ==");
            try
            {
                write();
            }
            catch (Exception ex)
            {
                Line("Section failed: " + Describe(ex));
            }
        }

        /// <summary>Reads one value; logs "name: value" (unless show is false) or the error, and returns the value or null.</summary>
        private object Field(string name, Func<object> read, bool show = true)
        {
            try
            {
                var value = read();
                if (show)
                {
                    Line($"{name}: {(value == null ? "(null)" : _mask.Text(value.ToString()))}");
                }
                return value;
            }
            catch (Exception ex)
            {
                Line($"{name}: {Describe(ex)}");
                return null;
            }
        }

        private static string Safe(Func<string> read)
        {
            try
            {
                return read();
            }
            catch
            {
                return "";
            }
        }

        // Error messages can quote paths and names, so they are anonymized too.
        private string Describe(Exception ex) =>
            ex is COMException com
                ? $"ERROR 0x{com.ErrorCode:X8} {_mask.Text(com.Message)}"
                : $"ERROR {ex.GetType().Name}: {_mask.Text(ex.Message)}";

        private void Line(string text)
        {
            try
            {
                File.AppendAllText(_path, text + Environment.NewLine, Encoding.UTF8);
            }
            catch (Exception ex)
            {
                Log.Error("Diagnostics write failed", ex);
            }
        }
    }
}
