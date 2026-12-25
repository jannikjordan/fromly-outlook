using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using Fromly.Core;
using Ol = Microsoft.Office.Interop.Outlook;
using Timer = System.Windows.Forms.Timer;

namespace Fromly.Outlook
{
    /// <summary>
    /// Keeps the signature of new compose items in line with their sender: once when the editor is
    /// ready, and again whenever From changes. Each item is watched until Outlook closes or unloads
    /// it, so a popped-out inline reply stays the same watched item.
    /// </summary>
    internal sealed class SignatureTracker : IDisposable
    {
        // Outlook swaps signatures between accounts itself right after From changes; read the
        // result this much later.
        private const int OutlookSwapMilliseconds = 300;

        // The editor and its signature bookmark appear a moment after the item: retry this often.
        private const int ReadyRetries = 10;
        private const int ReadyRetryMilliseconds = 200;

        private readonly Ol.Application _app;
        private readonly OutlookProfile _profile;
        private readonly SignatureStore _store;
        private readonly SignatureSwapper _swapper;
        private readonly Func<ProfileSettings> _settings;
        private readonly List<WatchedItem> _items = new List<WatchedItem>();

        internal SignatureTracker(Ol.Application app, OutlookProfile profile, SignatureStore store, Func<ProfileSettings> settings)
        {
            _app = app;
            _profile = profile;
            _store = store;
            _settings = settings;
            _swapper = new SignatureSwapper(app, store);
        }

        /// <summary>True while Fromly's own hidden helper item exists; its window events are not compose items.</summary>
        internal bool InHelper => _swapper.InHelper;

        public void Dispose()
        {
            foreach (var item in _items.ToArray())
            {
                item.Detach();
            }
        }

        /// <summary>
        /// Starts watching a compose item if it is new and the profile maps any signature. A second
        /// call for an item already watched (a popped-out inline reply) does nothing.
        /// </summary>
        internal void Track(Ol.MailItem mail, bool isReplyOrForward)
        {
            if (_settings().Signatures.Count == 0 || mail.Sent || !string.IsNullOrEmpty(mail.EntryID))
            {
                return;
            }
            if (_items.Any(i => SameObject(i.Mail, mail)))
            {
                return;
            }
            _items.Add(new WatchedItem(this, mail, isReplyOrForward));
        }

        /// <summary>The address the item is sent as: the on-behalf sender if set, else its account.</summary>
        private string EffectiveSender(Ol.MailItem mail)
        {
            var onBehalf = mail.SentOnBehalfOfName;
            if (!string.IsNullOrWhiteSpace(onBehalf))
            {
                return Address.IsValid(onBehalf) ? onBehalf.Trim() : ResolveSmtp(onBehalf);
            }
            var account = mail.SendUsingAccount ?? _profile.DefaultAccount();
            return account?.SmtpAddress ?? "";
        }

        // A sender picked from the address book is a display name; its SMTP address is what the
        // dialog maps. Null when it cannot be resolved, which leaves the signature alone.
        private string ResolveSmtp(string name)
        {
            try
            {
                var recipient = _app.Session.CreateRecipient(name);
                if (!recipient.Resolve())
                {
                    return null;
                }
                var entry = recipient.AddressEntry;
                var smtp = entry.GetExchangeUser()?.PrimarySmtpAddress ?? entry.Address;
                return Address.IsValid(smtp) ? smtp : null;
            }
            catch (Exception ex)
            {
                Log.Info("Sender not resolved to an address: " + ex.Message);
                return null;
            }
        }

        // What Outlook would use itself: the sender's own account, else the account the item goes through.
        private string OutlookDefault(Ol.MailItem mail, string sender, bool isReplyOrForward)
        {
            var account = _profile.FindAccount(sender) ?? mail.SendUsingAccount ?? _profile.DefaultAccount();
            return _store.OutlookDefault(account, isReplyOrForward);
        }

        // The editor that shows this item now: its own window, or an inline reply in a main window.
        private dynamic EditorFor(Ol.MailItem mail)
        {
            foreach (Ol.Inspector inspector in _app.Inspectors)
            {
                if (SameObject(inspector.CurrentItem, mail))
                {
                    return inspector.WordEditor;
                }
            }
            foreach (Ol.Explorer explorer in _app.Explorers)
            {
                if (SameObject(explorer.ActiveInlineResponse, mail))
                {
                    return explorer.ActiveInlineResponseWordEditor;
                }
            }
            return null;
        }

        // Two wrappers point to the same Outlook object when their IUnknown pointers match.
        private static bool SameObject(object a, object b)
        {
            if (a == null || b == null)
            {
                return false;
            }
            if (ReferenceEquals(a, b))
            {
                return true;
            }
            var pa = IntPtr.Zero;
            var pb = IntPtr.Zero;
            try
            {
                pa = Marshal.GetIUnknownForObject(a);
                pb = Marshal.GetIUnknownForObject(b);
                return pa == pb;
            }
            finally
            {
                if (pa != IntPtr.Zero)
                {
                    Marshal.Release(pa);
                }
                if (pb != IntPtr.Zero)
                {
                    Marshal.Release(pb);
                }
            }
        }

        /// <summary>One watched compose item. Event handlers keep the item's wrapper alive.</summary>
        private sealed class WatchedItem
        {
            private readonly SignatureTracker _owner;
            private readonly bool _isReplyOrForward;
            private readonly Timer _timer = new Timer();
            private bool _detached;
            private bool _ready;
            private bool _givenUp;
            private bool _closing;
            private bool _resumeAfterClose;
            private int _closeChecks;

            // Whether the item had a signature bookmark when Fromly last looked; one that vanishes
            // before Outlook's own swap was deleted by the user.
            private bool _present;
            private int _attempts;
            private string _sender;
            private SignatureTarget _applied;
            private string _fingerprint;
            private int? _anchor;

            internal WatchedItem(SignatureTracker owner, Ol.MailItem mail, bool isReplyOrForward)
            {
                _owner = owner;
                Mail = mail;
                _isReplyOrForward = isReplyOrForward;
                _timer.Tick += OnTick;
                var events = (Ol.ItemEvents_10_Event)Mail;
                events.PropertyChange += OnPropertyChange;
                events.Close += OnClose;
                events.Unload += Detach;
                events.Send += OnSend;
                Start(ReadyRetryMilliseconds);
            }

            internal Ol.MailItem Mail { get; }

            internal void Detach()
            {
                if (_detached)
                {
                    return;
                }
                _detached = true;
                _owner._items.Remove(this);
                _timer.Stop();
                _timer.Dispose();
                Guard("Unwatch signature item", () =>
                {
                    var events = (Ol.ItemEvents_10_Event)Mail;
                    events.PropertyChange -= OnPropertyChange;
                    events.Close -= OnClose;
                    events.Unload -= Detach;
                    events.Send -= OnSend;
                });
            }

            // Close can still be cancelled (the "save changes?" prompt), so check a moment later
            // whether the item is really gone.
            private void OnClose(ref bool cancel)
            {
                _resumeAfterClose = _timer.Enabled;
                _closing = true;
                _timer.Stop();
                _timer.Interval = ReadyRetryMilliseconds;
                _timer.Start();
            }

            // A From change right before Send must not leave the old signature in the sent mail.
            private void OnSend(ref bool cancel)
            {
                if (!_timer.Enabled || _givenUp || _detached || _closing)
                {
                    return;
                }
                _timer.Stop();
                if (_ready)
                {
                    Guard("Signature before send", FromChanged);
                    return;
                }
                // Still opening: one last look, without further retries.
                _attempts = ReadyRetries;
                Guard("Signature before send", Open);
            }

            // Outlook swaps the signature itself right after the user picks another account, and
            // removes it with its bookmark when that account has none (tested on 16.0.20625). So the
            // event only checks that the user has not edited the signature and notes where it
            // starts; the swap runs once Outlook is done. The timer also merges the two events of
            // one change (SendUsingAccount, then SentOnBehalfOfName).
            private void OnPropertyChange(string name)
            {
                if ((name != "SendUsingAccount" && name != "SentOnBehalfOfName") || !_ready || _givenUp || _detached)
                {
                    return;
                }
                if (_timer.Enabled)
                {
                    // The second event of the same change: Outlook may already be swapping, so the
                    // signature was checked on the first one.
                    Start(OutlookSwapMilliseconds);
                    return;
                }
                Guard("Signature on From change", () =>
                {
                    var editor = _owner.EditorFor(Mail);
                    var range = editor == null ? null : SignatureSwapper.Range(editor);
                    if (range == null && _present)
                    {
                        GiveUp("the user removed the signature (seen on " + name + ")");
                        return;
                    }
                    if (range != null)
                    {
                        if (!_present)
                        {
                            GiveUp("the user added a signature (seen on " + name + ")");
                            return;
                        }
                        if (Signature.Fingerprint((string)range.WordOpenXML) != _fingerprint)
                        {
                            GiveUp("the user edited the signature (seen on " + name + ")");
                            return;
                        }
                        _anchor = (int)range.Start;
                    }
                    Start(OutlookSwapMilliseconds);
                });
            }

            private void Start(int milliseconds)
            {
                if (_detached || _givenUp)
                {
                    return;
                }
                _timer.Stop();
                _timer.Interval = milliseconds;
                _timer.Start();
            }

            private void OnTick(object sender, EventArgs e)
            {
                _timer.Stop();
                if (_closing)
                {
                    _closing = false;
                    CheckClosed();
                    return;
                }
                if (_detached || _givenUp)
                {
                    return;
                }
                if (_ready)
                {
                    Guard("Signature update", FromChanged);
                    return;
                }
                try
                {
                    Open();
                }
                catch (Exception ex)
                {
                    // The editor may not answer yet while the window builds; that is what the retries are for.
                    if (++_attempts < ReadyRetries)
                    {
                        Start(ReadyRetryMilliseconds);
                    }
                    else
                    {
                        Log.Error("Signature: editor not ready", ex);
                        GiveUp("the editor did not become ready");
                    }
                }
            }

            private void CheckClosed()
            {
                bool open;
                try
                {
                    open = _owner.EditorFor(Mail) != null;
                }
                catch (Exception ex)
                {
                    // Unclear whether the item is still open: look again, a few times.
                    if (++_closeChecks < ReadyRetries)
                    {
                        _closing = true;
                        _timer.Interval = ReadyRetryMilliseconds;
                        _timer.Start();
                        return;
                    }
                    Log.Info("Signature: close check failed, stop watching: " + ex.Message);
                    open = false;
                }
                _closeChecks = 0;
                if (!open)
                {
                    Detach();
                }
                else if (_resumeAfterClose)
                {
                    // The close was cancelled: pick up the swap the close interrupted.
                    Start(_ready ? OutlookSwapMilliseconds : ReadyRetryMilliseconds);
                }
            }

            // Waits for the editor and its signature bookmark, takes the signature's fingerprint
            // and applies the mapping of the sender the item opened with.
            private void Open()
            {
                var editor = _owner.EditorFor(Mail);
                var range = editor == null ? null : SignatureSwapper.Range(editor);
                if (range == null)
                {
                    if (++_attempts < ReadyRetries)
                    {
                        Start(ReadyRetryMilliseconds);
                        return;
                    }
                    OpenWithoutSignature(editor);
                    return;
                }
                var fingerprint = Signature.Fingerprint((string)range.WordOpenXML);
                var anchor = (int)range.Start;
                var sender = _owner.EffectiveSender(Mail);
                var target = Signature.OnOpen(_owner._settings(), sender, _isReplyOrForward,
                    _owner.OutlookDefault(Mail, sender, _isReplyOrForward));
                // Ready only once everything is read, so a failed read is retried as an open.
                _fingerprint = fingerprint;
                _anchor = anchor;
                _sender = sender;
                _present = true;
                _ready = true;
                Guard("Signature on open", () => Swap(editor, target, "open"));
            }

            // Outlook added no signature: the sender's account has none, or Fromly's default sender
            // took over before Outlook inserted one. A mapped signature goes where Outlook puts one.
            private void OpenWithoutSignature(dynamic editor)
            {
                var sender = editor == null ? null : _owner.EffectiveSender(Mail);
                var target = sender == null ? SignatureTarget.Keep : Signature.OnOpen(_owner._settings(), sender, _isReplyOrForward, null);
                if (target.Action != SignatureAction.Insert)
                {
                    GiveUp("no signature bookmark in this item");
                    return;
                }
                _sender = sender;
                _anchor = SignatureSwapper.SignatureSpot;
                _ready = true;
                Guard("Signature on open", () => Swap(editor, target, "open"));
            }

            // Runs after Outlook's own swap: whatever the bookmark holds now is Outlook's or Fromly's.
            private void FromChanged()
            {
                var editor = _owner.EditorFor(Mail);
                var sender = _owner.EffectiveSender(Mail);
                if (editor == null || sender == null)
                {
                    return;
                }
                var target = Signature.OnChange(_owner._settings(), _sender, sender, _isReplyOrForward,
                    _owner.OutlookDefault(Mail, sender, _isReplyOrForward));
                _sender = sender;
                var range = SignatureSwapper.Range(editor);
                var current = range == null ? null : Signature.Fingerprint((string)range.WordOpenXML);
                if (target.Action == SignatureAction.Keep)
                {
                    Observe(range, current);
                    return;
                }
                if (target.SameAs(_applied) && current != null && current == _fingerprint)
                {
                    return;
                }
                Swap(editor, target, "From change");
            }

            private void Swap(dynamic editor, SignatureTarget target, string when)
            {
                if (target.Action == SignatureAction.Keep)
                {
                    return;
                }
                var result = (SwapResult)_owner._swapper.Apply(editor, Mail.BodyFormat, target, _anchor, out string fingerprint);
                Log.Info($"Signature on {when}: {target} -> {result}");
                switch (result)
                {
                    case SwapResult.Done when fingerprint != null:
                        _fingerprint = fingerprint;
                        _applied = target;
                        _present = true;
                        break;
                    case SwapResult.Done when target.Action == SignatureAction.Remove && SignatureSwapper.Range(editor) == null:
                        // Outlook had already removed it: nothing to read back, the next insert uses the anchor.
                        _fingerprint = null;
                        _present = false;
                        _applied = target;
                        break;
                    case SwapResult.Done:
                        GiveUp("the new signature could not be read back");
                        break;
                    case SwapResult.Unsupported:
                        GiveUp("this mail format is not supported");
                        break;
                    default:
                        // Nothing changed; what the item holds now (Outlook's swap, if any) is the baseline.
                        var range = SignatureSwapper.Range(editor);
                        Observe(range, range == null ? null : Signature.Fingerprint((string)range.WordOpenXML));
                        break;
                }
            }

            private void Observe(dynamic range, string fingerprint)
            {
                _fingerprint = fingerprint;
                _present = range != null;
                _applied = null;
            }

            private void GiveUp(string why)
            {
                _givenUp = true;
                _timer.Stop();
                Log.Info("Signature: " + why + ", leaving the item alone");
            }
        }

        private static void Guard(string what, Action action)
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                Log.Error(what + " failed", ex);
            }
        }
    }
}
