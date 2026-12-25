using System;
using System.Collections.Generic;
using Fromly.Core;
using Ol = Microsoft.Office.Interop.Outlook;

namespace Fromly.Outlook
{
    /// <summary>
    /// Watches compose windows and inline replies, applies the default sender once per item and
    /// hands new items to the <see cref="SignatureTracker"/>.
    /// COM objects with event sinks are kept in fields: a collected wrapper stops firing events.
    /// </summary>
    internal sealed class ComposeWatcher : IDisposable
    {
        private readonly OutlookProfile _profile;
        private readonly Func<ProfileSettings> _settings;
        private readonly Ol.Inspectors _inspectors;
        private readonly Ol.Explorers _explorers;
        private readonly List<WatchedExplorer> _watchedExplorers = new List<WatchedExplorer>();
        private readonly List<ActivateOnce> _pending = new List<ActivateOnce>();
        private readonly SignatureTracker _signatures;

        internal ComposeWatcher(Ol.Application app, OutlookProfile profile, Func<ProfileSettings> settings)
        {
            _profile = profile;
            _settings = settings;
            _inspectors = app.Inspectors;
            _explorers = app.Explorers;
            _signatures = new SignatureTracker(app, profile, new SignatureStore(app.Version, profile.ProfileName), settings);

            try
            {
                ((Ol.InspectorsEvents_Event)_inspectors).NewInspector += OnNewInspector;
                ((Ol.ExplorersEvents_Event)_explorers).NewExplorer += WatchExplorer;
                foreach (Ol.Explorer explorer in _explorers)
                {
                    WatchExplorer(explorer);
                }
            }
            catch
            {
                // Half a subscription would leave handlers that Dispose never sees.
                Dispose();
                throw;
            }
        }

        public void Dispose()
        {
            Guard("Unsubscribe inspectors", () => ((Ol.InspectorsEvents_Event)_inspectors).NewInspector -= OnNewInspector);
            Guard("Unsubscribe explorers", () => ((Ol.ExplorersEvents_Event)_explorers).NewExplorer -= WatchExplorer);
            foreach (var explorer in _watchedExplorers.ToArray())
            {
                explorer.Detach();
            }
            foreach (var pending in _pending.ToArray())
            {
                pending.Detach();
            }
            _signatures.Dispose();
        }

        private void WatchExplorer(Ol.Explorer explorer)
        {
            Guard("Watch explorer", () => new WatchedExplorer(this, explorer));
        }

        /// <summary>InlineResponse hook for one main window, released when the window closes.</summary>
        private sealed class WatchedExplorer
        {
            private readonly ComposeWatcher _owner;
            private readonly Ol.Explorer _explorer;

            internal WatchedExplorer(ComposeWatcher owner, Ol.Explorer explorer)
            {
                _owner = owner;
                _explorer = explorer;
                ((Ol.ExplorerEvents_10_Event)_explorer).InlineResponse += _owner.OnInlineResponse;
                ((Ol.ExplorerEvents_10_Event)_explorer).Close += Detach;
                _owner._watchedExplorers.Add(this);
            }

            internal void Detach()
            {
                _owner._watchedExplorers.Remove(this);
                Guard("Unwatch explorer", () =>
                {
                    ((Ol.ExplorerEvents_10_Event)_explorer).InlineResponse -= _owner.OnInlineResponse;
                    ((Ol.ExplorerEvents_10_Event)_explorer).Close -= Detach;
                });
            }
        }

        // The From field only shows a sender that is set before the window draws, so apply it
        // in NewInspector (tested on Microsoft 365 Apps 16.0.20625). If the item is not ready
        // yet, retry once on the first Activate.
        private void OnNewInspector(Ol.Inspector inspector)
        {
            // Fromly's own hidden item for rendering a signature is not something the user composes.
            if (_signatures.InHelper)
            {
                return;
            }
            try
            {
                if (inspector.CurrentItem is Ol.MailItem mail)
                {
                    if (_settings().HasDefault)
                    {
                        ApplyDefault("NewInspector", mail, null, inspector);
                    }
                    _signatures.Track(mail, OutlookProfile.IsReplyOrForward(mail));
                }
            }
            catch (Exception ex)
            {
                Log.Info("NewInspector too early, retrying on Activate: " + ex.Message);
                Guard("Retry on Activate", () => new ActivateOnce(this, inspector, "Activate", () =>
                {
                    if (inspector.CurrentItem is Ol.MailItem mail)
                    {
                        if (_settings().HasDefault)
                        {
                            ApplyDefault("Activate", mail, null, null);
                        }
                        _signatures.Track(mail, OutlookProfile.IsReplyOrForward(mail));
                    }
                }));
            }
        }

        /// <summary>
        /// One-shot Activate hook for one inspector (Activate has no sender argument). Released on
        /// Activate or, if the window closes first, on Close.
        /// </summary>
        private sealed class ActivateOnce
        {
            private readonly ComposeWatcher _owner;
            private readonly Ol.Inspector _inspector;
            private readonly string _what;
            private readonly Action _action;

            internal ActivateOnce(ComposeWatcher owner, Ol.Inspector inspector, string what, Action action)
            {
                _owner = owner;
                _inspector = inspector;
                _what = what;
                _action = action;
                ((Ol.InspectorEvents_10_Event)_inspector).Activate += OnActivate;
                ((Ol.InspectorEvents_10_Event)_inspector).Close += Detach;
                _owner._pending.Add(this);
            }

            internal void Detach()
            {
                _owner._pending.Remove(this);
                Guard("Release " + _what, () =>
                {
                    ((Ol.InspectorEvents_10_Event)_inspector).Activate -= OnActivate;
                    ((Ol.InspectorEvents_10_Event)_inspector).Close -= Detach;
                });
            }

            private void OnActivate()
            {
                Detach();
                Guard(_what, _action);
            }
        }

        private void OnInlineResponse(object item)
        {
            Guard("InlineResponse", () =>
            {
                if (item is Ol.MailItem mail)
                {
                    if (_settings().HasDefault)
                    {
                        ApplyDefault("InlineResponse", mail, true, null);
                    }
                    _signatures.Track(mail, true);
                }
            });
        }

        // Every decision is logged with its reason, and an applied sender is read back right away
        // and again when the window first activates, to show whether Outlook kept it.
        private void ApplyDefault(string source, Ol.MailItem mail, bool? isReplyOrForward, Ol.Inspector inspector)
        {
            var settings = _settings();
            var state = _profile.Describe(mail, _profile.DefaultAccount(), isReplyOrForward);
            var decision = SenderPolicy.Decide(state, settings, a => _profile.FindAccount(a) != null, out var reason);
            Log.Info($"{source}: {decision} ({reason}); reply/forward {state.IsReplyOrForward}, " +
                     $"account '{state.CurrentAccount}', on behalf '{state.SentOnBehalfOf}', default account '{state.DefaultAccount}'");
            if (decision == SenderDecision.Skip)
            {
                return;
            }
            if (!_profile.Apply(mail, decision, settings.DefaultSender, out var skipped))
            {
                Log.Info($"{source}: not applied ({skipped})");
                return;
            }
            Log.Info($"{source}: after apply, {OutlookProfile.SenderFields(mail)}");
            // Only the first compose window after Outlook starts shows a sender set in
            // NewInspector; later windows keep showing the account until From is redrawn.
            if (inspector != null)
            {
                new ActivateOnce(this, inspector, "Activate redraw", () =>
                {
                    OutlookProfile.RedrawFrom(mail);
                    Log.Info($"{source}: From redrawn on first Activate, {OutlookProfile.SenderFields(mail)}");
                });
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
