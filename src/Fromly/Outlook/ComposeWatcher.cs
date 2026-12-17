using System;
using System.Collections.Generic;
using Fromly.Core;
using Ol = Microsoft.Office.Interop.Outlook;

namespace Fromly.Outlook
{
    /// <summary>
    /// Watches compose windows and inline replies and applies the default sender once per item.
    /// COM objects with event sinks are kept in fields: a collected wrapper stops firing events.
    /// </summary>
    internal sealed class ComposeWatcher : IDisposable
    {
        private readonly OutlookProfile _profile;
        private readonly Func<ProfileSettings> _settings;
        private readonly Ol.Inspectors _inspectors;
        private readonly Ol.Explorers _explorers;
        private readonly List<Ol.Explorer> _watchedExplorers = new List<Ol.Explorer>();
        private readonly List<ActivateOnce> _pending = new List<ActivateOnce>();

        internal ComposeWatcher(Ol.Application app, OutlookProfile profile, Func<ProfileSettings> settings)
        {
            _profile = profile;
            _settings = settings;
            _inspectors = app.Inspectors;
            _explorers = app.Explorers;

            ((Ol.InspectorsEvents_Event)_inspectors).NewInspector += OnNewInspector;
            ((Ol.ExplorersEvents_Event)_explorers).NewExplorer += WatchExplorer;
            foreach (Ol.Explorer explorer in _explorers)
            {
                WatchExplorer(explorer);
            }
        }

        public void Dispose()
        {
            ((Ol.InspectorsEvents_Event)_inspectors).NewInspector -= OnNewInspector;
            ((Ol.ExplorersEvents_Event)_explorers).NewExplorer -= WatchExplorer;
            foreach (var explorer in _watchedExplorers)
            {
                ((Ol.ExplorerEvents_10_Event)explorer).InlineResponse -= OnInlineResponse;
            }
            foreach (var pending in _pending.ToArray())
            {
                pending.Detach();
            }
            _watchedExplorers.Clear();
        }

        private void WatchExplorer(Ol.Explorer explorer)
        {
            ((Ol.ExplorerEvents_10_Event)explorer).InlineResponse += OnInlineResponse;
            _watchedExplorers.Add(explorer);
        }

        // The From field only shows a sender that is set before the window draws, so apply it
        // in NewInspector (tested on Microsoft 365 Apps 16.0.20625). If the item is not ready
        // yet, retry once on the first Activate.
        private void OnNewInspector(Ol.Inspector inspector)
        {
            try
            {
                if (inspector.CurrentItem is Ol.MailItem mail && _settings().HasDefault)
                {
                    ApplyDefault("NewInspector", mail, null, inspector);
                }
            }
            catch (Exception ex)
            {
                Log.Info("NewInspector too early, retrying on Activate: " + ex.Message);
                new ActivateOnce(this, inspector, "Activate", () =>
                {
                    if (inspector.CurrentItem is Ol.MailItem mail)
                    {
                        ApplyDefault("Activate", mail, null, null);
                    }
                });
            }
        }

        /// <summary>One-shot Activate hook for one inspector (Activate has no sender argument).</summary>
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
                _owner._pending.Add(this);
            }

            internal void Detach()
            {
                ((Ol.InspectorEvents_10_Event)_inspector).Activate -= OnActivate;
                _owner._pending.Remove(this);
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
                    ApplyDefault("InlineResponse", mail, true, null);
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
            _profile.Apply(mail, decision, settings.DefaultSender);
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
