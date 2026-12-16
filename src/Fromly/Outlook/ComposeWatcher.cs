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
        private readonly List<PendingInspector> _pending = new List<PendingInspector>();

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
                    ApplyDefault(mail, null);
                }
            }
            catch (Exception ex)
            {
                Log.Info("NewInspector too early, retrying on Activate: " + ex.Message);
                _pending.Add(new PendingInspector(this, inspector));
            }
        }

        /// <summary>One-shot Activate hook for one inspector (Activate has no sender argument).</summary>
        private sealed class PendingInspector
        {
            private readonly ComposeWatcher _owner;
            private readonly Ol.Inspector _inspector;

            internal PendingInspector(ComposeWatcher owner, Ol.Inspector inspector)
            {
                _owner = owner;
                _inspector = inspector;
                ((Ol.InspectorEvents_10_Event)_inspector).Activate += OnActivate;
            }

            internal void Detach()
            {
                ((Ol.InspectorEvents_10_Event)_inspector).Activate -= OnActivate;
                _owner._pending.Remove(this);
            }

            private void OnActivate()
            {
                Detach();
                Guard("Activate", () =>
                {
                    if (_inspector.CurrentItem is Ol.MailItem mail)
                    {
                        _owner.ApplyDefault(mail, null);
                    }
                });
            }
        }

        private void OnInlineResponse(object item)
        {
            Guard("InlineResponse", () =>
            {
                if (item is Ol.MailItem mail)
                {
                    ApplyDefault(mail, true);
                }
            });
        }

        private void ApplyDefault(Ol.MailItem mail, bool? isReplyOrForward)
        {
            var settings = _settings();
            var state = _profile.Describe(mail, _profile.DefaultAccount(), isReplyOrForward);
            var decision = SenderPolicy.Decide(state, settings, a => _profile.FindAccount(a) != null);
            if (decision == SenderDecision.Skip)
            {
                return;
            }
            _profile.Apply(mail, decision, settings.DefaultSender);
            Log.Info($"Sender set ({decision}, reply/forward: {state.IsReplyOrForward})");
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
