using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Fromly.Core;

namespace Fromly.UI
{
    /// <summary>The "Default sender" dialog: one radio list grouped by accounts, shared mailboxes and manual entries.</summary>
    internal sealed class SettingsForm : Form
    {
        private readonly Localizer _text;
        private readonly Func<List<SenderCandidate>> _discover;
        private readonly Func<bool, string> _diagnose;
        private readonly ProfileSettings _settings;
        private readonly FlowLayoutPanel _list;
        private readonly CheckBox _replies;
        private List<SenderCandidate> _discovered = new List<SenderCandidate>();
        private string _selected;

        /// <summary>The edited settings after the user pressed Save.</summary>
        internal ProfileSettings Result { get; private set; }

        internal SettingsForm(Localizer text, ProfileSettings settings, Func<List<SenderCandidate>> discover, Func<bool, string> diagnose)
        {
            _text = text;
            _discover = discover;
            _diagnose = diagnose;
            _settings = new ProfileSettings
            {
                DefaultSender = settings.DefaultSender,
                ApplyToRepliesAndForwards = settings.ApplyToRepliesAndForwards,
                ManualAddresses = new List<string>(settings.ManualAddresses),
            };
            _selected = _settings.DefaultSender;

            Text = text["dialog.title"];
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Dpi;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(520, 460);
            Padding = new Padding(14);

            var intro = new Label { Text = text["dialog.intro"], Dock = DockStyle.Top, Height = 40, AutoEllipsis = true };

            _list = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoScroll = true,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = SystemColors.Window,
                Padding = new Padding(0, 0, 0, 4),
            };
            _list.Resize += (s, e) => FitRows();

            var add = new Button { Text = text["dialog.add"], AutoSize = true };
            add.Click += (s, e) => AddAddress();
            var refresh = new Button { Text = text["dialog.refresh"], AutoSize = true };
            refresh.Click += (s, e) => Reload();
            // One button, two reports: the anonymized one is meant for sharing, so it comes first.
            var diagnosticsMenu = new ContextMenuStrip();
            diagnosticsMenu.Items.Add(text["diagnostics.anonymized"], null, (s, e) => RunDiagnostics(true));
            diagnosticsMenu.Items.Add(text["diagnostics.full"], null, (s, e) => RunDiagnostics(false));
            var diagnostics = new Button { Text = text["dialog.diagnostics"] + " \u25BE", AutoSize = true };
            diagnostics.Click += (s, e) => diagnosticsMenu.Show(diagnostics, new Point(0, diagnostics.Height));
            var tools = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 38, Padding = new Padding(0, 6, 0, 0) };
            tools.Controls.AddRange(new Control[] { add, refresh, diagnostics });

            _replies = new CheckBox
            {
                Text = text["dialog.replies"],
                Checked = _settings.ApplyToRepliesAndForwards,
                Dock = DockStyle.Bottom,
                Height = 30,
            };

            var save = new Button { Text = text["dialog.save"], DialogResult = DialogResult.OK, AutoSize = true };
            save.Click += (s, e) => Result = new ProfileSettings
            {
                DefaultSender = _selected ?? "",
                ApplyToRepliesAndForwards = _replies.Checked,
                ManualAddresses = _settings.ManualAddresses,
            };
            var cancel = new Button { Text = text["dialog.cancel"], DialogResult = DialogResult.Cancel, AutoSize = true };
            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 44,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(0, 8, 0, 0),
            };
            buttons.Controls.AddRange(new Control[] { save, cancel });
            AcceptButton = save;
            CancelButton = cancel;

            // Dock order: Fill first, then the bottom bars from the bottom up, then the top label.
            Controls.Add(_list);
            Controls.Add(tools);
            Controls.Add(_replies);
            Controls.Add(buttons);
            Controls.Add(intro);

            Load += (s, e) => Reload();
        }

        private void Reload()
        {
            UseWaitCursor = true;
            try
            {
                _discovered = _discover();
            }
            catch (Exception ex)
            {
                Log.Error("Discovery failed", ex);
                _discovered = new List<SenderCandidate>();
            }
            finally
            {
                UseWaitCursor = false;
            }
            Render();
        }

        // Writes the report and opens it; if no app opens .txt files, shows where it is.
        private void RunDiagnostics(bool anonymize)
        {
            string path = null;
            UseWaitCursor = true;
            try
            {
                path = _diagnose(anonymize);
                Process.Start(path);
            }
            catch (Exception ex)
            {
                Log.Error("Diagnostics failed", ex);
                MessageBox.Show(this, path == null ? _text["diagnostics.failed"] : _text.Format("diagnostics.saved", path),
                    _text["error.title"], MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            finally
            {
                UseWaitCursor = false;
            }
        }

        private void Render()
        {
            _list.SuspendLayout();
            _list.Controls.Clear();

            AddRow(new RadioRow(_text["dialog.none"], "", null, string.IsNullOrWhiteSpace(_selected)));

            var candidates = SenderCandidate.Merge(_discovered, _settings.ManualAddresses);
            AddGroup("dialog.group.accounts", candidates.Where(c => c.Kind == CandidateKind.Account), "dialog.tag.account");
            AddGroup("dialog.group.shared", candidates.Where(c => c.Kind == CandidateKind.Shared), "dialog.tag.shared");
            AddGroup("dialog.group.manual", candidates.Where(c => c.Kind == CandidateKind.Manual), null);

            // A saved default that is no longer in the profile stays visible, but cannot be picked again.
            if (!string.IsNullOrWhiteSpace(_selected) && !candidates.Any(c => Address.Same(c.Address, _selected)))
            {
                var missing = new RadioRow(_selected, _selected, _text["dialog.tag.missing"], true) { Enabled = false };
                AddRow(missing);
            }

            _list.ResumeLayout();
            FitRows();
        }

        private void AddGroup(string titleKey, IEnumerable<SenderCandidate> items, string tagKey)
        {
            var list = items.ToList();
            if (list.Count == 0)
            {
                return;
            }
            _list.Controls.Add(new Label
            {
                Text = _text[titleKey],
                ForeColor = SystemColors.GrayText,
                BackColor = SystemColors.Control,
                Padding = new Padding(8, 3, 0, 3),
                AutoSize = false,
                Height = 24,
                Margin = new Padding(0),
            });
            foreach (var c in list)
            {
                var tag = !c.Resolved ? _text["dialog.tag.unresolved"]
                    : Address.Same(c.Address, _selected) ? null
                    : tagKey == null ? null : _text[tagKey];
                var row = new RadioRow(c.Label, c.Address, tag, Address.Same(c.Address, _selected)) { Enabled = c.Resolved };
                if (c.Kind == CandidateKind.Manual)
                {
                    row.AddRemove(_text["dialog.remove"], () => RemoveManual(c.Address));
                }
                AddRow(row);
            }
        }

        private void AddRow(RadioRow row)
        {
            row.Selected += address => _selected = address;
            _list.Controls.Add(row);
        }

        private void FitRows()
        {
            var width = _list.ClientSize.Width - (_list.VerticalScroll.Visible ? SystemInformation.VerticalScrollBarWidth : 0);
            foreach (Control c in _list.Controls)
            {
                c.Width = Math.Max(100, width);
            }
        }

        private void AddAddress()
        {
            using (var dialog = new AddAddressForm(_text, a =>
                       SenderCandidate.Merge(_discovered, _settings.ManualAddresses).Any(c => Address.Same(c.Address, a))))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }
                _settings.ManualAddresses.Add(dialog.Address);
                _selected = dialog.Address;
                Render();
            }
        }

        private void RemoveManual(string address)
        {
            _settings.ManualAddresses.RemoveAll(a => Address.Same(a, address));
            if (Address.Same(_selected, address))
            {
                _selected = "";
            }
            Render();
        }

        /// <summary>One selectable line: radio button with label, an optional tag and remove link.</summary>
        private sealed class RadioRow : Panel
        {
            private readonly RadioButton _radio;
            private readonly string _address;

            internal event Action<string> Selected;

            internal RadioRow(string label, string address, string tag, bool isChecked)
            {
                _address = address;
                Height = 28;
                Margin = new Padding(0);
                Padding = new Padding(6, 0, 8, 0);

                _radio = new RadioButton { Text = label, Checked = isChecked, Dock = DockStyle.Fill, AutoEllipsis = true };
                // Radio buttons live in separate panels, so uncheck the others by hand.
                _radio.CheckedChanged += (s, e) =>
                {
                    if (!_radio.Checked)
                    {
                        return;
                    }
                    foreach (var other in Parent.Controls.OfType<RadioRow>().Where(r => r != this))
                    {
                        other._radio.Checked = false;
                    }
                    Selected?.Invoke(_address);
                };
                Controls.Add(_radio);

                if (!string.IsNullOrEmpty(tag))
                {
                    Controls.Add(new Label
                    {
                        Text = tag,
                        ForeColor = SystemColors.GrayText,
                        Dock = DockStyle.Right,
                        AutoSize = true,
                        Padding = new Padding(0, 6, 0, 0),
                    });
                }
            }

            internal void AddRemove(string text, Action remove)
            {
                var link = new LinkLabel { Text = text, Dock = DockStyle.Right, AutoSize = true, Padding = new Padding(0, 6, 0, 0) };
                link.LinkClicked += (s, e) => remove();
                Controls.Add(link);
            }
        }
    }
}
