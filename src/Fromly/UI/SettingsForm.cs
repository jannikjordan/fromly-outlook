using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Fromly.Core;

namespace Fromly.UI
{
    /// <summary>
    /// The "Default sender" dialog: one radio list grouped by accounts, shared mailboxes and manual
    /// entries; each address has a signature for new mails and one for replies and forwards.
    /// </summary>
    internal sealed class SettingsForm : Form
    {
        private readonly Localizer _text;
        private readonly Func<List<SenderCandidate>> _discover;
        private readonly Func<bool, string> _diagnose;
        private readonly Func<List<string>> _signatureNames;
        private readonly ProfileSettings _settings;
        private readonly FlowLayoutPanel _list;
        private readonly CheckBox _replies;
        private readonly CheckBox _switchSignatures;
        private List<SenderCandidate> _discovered = new List<SenderCandidate>();
        private List<string> _signatures = new List<string>();
        private string _selected;

        /// <summary>The edited settings after the user pressed Save.</summary>
        internal ProfileSettings Result { get; private set; }

        internal SettingsForm(Localizer text, ProfileSettings settings, Func<List<SenderCandidate>> discover, Func<bool, string> diagnose,
            Func<List<string>> signatureNames)
        {
            _text = text;
            _discover = discover;
            _diagnose = diagnose;
            _signatureNames = signatureNames;
            _settings = settings.Clone();
            _selected = _settings.DefaultSender;

            Text = text["dialog.title"];
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Dpi;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(760, 520);
            Padding = new Padding(14);

            var intro = new Label { Text = text["dialog.intro"], Dock = DockStyle.Top, Height = 44, AutoEllipsis = true };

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
                Height = 26,
            };
            _switchSignatures = new CheckBox
            {
                Text = text["dialog.switchSignatures"],
                Checked = _settings.SwitchSignaturesOnFromChange,
                Dock = DockStyle.Bottom,
                Height = 26,
            };

            var save = new Button { Text = text["dialog.save"], DialogResult = DialogResult.OK, AutoSize = true };
            save.Click += (s, e) =>
            {
                var result = _settings.Clone();
                result.DefaultSender = _selected ?? "";
                result.ApplyToRepliesAndForwards = _replies.Checked;
                result.SwitchSignaturesOnFromChange = _switchSignatures.Checked;
                Result = result;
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
            Controls.Add(_switchSignatures);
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
            try
            {
                _signatures = _signatureNames();
            }
            catch (Exception ex)
            {
                Log.Error("Listing signatures failed", ex);
                _signatures = new List<string>();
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

            _list.Controls.Add(new HeaderRow(_text["dialog.column.sender"], _text["dialog.column.newMail"], _text["dialog.column.reply"]));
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
                var remove = c.Kind == CandidateKind.Manual ? (Action)(() => RemoveManual(c.Address)) : null;
                var row = new RadioRow(c.Label, c.Address, tag, Address.Same(c.Address, _selected), _text["dialog.remove"], remove,
                    c.Resolved ? SignatureBox(c.Address, false) : null,
                    c.Resolved ? SignatureBox(c.Address, true) : null) { Enabled = c.Resolved };
                AddRow(row);
            }
        }

        // One signature dropdown: Outlook's own choice, no signature, then the user's signatures.
        // A saved name whose file is gone stays visible and selected, marked as not found.
        private ComboBox SignatureBox(string address, bool reply)
        {
            _settings.Signatures.TryGetValue(address, out var choice);
            var current = choice?.For(reply);
            var items = new List<SignatureItem>
            {
                new SignatureItem(null, _text["signature.outlookDefault"]),
                new SignatureItem(Signature.NoneValue, _text["signature.none"]),
            };
            items.AddRange(_signatures.Select(n => new SignatureItem(n, n)));
            if (current != null && !items.Any(i => string.Equals(i.Value, current, StringComparison.OrdinalIgnoreCase)))
            {
                items.Add(new SignatureItem(current, _text.Format("signature.missing", current)));
            }
            var box = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = SignatureColumnWidth, Dock = DockStyle.Right };
            box.Items.AddRange(items.Cast<object>().ToArray());
            box.SelectedItem = items.First(i => string.Equals(i.Value, current, StringComparison.OrdinalIgnoreCase));
            box.SelectedIndexChanged += (s, e) => SetSignature(address, reply, ((SignatureItem)box.SelectedItem).Value);
            return box;
        }

        private void SetSignature(string address, bool reply, string value)
        {
            if (!_settings.Signatures.TryGetValue(address, out var choice))
            {
                choice = new SignatureChoice();
                _settings.Signatures[address] = choice;
            }
            if (reply)
            {
                choice.Reply = value;
            }
            else
            {
                choice.NewMail = value;
            }
            if (choice.IsEmpty)
            {
                _settings.Signatures.Remove(address);
            }
        }

        private const int SignatureColumnWidth = 170;
        private const int ColumnGap = 8;

        /// <summary>An entry of a signature dropdown; Value is what the settings store.</summary>
        private sealed class SignatureItem
        {
            internal SignatureItem(string value, string text)
            {
                Value = value;
                Text = text;
            }

            internal string Value { get; }

            internal string Text { get; }

            public override string ToString() => Text;
        }

        /// <summary>Column titles, laid out like the rows below them.</summary>
        private sealed class HeaderRow : Panel
        {
            internal HeaderRow(string sender, string newMail, string reply)
            {
                Height = 24;
                Margin = new Padding(0);
                Padding = new Padding(8, 0, 8, 0);
                BackColor = SystemColors.Control;
                Controls.Add(Title(sender, DockStyle.Fill, 0));
                Controls.Add(Title(newMail, DockStyle.Right, SignatureColumnWidth));
                Controls.Add(new Panel { Dock = DockStyle.Right, Width = ColumnGap });
                Controls.Add(Title(reply, DockStyle.Right, SignatureColumnWidth));
            }

            private static Label Title(string text, DockStyle dock, int width) => new Label
            {
                Text = text,
                Dock = dock,
                Width = width,
                ForeColor = SystemColors.GrayText,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
            };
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
            _settings.Signatures.Remove(address);
            if (Address.Same(_selected, address))
            {
                _selected = "";
            }
            Render();
        }

        /// <summary>
        /// One selectable line: radio button with label, an optional tag or remove link, and the two
        /// signature dropdowns when the address can have signatures.
        /// </summary>
        private sealed class RadioRow : Panel
        {
            private readonly RadioButton _radio;
            private readonly string _address;

            internal event Action<string> Selected;

            internal RadioRow(string label, string address, string tag, bool isChecked, string removeText = null, Action remove = null,
                ComboBox newMail = null, ComboBox reply = null)
            {
                _address = address;
                Height = 30;
                Margin = new Padding(0);
                Padding = new Padding(6, 3, 8, 0);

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

                // Docking runs from the last control added: the reply box sits at the right edge,
                // then the new-mail box, then the tag or link, and the radio fills the rest.
                Controls.Add(_radio);
                if (remove != null)
                {
                    var link = new LinkLabel { Text = removeText, Dock = DockStyle.Right, AutoSize = true, Padding = new Padding(0, 4, 6, 0) };
                    link.LinkClicked += (s, e) => remove();
                    Controls.Add(link);
                }
                else if (!string.IsNullOrEmpty(tag))
                {
                    Controls.Add(new Label
                    {
                        Text = tag,
                        ForeColor = SystemColors.GrayText,
                        Dock = DockStyle.Right,
                        AutoSize = true,
                        Padding = new Padding(0, 4, 6, 0),
                    });
                }
                if (newMail != null && reply != null)
                {
                    Controls.Add(newMail);
                    Controls.Add(new Panel { Dock = DockStyle.Right, Width = ColumnGap });
                    Controls.Add(reply);
                }
                else
                {
                    // Keeps tags in line with the rows that have dropdowns.
                    Controls.Add(new Panel { Dock = DockStyle.Right, Width = SignatureColumnWidth * 2 + ColumnGap });
                }
            }
        }
    }
}
