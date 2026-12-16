using System;
using System.Drawing;
using System.Windows.Forms;
using Fromly.Core;

namespace Fromly.UI
{
    /// <summary>Asks for one email address and validates it inline.</summary>
    internal sealed class AddAddressForm : Form
    {
        private readonly TextBox _input;
        private readonly Label _error;

        internal string Address => _input.Text.Trim();

        internal AddAddressForm(Localizer text, Func<string, bool> isDuplicate)
        {
            Text = text["add.title"];
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Dpi;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(420, 172);
            Padding = new Padding(14);

            var prompt = new Label { Text = text["add.prompt"], Dock = DockStyle.Top, Height = 44 };
            _input = new TextBox { Dock = DockStyle.Top };
            _error = new Label { Dock = DockStyle.Top, Height = 28, ForeColor = Color.Firebrick, Padding = new Padding(0, 4, 0, 0) };
            _input.TextChanged += (s, e) => _error.Text = "";

            var ok = new Button { Text = text["dialog.add"], AutoSize = true };
            ok.Click += (s, e) =>
            {
                if (!Core.Address.IsValid(Address))
                {
                    _error.Text = text["add.invalid"];
                    return;
                }
                if (isDuplicate(Address))
                {
                    _error.Text = text["add.duplicate"];
                    return;
                }
                DialogResult = DialogResult.OK;
            };
            var cancel = new Button { Text = text["dialog.cancel"], DialogResult = DialogResult.Cancel, AutoSize = true };
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40, FlowDirection = FlowDirection.RightToLeft };
            buttons.Controls.AddRange(new Control[] { ok, cancel });
            AcceptButton = ok;
            CancelButton = cancel;

            Controls.Add(buttons);
            Controls.Add(_error);
            Controls.Add(_input);
            Controls.Add(prompt);
            Shown += (s, e) => _input.Focus();
        }
    }
}
