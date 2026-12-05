using System;
using System.Drawing;
using System.Windows.Forms;

namespace WordPadClone.Dialogs
{
    internal sealed class RowHeightDialog : Form
    {
        private readonly CheckBox _automatic;
        private readonly NumericUpDown _centimeters;

        public int HeightTwips
        {
            get { return _automatic.Checked ? 0 : (int)Math.Round(_centimeters.Value * 567m); }
        }

        public RowHeightDialog()
        {
            Text = "Altura de fila";
            Font = new Font("Segoe UI", 9f);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(300, 135);

            _automatic = new CheckBox();
            _automatic.Text = "Automática";
            _automatic.Location = new Point(16, 16);
            _automatic.AutoSize = true;
            _automatic.Checked = true;
            Controls.Add(_automatic);

            Label label = new Label();
            label.Text = "Altura mínima:";
            label.Location = new Point(16, 50);
            label.AutoSize = true;
            Controls.Add(label);

            _centimeters = new NumericUpDown();
            _centimeters.AccessibleName = "Altura mínima en centímetros";
            _centimeters.Minimum = 0.2m;
            _centimeters.Maximum = 10m;
            _centimeters.DecimalPlaces = 1;
            _centimeters.Increment = 0.1m;
            _centimeters.Value = 1m;
            _centimeters.Location = new Point(112, 46);
            _centimeters.Width = 80;
            _centimeters.Enabled = false;
            Controls.Add(_centimeters);

            Label unit = new Label();
            unit.Text = "cm";
            unit.Location = new Point(198, 50);
            unit.AutoSize = true;
            Controls.Add(unit);

            _automatic.CheckedChanged += delegate { _centimeters.Enabled = !_automatic.Checked; };

            Button ok = new Button();
            ok.Text = "Aceptar";
            ok.DialogResult = DialogResult.OK;
            ok.Location = new Point(122, 92);
            ok.Width = 76;
            Controls.Add(ok);

            Button cancel = new Button();
            cancel.Text = "Cancelar";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.Location = new Point(204, 92);
            cancel.Width = 76;
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;
        }
    }
}
