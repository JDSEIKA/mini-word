using System;
using System.Drawing;
using System.Windows.Forms;

namespace WordPadClone.Dialogs
{
    internal sealed class CellMarginsDialog : Form
    {
        private readonly NumericUpDown _left;
        private readonly NumericUpDown _right;
        private readonly NumericUpDown _top;
        private readonly NumericUpDown _bottom;

        public int LeftTwips { get { return ToTwips(_left.Value); } }
        public int RightTwips { get { return ToTwips(_right.Value); } }
        public int TopTwips { get { return ToTwips(_top.Value); } }
        public int BottomTwips { get { return ToTwips(_bottom.Value); } }

        public CellMarginsDialog()
        {
            Text = "Márgenes de celda";
            Font = new Font("Segoe UI", 9f);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(350, 205);

            _left = AddField("Izquierda:", 16);
            _right = AddField("Derecha:", 54);
            _top = AddField("Superior:", 92);
            _bottom = AddField("Inferior:", 130);

            Label hint = new Label();
            hint.Text = "0 = margen automático";
            hint.ForeColor = Color.FromArgb(90, 100, 110);
            hint.Location = new Point(16, 162);
            hint.AutoSize = true;
            Controls.Add(hint);

            Button ok = new Button();
            ok.Text = "Aceptar";
            ok.DialogResult = DialogResult.OK;
            ok.Location = new Point(170, 165);
            ok.Width = 76;
            Controls.Add(ok);

            Button cancel = new Button();
            cancel.Text = "Cancelar";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.Location = new Point(252, 165);
            cancel.Width = 76;
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;
        }

        private NumericUpDown AddField(string caption, int y)
        {
            Label label = new Label();
            label.Text = caption;
            label.Location = new Point(16, y + 4);
            label.AutoSize = true;
            Controls.Add(label);

            NumericUpDown value = new NumericUpDown();
            value.AccessibleName = caption;
            value.Minimum = 0m;
            value.Maximum = 5m;
            value.DecimalPlaces = 1;
            value.Increment = 0.1m;
            value.Value = 0m;
            value.Location = new Point(110, y);
            value.Width = 90;
            Controls.Add(value);

            Label unit = new Label();
            unit.Text = "cm";
            unit.Location = new Point(206, y + 4);
            unit.AutoSize = true;
            Controls.Add(unit);
            return value;
        }

        private static int ToTwips(decimal centimeters)
        {
            return (int)Math.Round(centimeters * 567m);
        }
    }
}
