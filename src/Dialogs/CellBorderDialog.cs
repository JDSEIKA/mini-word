using System;
using System.Drawing;
using System.Windows.Forms;

namespace WordPadClone.Dialogs
{
    internal sealed class CellBorderDialog : Form
    {
        private readonly Button _colorButton;
        private readonly NumericUpDown _size;
        private Color _color = Color.FromArgb(90, 100, 112);

        public Color BorderColor { get { return _color; } }
        public int BorderSize { get { return (int)_size.Value; } }

        public CellBorderDialog()
        {
            Text = "Bordes de celda";
            Font = new Font("Segoe UI", 9f);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(320, 150);

            Label colorLabel = new Label();
            colorLabel.Text = "Color:";
            colorLabel.Location = new Point(16, 20);
            colorLabel.AutoSize = true;
            Controls.Add(colorLabel);

            _colorButton = new Button();
            _colorButton.AccessibleName = "Color del borde";
            _colorButton.Text = "Elegir color...";
            _colorButton.Location = new Point(90, 14);
            _colorButton.Width = 150;
            _colorButton.Click += delegate
            {
                using (ColorDialog dialog = new ColorDialog())
                {
                    dialog.FullOpen = true;
                    dialog.Color = _color;
                    if (dialog.ShowDialog(this) == DialogResult.OK) _color = dialog.Color;
                }
            };
            Controls.Add(_colorButton);

            Label sizeLabel = new Label();
            sizeLabel.Text = "Grosor:";
            sizeLabel.Location = new Point(16, 58);
            sizeLabel.AutoSize = true;
            Controls.Add(sizeLabel);

            _size = new NumericUpDown();
            _size.AccessibleName = "Grosor del borde";
            _size.Minimum = 1;
            _size.Maximum = 6;
            _size.Value = 1;
            _size.Location = new Point(90, 52);
            _size.Width = 70;
            Controls.Add(_size);

            Label points = new Label();
            points.Text = "puntos";
            points.Location = new Point(168, 56);
            points.AutoSize = true;
            Controls.Add(points);

            Button ok = new Button();
            ok.Text = "Aceptar";
            ok.DialogResult = DialogResult.OK;
            ok.Location = new Point(140, 104);
            ok.Width = 78;
            Controls.Add(ok);

            Button cancel = new Button();
            cancel.Text = "Cancelar";
            cancel.DialogResult = DialogResult.Cancel;
            cancel.Location = new Point(224, 104);
            cancel.Width = 78;
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;
        }
    }
}
