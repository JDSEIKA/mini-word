using System;
using System.Drawing;
using System.Windows.Forms;

namespace WordPadClone.Dialogs
{
    internal sealed class PasswordDialog : Form
    {
        private readonly TextBox _password;
        private readonly TextBox _confirm;

        public PasswordDialog(string title, bool confirm)
        {
            Text = title;
            ClientSize = new Size(380, confirm ? 190 : 135);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            Font = new Font("Segoe UI", 9f);
            BackColor = Color.White;

            Label label = new Label();
            label.Text = "Contraseña:";
            label.AutoSize = true;
            label.Location = new Point(16, 18);
            Controls.Add(label);

            _password = new TextBox();
            _password.UseSystemPasswordChar = true;
            _password.Location = new Point(16, 40);
            _password.Width = 340;
            _password.AccessibleName = "Contraseña";
            Controls.Add(_password);

            if (confirm)
            {
                Label repeat = new Label();
                repeat.Text = "Repetir contraseña:";
                repeat.AutoSize = true;
                repeat.Location = new Point(16, 78);
                Controls.Add(repeat);

                _confirm = new TextBox();
                _confirm.UseSystemPasswordChar = true;
                _confirm.Location = new Point(16, 100);
                _confirm.Width = 340;
                _confirm.AccessibleName = "Repetir contraseña";
                Controls.Add(_confirm);
            }

            Button ok = new Button();
            ok.Text = "Aceptar";
            ok.Location = new Point(176, confirm ? 145 : 90);
            ok.Width = 90;
            ok.DialogResult = DialogResult.OK;
            ok.Click += delegate
            {
                if (_password.Text.Length == 0)
                {
                    MessageBox.Show(this, "Escriba una contraseña.", "Mini Word",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    DialogResult = DialogResult.None;
                    return;
                }
                if (confirm && !string.Equals(_password.Text, _confirm.Text, StringComparison.Ordinal))
                {
                    MessageBox.Show(this, "Las contraseñas no coinciden.", "Mini Word",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    DialogResult = DialogResult.None;
                }
            };
            Controls.Add(ok);

            Button cancel = new Button();
            cancel.Text = "Cancelar";
            cancel.Location = new Point(272, confirm ? 145 : 90);
            cancel.Width = 90;
            cancel.DialogResult = DialogResult.Cancel;
            Controls.Add(cancel);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        public string Password
        {
            get { return _password.Text; }
        }
    }
}
