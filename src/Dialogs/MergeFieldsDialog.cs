using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using WordPadClone.Controls;

namespace WordPadClone.Dialogs
{
    internal sealed class MergeFieldsDialog : Form
    {
        private readonly NativeDocumentEditor _editor;
        private readonly List<string> _names;
        private readonly TextBox _value;
        private readonly ListBox _list;

        public MergeFieldsDialog(NativeDocumentEditor editor)
        {
            _editor = editor;
            _names = editor.MergeFieldNames();
            Text = "Combinar correspondencia";
            Font = new Font("Segoe UI", 9f);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(560, 340);
            BackColor = Color.White;

            Label title = new Label();
            title.Text = "Datos de combinación";
            title.Font = new Font("Segoe UI Semibold", 12f);
            title.AutoSize = true;
            title.Location = new Point(14, 10);
            Controls.Add(title);

            _list = new ListBox();
            _list.Location = new Point(14, 42);
            _list.Size = new Size(180, 230);
            _list.AccessibleName = "Campos de combinación";
            _list.SelectedIndexChanged += delegate { LoadValue(); };
            Controls.Add(_list);

            Label label = new Label();
            label.Text = "Valor:";
            label.Location = new Point(208, 42);
            label.AutoSize = true;
            Controls.Add(label);

            _value = new TextBox();
            _value.Location = new Point(208, 64);
            _value.Size = new Size(330, 24);
            _value.AccessibleName = "Valor del campo";
            Controls.Add(_value);

            Button apply = new Button();
            apply.Text = "Aplicar";
            apply.Location = new Point(208, 100);
            apply.Width = 90;
            apply.Click += delegate
            {
                if (_list.SelectedIndex < 0) return;
                Dictionary<string, string> values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < _names.Count; i++)
                {
                    string value = _editor.Document.MergeData.ContainsKey(_names[i])
                        ? _editor.Document.MergeData[_names[i]] : string.Empty;
                    values[_names[i]] = value;
                }
                values[_names[_list.SelectedIndex]] = _value.Text;
                _editor.ApplyMergeData(values);
            };
            Controls.Add(apply);

            Button close = new Button();
            close.Text = "Cerrar";
            close.DialogResult = DialogResult.OK;
            close.Location = new Point(458, 300);
            close.Width = 80;
            Controls.Add(close);
            AcceptButton = close;
            CancelButton = close;

            for (int i = 0; i < _names.Count; i++) _list.Items.Add(_names[i]);
            if (_list.Items.Count > 0) _list.SelectedIndex = 0;
            else _value.Enabled = false;
        }

        private void LoadValue()
        {
            if (_list.SelectedIndex < 0) return;
            string name = _names[_list.SelectedIndex];
            _value.Text = _editor.Document.MergeData.ContainsKey(name)
                ? _editor.Document.MergeData[name] : string.Empty;
        }
    }
}
