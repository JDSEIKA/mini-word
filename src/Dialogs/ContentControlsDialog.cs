using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using WordPadClone.Controls;

namespace WordPadClone.Dialogs
{
    internal sealed class ContentControlsDialog : Form
    {
        private readonly NativeDocumentEditor _editor;
        private readonly ListBox _list;
        private readonly TextBox _text;
        private readonly List<int> _paragraphs;

        public ContentControlsDialog(NativeDocumentEditor editor)
        {
            _editor = editor;
            _paragraphs = editor.ContentControlParagraphs();
            Text = "Controles de contenido";
            Font = new Font("Segoe UI", 9f);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(560, 360);
            MinimumSize = new Size(420, 300);
            BackColor = Color.White;

            Label title = new Label();
            title.Text = "Controles de contenido";
            title.Font = new Font("Segoe UI Semibold", 12f);
            title.AutoSize = true;
            title.Location = new Point(14, 10);
            Controls.Add(title);

            _list = new ListBox();
            _list.Location = new Point(14, 42);
            _list.Size = new Size(180, 260);
            _list.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left;
            _list.AccessibleName = "Controles de contenido";
            _list.SelectedIndexChanged += delegate { LoadSelected(); };
            Controls.Add(_list);

            _text = new TextBox();
            _text.Multiline = true;
            _text.ScrollBars = ScrollBars.Vertical;
            _text.Location = new Point(206, 42);
            _text.Size = new Size(340, 225);
            _text.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            _text.AccessibleName = "Texto del control";
            Controls.Add(_text);

            Button apply = new Button();
            apply.Text = "Aplicar";
            apply.Location = new Point(206, 278);
            apply.Width = 90;
            apply.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            apply.Click += delegate { ApplyText(); };
            Controls.Add(apply);

            Button close = new Button();
            close.Text = "Cerrar";
            close.DialogResult = DialogResult.OK;
            close.Location = new Point(466, 318);
            close.Width = 80;
            close.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            Controls.Add(close);
            AcceptButton = close;
            CancelButton = close;

            for (int i = 0; i < _paragraphs.Count; i++)
                _list.Items.Add("Control " + (i + 1) + " · párrafo " + (_paragraphs[i] + 1));
            if (_list.Items.Count > 0) _list.SelectedIndex = 0;
        }

        private void LoadSelected()
        {
            int index = _list.SelectedIndex;
            if (index < 0 || index >= _paragraphs.Count) return;
            _text.Text = _editor.GetContentControlText(_paragraphs[index]);
        }

        private void ApplyText()
        {
            int index = _list.SelectedIndex;
            if (index < 0 || index >= _paragraphs.Count) return;
            if (_editor.SetContentControlText(_paragraphs[index], _text.Text))
                _text.Text = _editor.GetContentControlText(_paragraphs[index]);
        }
    }
}
