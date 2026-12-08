using System;
using System.Drawing;
using System.Windows.Forms;
using WordPadClone.Controls;
using WordPadClone.Formats;

namespace WordPadClone.Dialogs
{
    internal sealed class BookmarksDialog : Form
    {
        private readonly NativeDocumentEditor _editor;
        private readonly ListBox _list;
        private readonly TextBox _name;

        public BookmarksDialog(NativeDocumentEditor editor)
        {
            _editor = editor;
            Text = "Marcadores";
            Font = new Font("Segoe UI", 9f);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(500, 330);
            MinimumSize = new Size(400, 260);
            BackColor = Color.White;

            Label title = new Label();
            title.Text = "Marcadores del documento";
            title.Font = new Font("Segoe UI Semibold", 12f);
            title.AutoSize = true;
            title.Location = new Point(14, 12);
            Controls.Add(title);

            _list = new ListBox();
            _list.Location = new Point(14, 44);
            _list.Size = new Size(472, 180);
            _list.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _list.AccessibleName = "Lista de marcadores";
            Controls.Add(_list);

            Label nameLabel = new Label();
            nameLabel.Text = "Nombre:";
            nameLabel.Location = new Point(14, 238);
            nameLabel.AutoSize = true;
            Controls.Add(nameLabel);

            _name = new TextBox();
            _name.Location = new Point(76, 235);
            _name.Width = 190;
            _name.AccessibleName = "Nombre del marcador";
            Controls.Add(_name);

            Button add = new Button();
            add.Text = "Agregar";
            add.Location = new Point(274, 233);
            add.Width = 80;
            add.Click += delegate { AddBookmark(); };
            Controls.Add(add);

            Button go = new Button();
            go.Text = "Ir a";
            go.Location = new Point(360, 233);
            go.Width = 60;
            go.Click += delegate { GoToSelected(); };
            Controls.Add(go);

            Button delete = new Button();
            delete.Text = "Eliminar";
            delete.Location = new Point(426, 233);
            delete.Width = 60;
            delete.Click += delegate { DeleteSelected(); };
            Controls.Add(delete);

            Button close = new Button();
            close.Text = "Cerrar";
            close.DialogResult = DialogResult.OK;
            close.Location = new Point(404, 286);
            close.Width = 82;
            Controls.Add(close);
            AcceptButton = close;
            CancelButton = close;
            RefreshList();
        }

        private void RefreshList()
        {
            _list.Items.Clear();
            if (_editor.Document == null) return;
            for (int i = 0; i < _editor.Document.Bookmarks.Count; i++)
            {
                DocumentBookmark bookmark = _editor.Document.Bookmarks[i];
                if (!string.IsNullOrEmpty(bookmark.Name))
                    _list.Items.Add(bookmark.Name);
            }
        }

        private void AddBookmark()
        {
            string name = _name.Text.Trim();
            if (name.Length == 0)
            {
                MessageBox.Show(this, "Escriba un nombre.", "Marcadores",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!_editor.InsertBookmark(name))
            {
                MessageBox.Show(this, "El nombre ya existe.", "Marcadores",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            _name.Clear();
            RefreshList();
        }

        private void GoToSelected()
        {
            string name = _list.SelectedItem as string;
            if (string.IsNullOrEmpty(name) || _editor.Document == null) return;
            for (int i = 0; i < _editor.Document.Bookmarks.Count; i++)
            {
                if (string.Equals(_editor.Document.Bookmarks[i].Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    _editor.GoToBookmark(_editor.Document.Bookmarks[i]);
                    Close();
                    return;
                }
            }
        }

        private void DeleteSelected()
        {
            string name = _list.SelectedItem as string;
            if (string.IsNullOrEmpty(name)) return;
            if (_editor.DeleteBookmark(name)) RefreshList();
        }
    }
}
