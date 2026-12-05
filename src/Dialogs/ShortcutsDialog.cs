using System;
using System.Drawing;
using System.Windows.Forms;

namespace WordPadClone.Dialogs
{
    internal sealed class ShortcutsDialog : Form
    {
        public ShortcutsDialog()
        {
            Text = "Atajos de teclado";
            Font = new Font("Segoe UI", 9f);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(720, 560);
            MinimumSize = new Size(560, 400);
            BackColor = Color.White;

            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 46;
            header.BackColor = Color.White;
            Label title = new Label();
            title.Text = "Atajos de teclado de Mini Word";
            title.Font = new Font("Segoe UI Semibold", 14f);
            title.ForeColor = Color.FromArgb(32, 32, 32);
            title.AutoSize = true;
            title.Location = new Point(14, 12);
            header.Controls.Add(title);
            Controls.Add(header);

            ListView list = new ListView();
            list.Dock = DockStyle.Fill;
            list.View = View.Details;
            list.FullRowSelect = true;
            list.MultiSelect = false;
            list.HideSelection = false;
            list.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            list.GridLines = false;
            list.Columns.Add("Atajo", 190);
            list.Columns.Add("Acción", 480);
            list.AccessibleName = "Lista de atajos de teclado";
            list.AccessibleDescription = "Atajos agrupados por categoría";

            AddGroup(list, "Archivo y edición", new string[,]
            {
                { "Ctrl+N", "Nuevo documento" },
                { "Ctrl+O", "Abrir" },
                { "Ctrl+S", "Guardar" },
                { "Ctrl+Shift+S / F12", "Guardar como" },
                { "Ctrl+W", "Cerrar" },
                { "Ctrl+P", "Imprimir" },
                { "Ctrl+Z", "Deshacer" },
                { "Ctrl+Y / Ctrl+Shift+Z", "Rehacer" },
                { "Ctrl+X / Ctrl+C / Ctrl+V", "Cortar, copiar y pegar" },
                { "Ctrl+Shift+V", "Pegar sin formato" },
                { "Ctrl+Alt+V", "Pegado especial" },
                { "Ctrl+A", "Seleccionar todo" },
                { "Ctrl+F", "Buscar" },
                { "Ctrl+H", "Buscar y reemplazar" },
                { "Ctrl+K", "Hipervínculo" },
                { "F7", "Ortografía" },
                { "Ctrl+Backspace / Ctrl+Delete", "Borrar palabra" },
                { "Shift+Enter", "Salto de línea" },
                { "Ctrl+Enter", "Salto de página" }
            });
            AddGroup(list, "Formato de carácter", new string[,]
            {
                { "Ctrl+B / Ctrl+I / Ctrl+U", "Negrita, cursiva y subrayado" },
                { "Ctrl+Shift+> / Ctrl+Shift+<", "Aumentar o disminuir tamaño" },
                { "Ctrl+] / Ctrl+[", "Aumentar o disminuir tamaño en 1 punto" },
                { "Ctrl+Shift+C", "Copiar formato" },
                { "Ctrl+Shift+Space", "Espacio de no separación" }
            });
            AddGroup(list, "Formato de párrafo", new string[,]
            {
                { "Ctrl+E / Ctrl+L / Ctrl+R / Ctrl+J", "Centrar, izquierda, derecha, justificar" },
                { "Ctrl+M / Ctrl+Shift+M", "Aumentar o disminuir sangría" },
                { "Ctrl+1 / Ctrl+5 / Ctrl+2", "Interlineado sencillo, 1,5 o doble" },
                { "Ctrl+Shift+L", "Viñetas" },
                { "Ctrl+Shift+7", "Numeración" },
                { "Ctrl+Shift+N", "Estilo Normal" },
                { "Ctrl+0", "Estilo Normal (compatibilidad con Word)" },
                { "Ctrl+Alt+1 / 2 / 3", "Título 1, 2 o 3" }
            });
            AddGroup(list, "Revisión y navegación", new string[,]
            {
                { "Ctrl+Shift+E", "Control de cambios" },
                { "Ctrl+Alt+M", "Comentarios" },
                { "Ctrl+Shift+Up / Down", "Seleccionar hasta el inicio o fin del párrafo" },
                { "Alt+Shift+Up / Down", "Mover el párrafo" },
                { "F9", "Actualizar campos e índice" },
                { "F11 / Shift+F11", "Campo siguiente o anterior" },
                { "F5 / Ctrl+G", "Ir a página" },
                { "Shift+F10", "Menú contextual de la tabla" }
            });
            AddGroup(list, "Zoom", new string[,]
            {
                { "Ctrl++ / Ctrl+-", "Acercar o alejar" },
                { "Ctrl+Alt+0", "Restablecer zoom al 100 %" },
                { "Ctrl+rueda", "Zoom con la rueda" }
            });
            Controls.Add(list);
            list.BringToFront();

            Panel bottom = new Panel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 48;
            bottom.BackColor = Color.White;

            Label note = new Label();
            note.Text = "Ctrl+0 se reserva para el estilo Normal, como en Word.";
            note.ForeColor = Color.FromArgb(100, 100, 100);
            note.AutoSize = true;
            note.Location = new Point(14, 16);
            bottom.Controls.Add(note);

            Button close = new Button();
            close.Text = "Cerrar";
            close.DialogResult = DialogResult.OK;
            close.Location = new Point(624, 12);
            close.Width = 82;
            bottom.Controls.Add(close);
            Controls.Add(bottom);
            AcceptButton = close;
            CancelButton = close;
        }

        private static void AddGroup(ListView list, string name, string[,] rows)
        {
            ListViewGroup group = new ListViewGroup(name, HorizontalAlignment.Left);
            list.Groups.Add(group);
            for (int i = 0; i < rows.GetLength(0); i++)
            {
                ListViewItem item = new ListViewItem(rows[i, 0], group);
                item.SubItems.Add(rows[i, 1]);
                list.Items.Add(item);
            }
        }
    }
}
