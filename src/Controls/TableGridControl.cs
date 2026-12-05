using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace WordPadClone.Controls
{
    internal sealed class TableGridControl : Control
    {
        private const int Columns = 8;
        private const int Rows = 8;
        private int _hoverRow = -1;
        private int _hoverColumn = -1;

        public event Action<int, int> TableSelected;

        public TableGridControl()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint
                | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Size = new Size(184, 214);
            BackColor = OfficeTheme.ControlBack;
            Cursor = Cursors.Hand;
            AccessibleName = "Cuadrícula para insertar tabla";
            AccessibleDescription = "Elija filas y columnas para insertar una tabla";
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            Point cell = CellAt(e.Location);
            if (cell.X != _hoverColumn || cell.Y != _hoverRow)
            {
                _hoverColumn = cell.X;
                _hoverRow = cell.Y;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverColumn = -1;
            _hoverRow = -1;
            Invalidate();
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            Point cell = CellAt(e.Location);
            if (cell.X < 0 || cell.Y < 0 || TableSelected == null) return;
            TableSelected(cell.Y + 1, cell.X + 1);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Enter && _hoverColumn >= 0 && _hoverRow >= 0 && TableSelected != null)
            {
                TableSelected(_hoverRow + 1, _hoverColumn + 1);
                e.Handled = true;
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            e.Graphics.Clear(OfficeTheme.ControlBack);
            int left = 8;
            int top = 26;
            int size = 20;
            for (int r = 0; r < Rows; r++)
            {
                for (int c = 0; c < Columns; c++)
                {
                    bool active = _hoverColumn >= 0 && c <= _hoverColumn && r <= _hoverRow;
                    Rectangle cell = new Rectangle(left + c * (size + 1), top + r * (size + 1), size, size);
                    using (Brush fill = new SolidBrush(active ? OfficeTheme.Accent : Color.FromArgb(235, 235, 235)))
                        e.Graphics.FillRectangle(fill, cell);
                    using (Pen border = new Pen(OfficeTheme.Border))
                        e.Graphics.DrawRectangle(border, cell);
                }
            }
            string label = _hoverColumn >= 0
                ? "Tabla " + (_hoverRow + 1) + " × " + (_hoverColumn + 1)
                : "Insertar tabla";
            using (Font font = new Font("Segoe UI", 9f))
            using (Brush text = new SolidBrush(OfficeTheme.Text))
                e.Graphics.DrawString(label, font, text, 8, 5);
        }

        private Point CellAt(Point point)
        {
            int left = 8;
            int top = 26;
            int size = 21;
            int c = (point.X - left) / size;
            int r = (point.Y - top) / size;
            if (c < 0 || c >= Columns || r < 0 || r >= Rows) return new Point(-1, -1);
            return new Point(c, r);
        }
    }
}
