using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using WordPadClone.Formats;

namespace WordPadClone.Controls
{
    internal sealed class StyleGallery : Control
    {
        private static readonly string[] Styles = new string[]
        {
            "Normal", "Título", "Subtítulo", "Título 1", "Título 2", "Título 3"
        };

        private int _hover = -1;
        private string _selected = "Normal";

        public event Action<string> StyleChosen;

        public string SelectedStyle
        {
            get { return _selected; }
            set
            {
                _selected = value ?? "Normal";
                Invalidate();
            }
        }

        public StyleGallery()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint
                | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Size = new Size(390, 64);
            BackColor = OfficeTheme.GroupBack;
            Cursor = Cursors.Hand;
            AccessibleName = "Galería de estilos";
            AccessibleDescription = "Estilos rápidos de párrafo";
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = IndexAt(e.X);
            if (index != _hover)
            {
                _hover = index;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hover = -1;
            Invalidate();
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            int index = IndexAt(e.X);
            if (index < 0 || index >= Styles.Length || StyleChosen == null) return;
            _selected = Styles[index];
            StyleChosen(_selected);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            e.Graphics.Clear(OfficeTheme.GroupBack);
            int tileWidth = Math.Max(54, (Width - 18) / Styles.Length);
            for (int i = 0; i < Styles.Length; i++)
            {
                Rectangle tile = new Rectangle(4 + i * tileWidth, 2, tileWidth - 4, Height - 5);
                bool selected = string.Equals(Styles[i], _selected, StringComparison.OrdinalIgnoreCase);
                using (Brush back = new SolidBrush(i == _hover ? OfficeTheme.Hover : OfficeTheme.ControlBack))
                    e.Graphics.FillRectangle(back, tile);
                using (Pen border = new Pen(selected ? OfficeTheme.Accent : OfficeTheme.Border))
                    e.Graphics.DrawRectangle(border, tile.X, tile.Y, tile.Width - 1, tile.Height - 1);

                string sample = "AaBbCc";
                FontStyle style = Styles[i].StartsWith("Título") ? FontStyle.Bold : FontStyle.Regular;
                float size = Styles[i] == "Título" ? 11f : (Styles[i].StartsWith("Título") ? 9f : 8.5f);
                using (Font sampleFont = new Font("Segoe UI", size, style))
                using (Brush text = new SolidBrush(OfficeTheme.Text))
                    e.Graphics.DrawString(sample, sampleFont, text, tile.X + 4, tile.Y + 5);
                string caption = Styles[i];
                if (caption.Length > 15) caption = caption.Substring(0, 14) + "…";
                using (Font captionFont = new Font("Segoe UI", 7f))
                using (Brush muted = new SolidBrush(OfficeTheme.Muted))
                    e.Graphics.DrawString(caption, captionFont, muted, tile.X + 4, tile.Bottom - 19);
            }
        }

        private int IndexAt(int x)
        {
            if (Styles.Length == 0) return -1;
            int tileWidth = Math.Max(54, (Width - 18) / Styles.Length);
            int index = (x - 4) / tileWidth;
            return index >= 0 && index < Styles.Length ? index : -1;
        }
    }
}
