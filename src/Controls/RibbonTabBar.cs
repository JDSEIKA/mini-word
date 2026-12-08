using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace WordPadClone.Controls
{
    /// <summary>Custom tab strip used instead of the native TabControl header.</summary>
    internal sealed class RibbonTabBar : Control
    {
        private const int TabWidth = 94;
        private readonly TabControl _tabs;
        private int _hover = -1;

        public RibbonTabBar(TabControl tabs)
        {
            _tabs = tabs;
            Height = 34;
            BackColor = OfficeTheme.TabBack;
            Font = new Font("Segoe UI", 9.5f);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint
                | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            AccessibleName = "Pestañas de la cinta";
            AccessibleDescription = "Pestañas de las herramientas de Mini Word";
            AccessibleRole = AccessibleRole.PageTabList;
            TabStop = true;
            if (_tabs != null) _tabs.SelectedIndexChanged += delegate { Invalidate(); };
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.None;
            using (Brush background = new SolidBrush(OfficeTheme.TabBack))
                e.Graphics.FillRectangle(background, ClientRectangle);
            if (_tabs == null) return;
            for (int i = 0; i < _tabs.TabPages.Count; i++)
            {
                Rectangle bounds = new Rectangle(4 + i * TabWidth, 0, TabWidth - 2, Height);
                bool selected = i == _tabs.SelectedIndex;
                bool file = i == 0;
                using (Brush fill = new SolidBrush(file && selected ? OfficeTheme.Accent
                    : (selected ? OfficeTheme.RibbonBack : OfficeTheme.TabBack)))
                    e.Graphics.FillRectangle(fill, bounds);
                if (selected && !file)
                {
                    using (Brush accent = new SolidBrush(OfficeTheme.Accent))
                        e.Graphics.FillRectangle(accent, bounds.Left + 12, bounds.Bottom - 3,
                            Math.Max(1, bounds.Width - 24), 3);
                }
                Color text = file && selected ? Color.White : (selected ? OfficeTheme.Text : OfficeTheme.Muted);
                TextRenderer.DrawText(e.Graphics, _tabs.TabPages[i].Text, Font, bounds, text,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = HitTest(e.X);
            if (index != _hover) { _hover = index; Invalidate(); }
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
            int index = HitTest(e.X);
            if (_tabs != null && index >= 0 && index < _tabs.TabPages.Count)
                _tabs.SelectedIndex = index;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (_tabs == null || _tabs.TabPages.Count == 0) return;
            if (e.KeyCode == Keys.Left)
            {
                _tabs.SelectedIndex = Math.Max(0, _tabs.SelectedIndex - 1);
                e.Handled = true;
            }
            else if (e.KeyCode == Keys.Right)
            {
                _tabs.SelectedIndex = Math.Min(_tabs.TabPages.Count - 1, _tabs.SelectedIndex + 1);
                e.Handled = true;
            }
        }

        private int HitTest(int x)
        {
            if (x < 4) return -1;
            int index = (x - 4) / TabWidth;
            return _tabs != null && index < _tabs.TabPages.Count ? index : -1;
        }
    }
}
