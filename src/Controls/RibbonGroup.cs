using System;
using System.Drawing;
using System.Windows.Forms;

namespace WordPadClone.Controls
{
    /// <summary>A Word-style ribbon group: a strip of commands with a caption.</summary>
    internal sealed class RibbonGroup : TableLayoutPanel
    {
        public readonly ToolStrip Strip;
        private readonly Label _caption;

        public RibbonGroup(string caption)
        {
            BackColor = OfficeTheme.GroupBack;
            Margin = new Padding(0, 0, 0, 0);
            Padding = new Padding(5, 2, 5, 0);
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            ColumnCount = 1;
            RowCount = 2;
            RowStyles.Add(new RowStyle(SizeType.Absolute, 80f));
            RowStyles.Add(new RowStyle(SizeType.Absolute, 18f));

            Strip = new ToolStrip();
            Strip.GripStyle = ToolStripGripStyle.Hidden;
            Strip.Dock = DockStyle.Fill;
            Strip.AutoSize = true;
            Strip.CanOverflow = false;
            Strip.Padding = new Padding(0);
            Strip.Margin = new Padding(0);
            Strip.ImageScalingSize = new Size(32, 32);
            Strip.BackColor = OfficeTheme.GroupBack;
            Strip.ForeColor = OfficeTheme.Text;
            Strip.Renderer = new RibbonRenderer();
            Strip.LayoutStyle = ToolStripLayoutStyle.Flow;
            Controls.Add(Strip, 0, 0);

            _caption = new Label();
            _caption.Text = caption ?? string.Empty;
            _caption.Dock = DockStyle.Fill;
            _caption.TextAlign = ContentAlignment.MiddleCenter;
            _caption.Font = new Font("Segoe UI", 7.5f);
            _caption.ForeColor = OfficeTheme.Muted;
            _caption.BackColor = OfficeTheme.GroupBack;
            _caption.AutoEllipsis = true;
            Controls.Add(_caption, 0, 1);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (Pen pen = new Pen(OfficeTheme.Border))
            {
                e.Graphics.DrawLine(pen, Width - 1, 5, Width - 1, Height - 7);
            }
        }
    }

    internal sealed class RibbonRenderer : ToolStripProfessionalRenderer
    {
        public RibbonRenderer()
            : base(new RibbonColorTable())
        {
            RoundedEdges = false;
        }

        protected override void OnRenderToolStripBackground(ToolStripRenderEventArgs e)
        {
            using (Brush brush = new SolidBrush(OfficeTheme.GroupBack))
                e.Graphics.FillRectangle(brush, e.AffectedBounds);
        }

        protected override void OnRenderToolStripBorder(ToolStripRenderEventArgs e)
        {
        }

        protected override void OnRenderButtonBackground(ToolStripItemRenderEventArgs e)
        {
            ToolStripItem item = e.Item;
            bool checkedItem = item is ToolStripButton && ((ToolStripButton)item).Checked;
            if (item == null || !item.Selected && !item.Pressed && !checkedItem) return;
            Rectangle bounds = new Rectangle(1, 1, Math.Max(1, item.Width - 2), Math.Max(1, item.Height - 2));
            using (Brush brush = new SolidBrush(item.Pressed ? OfficeTheme.Pressed : OfficeTheme.Hover))
                e.Graphics.FillRectangle(brush, bounds);
            using (Pen pen = new Pen(checkedItem ? OfficeTheme.Accent : OfficeTheme.Border))
                e.Graphics.DrawRectangle(pen, bounds);
        }

        protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e)
        {
            Color color = !e.Item.Enabled ? Color.FromArgb(120, 120, 120) : OfficeTheme.Text;
            TextRenderer.DrawText(e.Graphics, e.Text, e.TextFont, e.TextRectangle, color,
                e.TextFormat | TextFormatFlags.NoPrefix);
        }

        protected override void OnRenderMenuItemBackground(ToolStripItemRenderEventArgs e)
        {
            if (!e.Item.Selected) return;
            Rectangle bounds = new Rectangle(2, 1, Math.Max(1, e.Item.Width - 4), Math.Max(1, e.Item.Height - 2));
            using (Brush brush = new SolidBrush(OfficeTheme.Hover))
                e.Graphics.FillRectangle(brush, bounds);
        }

        protected override void OnRenderArrow(ToolStripArrowRenderEventArgs e)
        {
            Point center = new Point(e.ArrowRectangle.Left + e.ArrowRectangle.Width / 2,
                e.ArrowRectangle.Top + e.ArrowRectangle.Height / 2);
            Point[] points = new Point[]
            {
                new Point(center.X - 3, center.Y - 2),
                new Point(center.X + 3, center.Y - 2),
                new Point(center.X, center.Y + 2)
            };
            using (Brush brush = new SolidBrush(e.Item.Enabled ? OfficeTheme.Text : OfficeTheme.Muted))
                e.Graphics.FillPolygon(brush, points);
        }

        protected override void OnRenderSeparator(ToolStripSeparatorRenderEventArgs e)
        {
            using (Pen pen = new Pen(OfficeTheme.Border))
            {
                if (e.Vertical)
                    e.Graphics.DrawLine(pen, e.Item.Width / 2, 4, e.Item.Width / 2, e.Item.Height - 4);
                else
                    e.Graphics.DrawLine(pen, 4, e.Item.Height / 2, e.Item.Width - 4, e.Item.Height / 2);
            }
        }
    }

    internal sealed class RibbonColorTable : ProfessionalColorTable
    {
        public override Color ToolStripGradientBegin { get { return OfficeTheme.GroupBack; } }
        public override Color ToolStripGradientMiddle { get { return OfficeTheme.GroupBack; } }
        public override Color ToolStripGradientEnd { get { return OfficeTheme.GroupBack; } }
        public override Color ToolStripDropDownBackground { get { return OfficeTheme.ControlBack; } }
        public override Color ImageMarginGradientBegin { get { return OfficeTheme.ControlBack; } }
        public override Color ImageMarginGradientMiddle { get { return OfficeTheme.ControlBack; } }
        public override Color ImageMarginGradientEnd { get { return OfficeTheme.ControlBack; } }
        public override Color ButtonSelectedHighlight { get { return OfficeTheme.Hover; } }
        public override Color ButtonSelectedBorder { get { return OfficeTheme.Border; } }
        public override Color ButtonPressedHighlight { get { return OfficeTheme.Pressed; } }
        public override Color ButtonPressedBorder { get { return OfficeTheme.Accent; } }
        public override Color ButtonCheckedGradientBegin { get { return OfficeTheme.Hover; } }
        public override Color ButtonCheckedGradientMiddle { get { return OfficeTheme.Hover; } }
        public override Color ButtonCheckedGradientEnd { get { return OfficeTheme.Hover; } }
        public override Color ButtonCheckedHighlight { get { return OfficeTheme.Hover; } }
        public override Color ButtonCheckedHighlightBorder { get { return OfficeTheme.Accent; } }
        public override Color MenuItemSelected { get { return OfficeTheme.Hover; } }
        public override Color MenuBorder { get { return OfficeTheme.Border; } }
        public override Color MenuItemBorder { get { return OfficeTheme.Border; } }
        public override Color StatusStripGradientBegin { get { return OfficeTheme.TabBack; } }
        public override Color StatusStripGradientEnd { get { return OfficeTheme.TabBack; } }
    }
}
