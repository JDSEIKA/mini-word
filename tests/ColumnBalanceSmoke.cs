using System;
using System.Collections;
using System.Reflection;
using System.Windows.Forms;
using WordPadClone.Controls;
using WordPadClone.Formats;

internal static class P
{
    [STAThread]
    private static void Main()
    {
        NativeDocumentEditor editor = new NativeDocumentEditor();
        Form form = new Form();
        form.Size = new System.Drawing.Size(1000, 800);
        editor.Dock = DockStyle.Fill;
        form.Controls.Add(editor);
        form.Show();
        try
        {
            DocumentModel doc = new DocumentModel();
            doc.PageWidthTwips = 12240;
            doc.PageHeightTwips = 15840;
            DocumentSection section = new DocumentSection();
            section.StartParagraph = 0;
            section.PageWidthTwips = doc.PageWidthTwips;
            section.PageHeightTwips = doc.PageHeightTwips;
            section.MarginLeftTwips = 1701;
            section.MarginRightTwips = 1701;
            section.MarginTopTwips = 1417;
            section.MarginBottomTwips = 1417;
            section.ColumnCount = 2;
            section.ColumnSpacingTwips = 720;
            section.BreakType = SectionBreakType.Continuous;
            doc.Sections.Add(section);
            for (int i = 0; i < 8; i++)
            {
                Paragraph p = new Paragraph();
                p.SectionIndex = 0;
                p.Inlines.Add(new TextInline("Párrafo de prueba " + i, new RunFormat("Arial", 22)));
                doc.Paragraphs.Add(p);
            }
            editor.Document = doc;
            Application.DoEvents();
            IList pages = (IList)typeof(NativeDocumentEditor).GetField("_pages",
                BindingFlags.NonPublic | BindingFlags.Instance).GetValue(editor);
            if (pages.Count == 0) throw new Exception("no pages");
            object page = pages[0];
            IList lines = (IList)page.GetType().GetField("Lines").GetValue(page);
            float left = Convert.ToSingle(page.GetType().GetField("FullBodyLeft").GetValue(page));
            float width = Convert.ToSingle(page.GetType().GetField("ColumnWidth").GetValue(page));
            int first = 0;
            int second = 0;
            float firstBottom = 0f;
            float secondBottom = 0f;
            for (int i = 0; i < lines.Count; i++)
            {
                object line = lines[i];
                float x = Convert.ToSingle(line.GetType().GetField("X").GetValue(line));
                float y = Convert.ToSingle(line.GetType().GetField("Y").GetValue(line));
                float h = Convert.ToSingle(line.GetType().GetField("Height").GetValue(line));
                if (x < left + width * 0.75f) { first++; firstBottom = Math.Max(firstBottom, y + h); }
                else { second++; secondBottom = Math.Max(secondBottom, y + h); }
            }
            if (first == 0 || second == 0) throw new Exception("columns not balanced: " + first + "/" + second);
            float diff = Math.Abs(firstBottom - secondBottom);
            if (diff > 80f) throw new Exception("column heights differ: " + diff);
            Console.WriteLine("COLUMN_BALANCE_SMOKE=PASS");
        }
        finally
        {
            form.Dispose();
        }
    }
}
