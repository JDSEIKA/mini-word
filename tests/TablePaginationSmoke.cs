using System;
using System.Collections;
using System.Reflection;
using System.Windows.Forms;
using WordPadClone;
using WordPadClone.Controls;
using WordPadClone.Formats;

internal static class P
{
    [STAThread]
    private static void Main()
    {
        NativeEditorForm form = new NativeEditorForm(new string[0]);
        form.Show();
        try
        {
            NativeDocumentEditor editor = (NativeDocumentEditor)typeof(NativeEditorForm).GetField("_editor",
                BindingFlags.NonPublic | BindingFlags.Instance).GetValue(form);
            DocumentModel document = new DocumentModel();
            Paragraph paragraph = new Paragraph();
            string[][] rows = new string[80][];
            for (int r = 0; r < rows.Length; r++) rows[r] = new string[] { "fila " + (r + 1), "dato" };
            paragraph.TableRows = rows;
            paragraph.RepeatTableHeader = true;
            paragraph.EnsureTableCells();
            document.Paragraphs.Add(paragraph);
            editor.Document = document;
            Application.DoEvents();

            IEnumerable tables = (IEnumerable)typeof(NativeDocumentEditor).GetField("_tables",
                BindingFlags.NonPublic | BindingFlags.Instance).GetValue(editor);
            int count = 0;
            int headerCells = 0;
            foreach (object table in tables)
            {
                count++;
                IEnumerable cells = (IEnumerable)table.GetType().GetField("Cells").GetValue(table);
                foreach (object cell in cells)
                {
                    object row = cell.GetType().GetField("Row").GetValue(cell);
                    if ((int)row == 0) headerCells++;
                }
            }
            if (editor.PageCount < 2) throw new Exception("table did not create a second page");
            if (count < 2) throw new Exception("table did not split into fragments: " + count);
            if (headerCells < count) throw new Exception("header was not repeated");

            Console.WriteLine("TABLE_PAGINATION_SMOKE=PASS");
        }
        finally
        {
            form.Dispose();
        }
    }
}
