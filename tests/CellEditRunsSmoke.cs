using System;
using System.Collections;
using System.Drawing;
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
            Type formType = typeof(NativeEditorForm);
            NativeDocumentEditor editor = (NativeDocumentEditor)formType.GetField("_editor",
                BindingFlags.NonPublic | BindingFlags.Instance).GetValue(form);
            DocumentModel document = new DocumentModel();
            Paragraph paragraph = new Paragraph();
            paragraph.TableRows = new string[][] { new string[] { "abc def" } };
            paragraph.EnsureTableCells();
            TableCell cell = paragraph.TableCells[0][0];
            cell.Runs.Clear();
            RunFormat red = new RunFormat("Calibri", 22);
            red.ForeColor = Color.Red;
            cell.Runs.Add(new TableCellRun("abc", red));
            cell.Runs.Add(new TableCellRun(" def", new RunFormat("Calibri", 22)));
            cell.SyncFromRuns();
            document.Paragraphs.Add(paragraph);
            editor.Document = document;
            Application.DoEvents();

            object layoutCell = null;
            IEnumerable tables = (IEnumerable)typeof(NativeDocumentEditor).GetField("_tables",
                BindingFlags.NonPublic | BindingFlags.Instance).GetValue(editor);
            foreach (object table in tables)
            {
                IEnumerable cells = (IEnumerable)table.GetType().GetField("Cells").GetValue(table);
                foreach (object candidate in cells) { layoutCell = candidate; break; }
                if (layoutCell != null) break;
            }
            MethodInfo start = typeof(NativeDocumentEditor).GetMethod("StartCellEditor",
                BindingFlags.NonPublic | BindingFlags.Instance, Type.DefaultBinder,
                new Type[] { layoutCell.GetType() }, null);
            start.Invoke(editor, new object[] { layoutCell });
            RichTextBox box = (RichTextBox)typeof(NativeDocumentEditor).GetField("_cellEditor",
                BindingFlags.NonPublic | BindingFlags.Instance).GetValue(editor);
            box.SelectionStart = 3;
            box.SelectedText = "X";
            Application.DoEvents();

            if (cell.Text != "abcX def") throw new Exception("cell text edit failed: " + cell.Text);
            if (cell.Runs.Count != 3) throw new Exception("cell runs flattened: " + cell.Runs.Count);
            if (!cell.Runs[0].Format.ForeColor.HasValue || cell.Runs[0].Format.ForeColor.Value != Color.Red)
                throw new Exception("cell color lost");
            if (cell.Runs[2].Format.ForeColor.HasValue)
                throw new Exception("suffix formatting changed");

            box.Text = string.Empty;
            Application.DoEvents();
            if (cell.Text.Length != 0) throw new Exception("cell did not empty: " + cell.Text);

            Console.WriteLine("CELL_EDIT_RUNS_SMOKE=PASS");
        }
        finally
        {
            form.Dispose();
        }
    }
}
