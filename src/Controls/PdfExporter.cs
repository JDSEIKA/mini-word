using System;
using System.Drawing.Printing;

namespace WordPadClone.Controls
{
    internal static class PdfExporter
    {
        public static void Export(NativeDocumentEditor editor, string path)
        {
            if (editor == null) throw new ArgumentNullException("editor");
            if (string.IsNullOrEmpty(path)) throw new ArgumentException("Ruta PDF vacía.", "path");
            editor.CommitPendingCellEdit();
            int page = 0;
            int pageCount = Math.Max(1, editor.PageCount);
            using (PrintDocument document = new PrintDocument())
            {
                document.DocumentName = "Mini Word";
                document.PrinterSettings.PrinterName = "Microsoft Print to PDF";
                if (!document.PrinterSettings.IsValid)
                    throw new InvalidOperationException("Microsoft Print to PDF no está disponible.");
                document.PrinterSettings.PrintToFile = true;
                document.PrinterSettings.PrintFileName = path;
                document.PrinterSettings.PrintRange = PrintRange.AllPages;
                document.PrintPage += delegate(object sender, PrintPageEventArgs e)
                {
                    if (page >= pageCount)
                    {
                        e.HasMorePages = false;
                        return;
                    }
                    editor.DrawPageForPrint(e.Graphics, page, e.PageBounds);
                    page++;
                    e.HasMorePages = page < pageCount;
                };
                document.Print();
            }
        }
    }
}
