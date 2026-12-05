using System;
using System.Drawing;
using System.IO;
using WordPadClone.Formats;

internal static class P
{
    private static void Main(string[] args)
    {
        string dir = args.Length > 0 ? args[0] : Path.GetTempPath();
        Directory.CreateDirectory(dir);
        DocumentModel model = new DocumentModel();
        model.PageWidthTwips = 11906;
        model.PageHeightTwips = 16838;
        model.MarginLeftTwips = 1417;
        model.MarginRightTwips = 1417;
        model.MarginTopTwips = 1417;
        model.MarginBottomTwips = 1417;

        Paragraph title = new Paragraph();
        title.StyleName = "Título 1";
        RunFormat titleFormat = new RunFormat("Calibri", 32);
        titleFormat.Bold = true;
        title.Inlines.Add(new TextInline("Documento de validación", titleFormat));
        model.Paragraphs.Add(title);

        Paragraph paragraph = new Paragraph();
        RunFormat body = new RunFormat("Calibri", 22);
        paragraph.Inlines.Add(new TextInline("Texto normal con ", body));
        RunFormat red = new RunFormat("Calibri", 22);
        red.ForeColor = Color.Red;
        paragraph.Inlines.Add(new TextInline("color", red));
        paragraph.Inlines.Add(new TextInline(" y una tabla.", body));
        model.Paragraphs.Add(paragraph);

        Paragraph tableParagraph = new Paragraph();
        tableParagraph.TableRows = new string[][]
        {
            new string[] { "Encabezado A", "Encabezado B" },
            new string[] { "Celda 1", "Celda 2" }
        };
        tableParagraph.RepeatTableHeader = true;
        tableParagraph.TableRowHeightsTwips = new int[] { 500, 0 };
        tableParagraph.EnsureTableCells();
        tableParagraph.TableCells[0][0].Shading = Color.FromArgb(220, 235, 250);
        model.Paragraphs.Add(tableParagraph);

        DocumentFormats.SaveDocx(Path.Combine(dir, "libreoffice-sample.docx"), model);
        DocumentFormats.SaveOdt(Path.Combine(dir, "libreoffice-sample.odt"), model);
        Console.WriteLine("LIBREOFFICE_SAMPLE=CREATED");
    }
}
