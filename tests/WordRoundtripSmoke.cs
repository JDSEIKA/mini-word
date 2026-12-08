using System;
using System.Collections.Generic;
using System.IO;
using WordPadClone.Formats;

internal static class P
{
    private static void Main()
    {
        string dir = Path.Combine("tmp-word", "roundtrip");
        if (!Directory.Exists(dir))
        {
            Console.WriteLine("WORD_ROUNDTRIP=SKIP");
            return;
        }
        string[] files = Directory.GetFiles(dir, "*.docx");
        if (files.Length == 0)
        {
            Console.WriteLine("WORD_ROUNDTRIP=SKIP");
            return;
        }
        Directory.CreateDirectory("tmp-regression");
        int ok = 0;
        foreach (string path in files)
        {
            DocumentModel model = DocxFormat.Read(path);
            if (model.Paragraphs.Count == 0) throw new Exception("Word DOCX sin párrafos: " + path);
            System.Text.StringBuilder text = new System.Text.StringBuilder();
            for (int p = 0; p < model.Paragraphs.Count; p++)
                for (int i = 0; i < model.Paragraphs[p].Inlines.Count; i++)
                {
                    TextInline run = model.Paragraphs[p].Inlines[i] as TextInline;
                    if (run != null) text.Append(run.Text);
                }
            bool hasTable = false;
            for (int p = 0; p < model.Paragraphs.Count; p++)
                if (model.Paragraphs[p].TableRows != null && model.Paragraphs[p].TableRows.Length > 0)
                    hasTable = true;
            if (text.Length == 0 && !hasTable)
                Console.WriteLine("WORD_ROUNDTRIP_EMPTY=" + System.IO.Path.GetFileName(path));
            string output = Path.Combine("tmp-regression", "word-read-" + Path.GetFileName(path));
            DocumentFormats.SaveDocx(output, model);
            if (!File.Exists(output)) throw new Exception("No se pudo reserializar: " + path);
            ok++;
        }
        Console.WriteLine("WORD_ROUNDTRIP_FILES=" + ok);
        Console.WriteLine("WORD_ROUNDTRIP=PASS");
    }
}
