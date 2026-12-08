using System;
using System.Collections.Generic;
using System.IO;
using Packaging = DocumentFormat.OpenXml.Packaging;
using Validation = DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml;

internal static class P
{
    private static int Main(string[] args)
    {
        bool generated = args != null && args.Length > 0
            && string.Equals(args[0], "--generated", StringComparison.OrdinalIgnoreCase);
        List<string> paths = new List<string>();
        if (generated)
        {
            string dir = args.Length > 1 ? args[1] : "tmp-regression/sdk";
            if (Directory.Exists(dir))
                foreach (string file in Directory.GetFiles(dir, "*.docx"))
                    if (Path.GetFileName(file).IndexOf("strict", StringComparison.OrdinalIgnoreCase) < 0)
                        paths.Add(file);
        }
        else
        {
            paths.AddRange(Directory.GetFiles("test-assets", "*.docx", SearchOption.AllDirectories));
        }

        int files = 0;
        int errors = 0;
        foreach (string path in paths)
        {
            files++;
            try
            {
                using (Packaging.WordprocessingDocument document = Packaging.WordprocessingDocument.Open(path, false))
                {
                    Validation.OpenXmlValidator validator =
                        new Validation.OpenXmlValidator(FileFormatVersions.Office2010);
                    foreach (Validation.ValidationErrorInfo error in validator.Validate(document))
                    {
                        errors++;
                        if (errors <= 20)
                            Console.WriteLine(Path.GetFileName(path) + ": " + error.Description
                                + " @ " + error.Path.XPath);
                    }
                }
            }
            catch (Exception ex)
            {
                errors++;
                if (errors <= 20)
                    Console.WriteLine(Path.GetFileName(path) + ": LOAD " + ex.Message);
            }
        }
        Console.WriteLine("OPENXML_SDK_FILES=" + files);
        Console.WriteLine("OPENXML_SDK_ERRORS=" + errors);
        Console.WriteLine("OPENXML_SDK_AUDIT=" + (errors == 0 ? "PASS" : "WARN"));
        return generated && errors > 0 ? 1 : 0;
    }
}
