using System;
using System.IO;
using WordPadClone.Formats;

internal static class P
{
    private static void Main()
    {
        Directory.CreateDirectory("tmp-regression");
        DocumentModel model = new DocumentModel();
        Paragraph paragraph = new Paragraph();
        paragraph.Inlines.Add(new TextInline("Contenido protegido", new RunFormat("Arial", 22)));
        model.Paragraphs.Add(paragraph);
        string path = Path.Combine("tmp-regression", "password-docx.docx");
        if (File.Exists(path)) File.Delete(path);
        DocumentFormats.SaveDocxEncrypted(path, model, "clave-segura");
        if (!EncryptedDocx.IsEncrypted(path)) throw new Exception("DOCX no cifrado");
        DocumentModel read = DocumentFormats.ReadModelEncrypted(path, "clave-segura");
        if (((TextInline)read.Paragraphs[0].Inlines[0]).Text != "Contenido protegido")
            throw new Exception("texto cifrado");
        bool rejected = false;
        try { DocumentFormats.ReadModelEncrypted(path, "incorrecta"); }
        catch (System.Security.Cryptography.CryptographicException) { rejected = true; }
        if (!rejected) throw new Exception("contraseña incorrecta aceptada");
        string standardPath = Path.Combine("tmp-regression", "password-standard.docx");
        string plainPath = Path.Combine("tmp-regression", "password-plain.docx");
        DocumentFormats.SaveDocx(plainPath, model);
        byte[] plainZip = File.ReadAllBytes(plainPath);
        if (File.Exists(standardPath)) File.Delete(standardPath);
        EncryptedDocx.EncryptStandard(standardPath, plainZip, "clave-segura");
        byte[] standardZip = EncryptedDocx.Decrypt(standardPath, "clave-segura");
        if (standardZip.Length != plainZip.Length || standardZip[0] != 80 || standardZip[1] != 75)
            throw new Exception("Standard roundtrip");
        bool standardRejected = false;
        try { EncryptedDocx.Decrypt(standardPath, "incorrecta"); }
        catch (System.Security.Cryptography.CryptographicException) { standardRejected = true; }
        if (!standardRejected) throw new Exception("Standard contraseña incorrecta aceptada");
        Console.WriteLine("PASSWORD_DOCX_SMOKE=PASS");
    }
}
