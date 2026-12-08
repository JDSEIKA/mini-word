using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Text;
using WordPadClone.Formats;

namespace WordPadClone.Controls
{
    internal static class PdfExporter
    {
        public static void Export(NativeDocumentEditor editor, string path)
        {
            if (editor == null) throw new ArgumentNullException("editor");
            if (string.IsNullOrEmpty(path)) throw new ArgumentException("Ruta PDF vacía.", "path");
            editor.CommitPendingCellEdit();
            DocumentModel model = editor.Document;
            int pageCount = Math.Max(1, editor.PageCount);
            int pageWidth = Math.Max(100, model.PageWidthTwips * 150 / 1440);
            int pageHeight = Math.Max(100, model.PageHeightTwips * 150 / 1440);
            List<byte[]> images = new List<byte[]>();
            for (int i = 0; i < pageCount; i++)
            {
                using (Bitmap bitmap = new Bitmap(pageWidth, pageHeight))
                {
                    using (Graphics graphics = Graphics.FromImage(bitmap))
                    {
                        graphics.Clear(Color.White);
                        editor.DrawPageForPrint(graphics, i, new RectangleF(0, 0, pageWidth, pageHeight));
                    }
                    using (MemoryStream image = new MemoryStream())
                    {
                        EncoderParameters parameters = new EncoderParameters(1);
                        parameters.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 85L);
                        ImageCodecInfo codec = FindJpegCodec();
                        if (codec == null) bitmap.Save(image, ImageFormat.Jpeg);
                        else bitmap.Save(image, codec, parameters);
                        images.Add(image.ToArray());
                    }
                }
            }

            using (FileStream output = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                List<long> offsets = new List<long>();
                WriteAscii(output, "%PDF-1.4\n");
                output.Write(new byte[] { 0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A }, 0, 6);
                WriteObject(output, offsets, "<< /Type /Catalog /Pages 2 0 R >>");
                StringBuilder kids = new StringBuilder();
                for (int i = 0; i < pageCount; i++)
                    kids.Append(3 + i * 3).Append(" 0 R ");
                WriteObject(output, offsets,
                    "<< /Type /Pages /Kids [" + kids.ToString().Trim() + "] /Count " + pageCount + " >>");
                for (int i = 0; i < pageCount; i++)
                {
                    int pageId = 3 + i * 3;
                    int imageId = pageId + 1;
                    int contentId = pageId + 2;
                    WriteObject(output, offsets,
                        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + pageWidth + " " + pageHeight
                        + "] /Resources << /XObject << /Im0 " + imageId + " 0 R >> >> /Contents "
                        + contentId + " 0 R >>");
                    offsets.Add(output.Position);
                    WriteAscii(output, imageId + " 0 obj\n<< /Type /XObject /Subtype /Image /Width "
                        + pageWidth + " /Height " + pageHeight
                        + " /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length "
                        + images[i].Length + " >>\nstream\n");
                    output.Write(images[i], 0, images[i].Length);
                    WriteAscii(output, "\nendstream\nendobj\n");
                    string content = "q\n" + pageWidth + " 0 0 " + pageHeight + " 0 0 cm\n/Im0 Do\nQ\n";
                    WriteObject(output, offsets,
                        "<< /Length " + Encoding.ASCII.GetByteCount(content) + " >>\nstream\n" + content + "endstream");
                }
                long xref = output.Position;
                WriteAscii(output, "xref\n0 " + (offsets.Count + 1) + "\n0000000000 65535 f \n");
                for (int i = 0; i < offsets.Count; i++)
                    WriteAscii(output, offsets[i].ToString("0000000000") + " 00000 n \n");
                WriteAscii(output, "trailer\n<< /Size " + (offsets.Count + 1) + " /Root 1 0 R >>\nstartxref\n"
                    + xref + "\n%%EOF\n");
            }
        }

        private static ImageCodecInfo FindJpegCodec()
        {
            ImageCodecInfo[] codecs = ImageCodecInfo.GetImageEncoders();
            for (int i = 0; i < codecs.Length; i++)
                if (codecs[i].FormatID == ImageFormat.Jpeg.Guid) return codecs[i];
            return null;
        }

        private static void WriteObject(Stream output, List<long> offsets, string body)
        {
            offsets.Add(output.Position);
            WriteAscii(output, (offsets.Count) + " 0 obj\n" + body + "\nendobj\n");
        }

        private static void WriteAscii(Stream output, string value)
        {
            byte[] bytes = Encoding.ASCII.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
        }
    }
}
