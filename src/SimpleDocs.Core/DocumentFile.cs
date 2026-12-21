using SimpleOffice.Localization;
using System.Text;
using System.Text.Unicode;
using SimpleDocs.Core.Formats;

namespace SimpleDocs.Core;

public enum DocFormat { Docx, Odt, Doc, Rtf, Txt }

/// <summary>Punto de entrada para abrir y guardar documentos según su extensión/contenido.</summary>
public static class DocumentFile
{
    static DocumentFile() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static readonly string[] OpenExtensions = [".docx", ".odt", ".doc", ".rtf", ".txt"];

    public static DocFormat FormatFromPath(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".docx" => DocFormat.Docx,
        ".odt" => DocFormat.Odt,
        ".doc" => DocFormat.Doc,
        ".rtf" => DocFormat.Rtf,
        ".txt" or ".text" or ".md" or ".log" => DocFormat.Txt,
        var ext => throw new NotSupportedException(Loc.T("Common.UnsupportedFormat", ext)),
    };

    /// <summary>Formato real según el contenido (un .doc puede ser RTF, un .docx puede ser .doc...).</summary>
    public static DocFormat DetectFormat(string path)
    {
        var declared = FormatFromPath(path);
        Span<byte> head = stackalloc byte[8];
        int n;
        using (var fs = File.OpenRead(path)) n = fs.Read(head);
        head = head[..n];
        if (n >= 5 && Encoding.ASCII.GetString(head[..5]) == "{\\rtf") return DocFormat.Rtf;
        if (n >= 8 && head.SequenceEqual(new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 })) return DocFormat.Doc;
        if (n >= 4 && head[0] == 'P' && head[1] == 'K')
        {
            if (declared is DocFormat.Docx or DocFormat.Odt) return declared;
            // Zip con otra extensión: miramos si es OpenDocument.
            using var zip = System.IO.Compression.ZipFile.OpenRead(path);
            return zip.GetEntry("mimetype") is not null ? DocFormat.Odt : DocFormat.Docx;
        }
        return declared is DocFormat.Docx or DocFormat.Odt or DocFormat.Doc ? DocFormat.Txt : declared;
    }

    /// <summary>Abre un documento (salvo RTF, que la interfaz carga directamente).</summary>
    public static TextDocument Read(string path, DocFormat format)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        return format switch
        {
            DocFormat.Docx => DocxFormat.Read(fs),
            DocFormat.Odt => OdtFormat.Read(fs),
            DocFormat.Doc => DocBinaryFormat.Read(fs),
            DocFormat.Txt => TextDocument.FromPlainText(ReadText(fs)),
            _ => throw new NotSupportedException("RTF se abre desde el editor."),
        };
    }

    /// <summary>Guarda en el formato indicado (de forma atómica: primero a un temporal).</summary>
    public static void Write(TextDocument doc, string path, DocFormat format)
    {
        var temp = path + ".tmp";
        using (var fs = new FileStream(temp, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
        {
            switch (format)
            {
                case DocFormat.Docx: DocxFormat.Write(doc, fs); break;
                case DocFormat.Odt: OdtFormat.Write(doc, fs); break;
                case DocFormat.Txt:
                    using (var w = new StreamWriter(fs, new UTF8Encoding(false), leaveOpen: true))
                        w.Write(doc.PlainText.Replace("\n", "\r\n"));
                    break;
                default: throw new NotSupportedException($"No se puede guardar como {format}.");
            }
        }
        File.Move(temp, path, overwrite: true);
    }

    public static void WriteText(string text, string path, Encoding encoding)
    {
        var temp = path + ".tmp";
        File.WriteAllText(temp, text, encoding);
        File.Move(temp, path, overwrite: true);
    }

    /// <summary>Lee texto detectando BOM / UTF-8 / Windows-1252.</summary>
    public static string ReadText(Stream stream)
    {
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        var bytes = ms.ToArray();
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE) return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF) return Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
        return Utf8.IsValid(bytes) ? Encoding.UTF8.GetString(bytes) : Encoding.GetEncoding(1252).GetString(bytes);
    }
}
