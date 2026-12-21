using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace SimpleDocs.Core;

public enum ImageFormat { Png, Jpeg, Gif, Bmp, Tiff, Emf, Wmf }

/// <summary>Imagen en línea con el texto: el archivo tal cual y su tamaño en la página (pt).</summary>
public sealed record InlineImage(byte[] Data, ImageFormat Format, double WidthPt, double HeightPt)
{
    /// <summary>
    /// Crea la imagen a partir de los bytes de un archivo. Sin tamaño (o con un tamaño no válido) se usa el
    /// natural a 96 ppp. En ambos casos se limita al ancho útil de la página conservando la proporción.
    /// Devuelve null si el formato no se reconoce.
    /// </summary>
    public static InlineImage? FromBytes(byte[] data, double widthPt = 0, double heightPt = 0)
    {
        if (Images.Detect(data) is not { } format) return null;
        if (!(widthPt > 0 && heightPt > 0 && double.IsFinite(widthPt) && double.IsFinite(heightPt)))
        {
            if (Images.TryGetPixelSize(data, out var w, out var h)) { widthPt = w * 0.75; heightPt = h * 0.75; }
            else { widthPt = 144; heightPt = 144; }
        }
        return new InlineImage(data, format, widthPt, heightPt).FitTo(TextDocument.ContentWidthPt);
    }

    /// <summary>La misma imagen reducida (nunca ampliada) para no pasar de <paramref name="maxWidthPt"/>.</summary>
    public InlineImage FitTo(double maxWidthPt) =>
        WidthPt <= maxWidthPt ? this : this with { WidthPt = maxWidthPt, HeightPt = HeightPt * maxWidthPt / WidthPt };

    /// <summary>La misma imagen con otro ancho, conservando la proporción.</summary>
    public InlineImage WithWidth(double widthPt) =>
        this with { WidthPt = widthPt, HeightPt = WidthPt > 0 ? HeightPt * widthPt / WidthPt : HeightPt };
}

/// <summary>Utilidades de formatos de imagen (sin depender de Windows).</summary>
public static class Images
{
    public static ImageFormat? Detect(ReadOnlySpan<byte> d)
    {
        if (d.Length >= 8 && d[..8].SequenceEqual(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A })) return ImageFormat.Png;
        if (d.Length >= 3 && d[0] == 0xFF && d[1] == 0xD8 && d[2] == 0xFF) return ImageFormat.Jpeg;
        if (d.Length >= 6 && d[0] == 'G' && d[1] == 'I' && d[2] == 'F' && d[3] == '8') return ImageFormat.Gif;
        if (d.Length >= 26 && d[0] == 'B' && d[1] == 'M') return ImageFormat.Bmp;
        if (d.Length >= 4 && ((d[0] == 'I' && d[1] == 'I' && d[2] == 42 && d[3] == 0) || (d[0] == 'M' && d[1] == 'M' && d[2] == 0 && d[3] == 42))) return ImageFormat.Tiff;
        if (d.Length >= 44 && BinaryPrimitives.ReadUInt32LittleEndian(d) == 1 && d[40] == ' ' && d[41] == 'E' && d[42] == 'M' && d[43] == 'F') return ImageFormat.Emf;
        if (d.Length >= 4 && BinaryPrimitives.ReadUInt32LittleEndian(d) == 0x9AC6CDD7) return ImageFormat.Wmf;   // metarchivo «placeable»
        if (d.Length >= 18 && (d[0] is 1 or 2) && d[1] == 0 && d[2] == 9 && d[3] == 0) return ImageFormat.Wmf; // metarchivo sin cabecera
        return null;
    }

    public static string Extension(ImageFormat f) => f switch
    {
        ImageFormat.Png => "png",
        ImageFormat.Jpeg => "jpeg",
        ImageFormat.Gif => "gif",
        ImageFormat.Bmp => "bmp",
        ImageFormat.Tiff => "tiff",
        ImageFormat.Emf => "emf",
        _ => "wmf",
    };

    public static string ContentType(ImageFormat f) => f switch
    {
        ImageFormat.Png => "image/png",
        ImageFormat.Jpeg => "image/jpeg",
        ImageFormat.Gif => "image/gif",
        ImageFormat.Bmp => "image/bmp",
        ImageFormat.Tiff => "image/tiff",
        ImageFormat.Emf => "image/x-emf",
        _ => "image/x-wmf",
    };

    /// <summary>Tamaño en píxeles de PNG, JPEG, GIF y BMP.</summary>
    public static bool TryGetPixelSize(ReadOnlySpan<byte> d, out int width, out int height)
    {
        width = height = 0;
        switch (Detect(d))
        {
            case ImageFormat.Png when d.Length >= 24:
                width = BinaryPrimitives.ReadInt32BigEndian(d[16..]);
                height = BinaryPrimitives.ReadInt32BigEndian(d[20..]);
                break;
            case ImageFormat.Gif when d.Length >= 10:
                width = BinaryPrimitives.ReadUInt16LittleEndian(d[6..]);
                height = BinaryPrimitives.ReadUInt16LittleEndian(d[8..]);
                break;
            case ImageFormat.Bmp:
                width = BinaryPrimitives.ReadInt32LittleEndian(d[18..]);
                height = Math.Abs(BinaryPrimitives.ReadInt32LittleEndian(d[22..]));
                break;
            case ImageFormat.Jpeg:
                int i = 2;
                while (i + 9 < d.Length)
                {
                    if (d[i] != 0xFF) { i++; continue; }
                    byte marker = d[i + 1];
                    if (marker == 0xFF) { i++; continue; }
                    if (marker is 0xD8 or 0x01 || marker is >= 0xD0 and <= 0xD7) { i += 2; continue; }
                    int len = BinaryPrimitives.ReadUInt16BigEndian(d[(i + 2)..]);
                    // SOF0..SOF15, salvo DHT (C4), JPG (C8) y DAC (CC).
                    if (marker is >= 0xC0 and <= 0xCF and not (0xC4 or 0xC8 or 0xCC))
                    {
                        height = BinaryPrimitives.ReadUInt16BigEndian(d[(i + 5)..]);
                        width = BinaryPrimitives.ReadUInt16BigEndian(d[(i + 7)..]);
                        break;
                    }
                    i += 2 + len;
                }
                break;
        }
        return width > 0 && height > 0;
    }
}

/// <summary>
/// Imágenes en RTF (grupos <c>{\pict …}</c>). El editor guarda así las imágenes: se leen del RTF que produce
/// y se insertan con un fragmento RTF. El tamaño en la página va en <c>\picwgoal</c>/<c>\pichgoal</c> (twips).
/// </summary>
public static class RtfPictures
{
    /// <summary>
    /// Imágenes del RTF en orden de aparición (una por objeto del texto). Las copias alternativas de
    /// <c>\nonshppict</c> se saltan. Un elemento es null si su formato no se reconoce.
    /// </summary>
    public static List<InlineImage?> Extract(string rtf)
    {
        var result = new List<InlineImage?>();
        var skip = new Stack<bool>();   // por grupo abierto: ¿está dentro de \nonshppict?
        bool skipping = false;
        int i = 0;
        while (i < rtf.Length)
        {
            char c = rtf[i];
            if (c == '{') { skip.Push(skipping); i++; }
            else if (c == '}') { skipping = skip.Count > 0 && skip.Pop(); i++; }
            else if (c == '\\')
            {
                var (word, _, _, next) = ReadControl(rtf, i);
                if (word == "nonshppict") skipping = true;
                else if (word == "pict")
                {
                    var image = ReadPicture(rtf, ref next);
                    if (!skipping) result.Add(image);
                    // ReadPicture consume también la llave que cierra el grupo de la imagen.
                    skipping = skip.Count > 0 && skip.Pop();
                }
                i = next;
            }
            else i++;
        }
        return result;
    }

    /// <summary>Fragmento RTF que inserta la imagen. Null si el editor no admite su formato (GIF, TIFF).</summary>
    public static string? Build(InlineImage image)
    {
        int tw = Math.Max(1, (int)Math.Round(image.WidthPt * 20));
        int th = Math.Max(1, (int)Math.Round(image.HeightPt * 20));
        var data = image.Data.AsSpan();
        string header;
        switch (image.Format)
        {
            case ImageFormat.Png: header = @"\pngblip"; break;
            case ImageFormat.Jpeg: header = @"\jpegblip"; break;
            case ImageFormat.Emf: header = @"\emfblip"; break;
            case ImageFormat.Wmf:
                // Los metarchivos indican su tamaño en centésimas de milímetro y no llevan la cabecera «placeable».
                if (data.Length >= 22 && BinaryPrimitives.ReadUInt32LittleEndian(data) == 0x9AC6CDD7) data = data[22..];
                header = FormattableString.Invariant($@"\wmetafile8\picw{tw * 127 / 72}\pich{th * 127 / 72}");
                break;
            case ImageFormat.Bmp when data.Length > 26:
                // \dibitmap0: el mapa de bits sin la cabecera de archivo de 14 bytes.
                int w = BinaryPrimitives.ReadInt32LittleEndian(data[18..]);
                int h = Math.Abs(BinaryPrimitives.ReadInt32LittleEndian(data[22..]));
                data = data[14..];
                header = FormattableString.Invariant($@"\dibitmap0\picw{w}\pich{h}");
                break;
            default: return null;
        }
        var sb = new StringBuilder(data.Length * 2 + 128);
        sb.Append(@"{\rtf1{\pict").Append(header)
          .Append(CultureInfo.InvariantCulture, $@"\picwgoal{tw}\pichgoal{th}").Append('\n');
        const string hex = "0123456789abcdef";
        for (int k = 0; k < data.Length; k++)
        {
            sb.Append(hex[data[k] >> 4]).Append(hex[data[k] & 15]);
            if (k % 64 == 63) sb.Append('\n');
        }
        sb.Append("}}");
        return sb.ToString();
    }

    /// <summary>Lee una palabra de control a partir de <paramref name="i"/> (que apunta a la barra).</summary>
    private static (string word, int? arg, bool isSymbol, int next) ReadControl(string s, int i)
    {
        int j = i + 1;
        if (j >= s.Length) return ("", null, true, j);
        if (!char.IsAsciiLetter(s[j]))
        {
            // Símbolo de control: \*, \', \\, \{...
            if (s[j] == '\'' && j + 2 < s.Length) return ("'", null, true, j + 3);
            return (s[j].ToString(), null, true, j + 1);
        }
        int start = j;
        while (j < s.Length && char.IsAsciiLetter(s[j])) j++;
        var word = s[start..j];
        int? arg = null;
        int numStart = j;
        if (j < s.Length && (s[j] == '-' || char.IsAsciiDigit(s[j])))
        {
            j++;
            while (j < s.Length && char.IsAsciiDigit(s[j])) j++;
            if (int.TryParse(s.AsSpan(numStart, j - numStart), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var n)) arg = n;
        }
        if (j < s.Length && s[j] == ' ') j++;   // el espacio delimitador forma parte de la palabra de control
        return (word, arg, false, j);
    }

    /// <summary>Lee el resto de un grupo <c>{\pict …}</c> hasta su llave de cierre (incluida).</summary>
    private static InlineImage? ReadPicture(string s, ref int i)
    {
        ImageFormat? format = null;
        bool dib = false;
        int goalW = 0, goalH = 0, picW = 0, picH = 0, scaleX = 100, scaleY = 100;
        var data = new List<byte>();
        int depth = 0, nibble = -1;
        while (i < s.Length)
        {
            char c = s[i];
            if (c == '{') { depth++; i++; continue; }
            if (c == '}')
            {
                i++;
                if (depth-- == 0) break;
                continue;
            }
            if (c == '\\')
            {
                var (word, arg, _, next) = ReadControl(s, i);
                i = next;
                if (depth > 0) continue;   // grupos internos (\*\picprop, \bliptag…): no son datos
                switch (word)
                {
                    case "pngblip": format = ImageFormat.Png; break;
                    case "jpegblip": format = ImageFormat.Jpeg; break;
                    case "emfblip": format = ImageFormat.Emf; break;
                    case "wmetafile": format = ImageFormat.Wmf; break;
                    case "dibitmap": format = ImageFormat.Bmp; dib = true; break;
                    case "picwgoal": goalW = arg ?? 0; break;
                    case "pichgoal": goalH = arg ?? 0; break;
                    case "picw": picW = arg ?? 0; break;
                    case "pich": picH = arg ?? 0; break;
                    case "picscalex": scaleX = arg is > 0 ? arg.Value : 100; break;
                    case "picscaley": scaleY = arg is > 0 ? arg.Value : 100; break;
                    case "bin" when arg is > 0:
                        for (int k = 0; k < arg && i < s.Length; k++) data.Add((byte)s[i++]);
                        break;
                }
                continue;
            }
            if (depth == 0 && char.IsAsciiHexDigit(c))
            {
                int v = char.IsAsciiDigit(c) ? c - '0' : (c | 0x20) - 'a' + 10;
                if (nibble < 0) nibble = v;
                else { data.Add((byte)(nibble << 4 | v)); nibble = -1; }
            }
            i++;
        }
        if (format is null || data.Count == 0) return null;

        var bytes = data.ToArray();
        if (dib) bytes = DibToBmp(bytes);
        // El tamaño en la página: \picwgoal/\pichgoal (twips) por la escala; si falta, \picw/\pich como píxeles.
        double w = goalW > 0 ? goalW / 20.0 : picW * 0.75;
        double h = goalH > 0 ? goalH / 20.0 : picH * 0.75;
        w = Math.Round(w * scaleX / 100.0, 2);
        h = Math.Round(h * scaleY / 100.0, 2);
        if (!(w > 0 && h > 0)) return InlineImage.FromBytes(bytes);
        return new InlineImage(bytes, format.Value, w, h);
    }

    /// <summary>Añade la cabecera de archivo BMP a un DIB (BITMAPINFOHEADER + paleta + píxeles).</summary>
    private static byte[] DibToBmp(byte[] dib)
    {
        if (dib.Length < 40) return dib;
        int headerSize = BinaryPrimitives.ReadInt32LittleEndian(dib);
        int bitCount = BinaryPrimitives.ReadUInt16LittleEndian(dib.AsSpan(14));
        int compression = BinaryPrimitives.ReadInt32LittleEndian(dib.AsSpan(16));
        int colorsUsed = BinaryPrimitives.ReadInt32LittleEndian(dib.AsSpan(32));
        int palette = bitCount <= 8 ? (colorsUsed > 0 ? colorsUsed : 1 << bitCount) * 4 : 0;
        if (compression == 3 && headerSize == 40) palette = 12;   // BI_BITFIELDS: tres máscaras tras la cabecera
        var bmp = new byte[14 + dib.Length];
        bmp[0] = (byte)'B'; bmp[1] = (byte)'M';
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(2), bmp.Length);
        BinaryPrimitives.WriteInt32LittleEndian(bmp.AsSpan(10), 14 + headerSize + palette);
        dib.CopyTo(bmp, 14);
        return bmp;
    }
}
