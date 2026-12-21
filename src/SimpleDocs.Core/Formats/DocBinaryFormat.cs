using System.Buffers.Binary;
using System.Text;

namespace SimpleDocs.Core.Formats;

/// <summary>
/// Importador de Word 97-2003 (.doc). El formato binario es muy complejo, así que se importa
/// solo el texto (párrafos, tabuladores y saltos), que es lo que importa para seguir trabajando.
/// Se guarda después como .docx u .odt.
/// </summary>
public static class DocBinaryFormat
{
    static DocBinaryFormat() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static TextDocument Read(Stream stream)
    {
        var cfb = new CompoundFile(stream);
        var word = cfb.ReadStream("WordDocument") ?? throw new InvalidDataException("No es un documento de Word 97-2003.");
        if (word.Length < 0x200) throw new InvalidDataException("Documento de Word dañado.");

        ushort ident = BinaryPrimitives.ReadUInt16LittleEndian(word);
        if (ident != 0xA5EC) throw new InvalidDataException("No es un documento de Word 97-2003 (versión no soportada).");
        ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(word.AsSpan(0x0A));
        if ((flags & 0x0100) != 0) throw new InvalidDataException("El documento está protegido con contraseña.");
        bool table1 = (flags & 0x0200) != 0;
        var table = cfb.ReadStream(table1 ? "1Table" : "0Table") ?? throw new InvalidDataException("Falta la tabla del documento.");

        // FIB: base (32 bytes) + csw + fibRgW + cslw + fibRgLw + cbRgFcLcb + fibRgFcLcb
        int pos = 32;
        int csw = BinaryPrimitives.ReadUInt16LittleEndian(word.AsSpan(pos));
        pos += 2 + csw * 2;
        int cslw = BinaryPrimitives.ReadUInt16LittleEndian(word.AsSpan(pos));
        int rgLw = pos + 2;
        pos = rgLw + cslw * 4;
        int ccpText = BinaryPrimitives.ReadInt32LittleEndian(word.AsSpan(rgLw + 12));
        int rgFcLcb = pos + 2;
        // fcClx / lcbClx son el par número 33 de FibRgFcLcb97.
        int fcClx = BinaryPrimitives.ReadInt32LittleEndian(word.AsSpan(rgFcLcb + 33 * 8));
        int lcbClx = BinaryPrimitives.ReadInt32LittleEndian(word.AsSpan(rgFcLcb + 33 * 8 + 4));
        if (fcClx < 0 || lcbClx <= 0 || fcClx + lcbClx > table.Length) throw new InvalidDataException("Documento de Word dañado (CLX).");

        var text = ReadPieces(word, table.AsSpan(fcClx, lcbClx), ccpText);
        return BuildDocument(text);
    }

    private static string ReadPieces(byte[] word, ReadOnlySpan<byte> clx, int ccpText)
    {
        int i = 0;
        // Saltar los Prc (0x01) hasta el Pcdt (0x02).
        while (i < clx.Length && clx[i] == 0x01)
        {
            int cb = BinaryPrimitives.ReadInt16LittleEndian(clx[(i + 1)..]);
            i += 3 + cb;
        }
        if (i >= clx.Length || clx[i] != 0x02) throw new InvalidDataException("Documento de Word dañado (tabla de piezas).");
        int lcb = BinaryPrimitives.ReadInt32LittleEndian(clx[(i + 1)..]);
        var plc = clx.Slice(i + 5, Math.Min(lcb, clx.Length - i - 5));
        int n = (plc.Length - 4) / 12;
        var sb = new StringBuilder(Math.Max(16, ccpText));
        var cp1252 = Encoding.GetEncoding(1252);
        for (int k = 0; k < n && sb.Length < ccpText; k++)
        {
            int cpStart = BinaryPrimitives.ReadInt32LittleEndian(plc[(k * 4)..]);
            int cpEnd = BinaryPrimitives.ReadInt32LittleEndian(plc[((k + 1) * 4)..]);
            var pcd = plc[((n + 1) * 4 + k * 8)..];
            uint fcRaw = BinaryPrimitives.ReadUInt32LittleEndian(pcd[2..]);
            bool compressed = (fcRaw & 0x40000000) != 0;
            int fc = (int)(fcRaw & 0x3FFFFFFF);
            int count = Math.Min(cpEnd - cpStart, ccpText - sb.Length);
            if (count <= 0) continue;
            if (compressed)
            {
                int off = fc / 2;
                if (off + count > word.Length) count = Math.Max(0, word.Length - off);
                foreach (var b in word.AsSpan(off, count)) sb.Append(Compressed(b, cp1252));
            }
            else
            {
                if (fc + count * 2 > word.Length) count = Math.Max(0, (word.Length - fc) / 2);
                sb.Append(Encoding.Unicode.GetString(word, fc, count * 2));
            }
        }
        return sb.ToString();
    }

    /// <summary>Texto "comprimido": cp1252 con algunos códigos remapeados por Word.</summary>
    private static char Compressed(byte b, Encoding cp1252) => b switch
    {
        0x82 => '\u201A', 0x83 => '\u0192', 0x84 => '\u201E', 0x85 => '\u2026', 0x86 => '\u2020', 0x87 => '\u2021',
        0x88 => '\u02C6', 0x89 => '\u2030', 0x8A => '\u0160', 0x8B => '\u2039', 0x8C => '\u0152', 0x91 => '\u2018',
        0x92 => '\u2019', 0x93 => '\u201C', 0x94 => '\u201D', 0x95 => '\u2022', 0x96 => '\u2013', 0x97 => '\u2014',
        0x98 => '\u02DC', 0x99 => '\u2122', 0x9A => '\u0161', 0x9B => '\u203A', 0x9C => '\u0153', 0x9F => '\u0178',
        _ => cp1252.GetString([b])[0],
    };

    /// <summary>Convierte el texto de Word (con sus caracteres de control) en párrafos.</summary>
    internal static TextDocument BuildDocument(string text)
    {
        var doc = new TextDocument();
        var sb = new StringBuilder();
        int fieldDepth = 0;
        bool inFieldCode = false;
        var fieldStack = new Stack<bool>();
        bool pendingPageBreak = false;
        bool hadTable = false, hadObject = false;

        void EndParagraph()
        {
            var p = new Paragraph(sb.ToString()) { SpaceAfterPt = 6 };
            if (pendingPageBreak) { p.PageBreakBefore = true; pendingPageBreak = false; }
            doc.Paragraphs.Add(p);
            sb.Clear();
        }

        foreach (var ch in text)
        {
            switch (ch)
            {
                case '\u0013': // inicio de campo: lo que sigue es el código del campo
                    fieldStack.Push(inFieldCode);
                    fieldDepth++;
                    inFieldCode = true;
                    continue;
                case '\u0014': // separador: lo que sigue es el resultado visible
                    inFieldCode = false;
                    continue;
                case '\u0015': // fin de campo
                    if (fieldDepth > 0) { fieldDepth--; inFieldCode = fieldStack.Pop(); }
                    continue;
            }
            if (inFieldCode) continue;
            switch (ch)
            {
                case '\r': EndParagraph(); break;
                case '\u0007': // fin de celda/fila de tabla
                    hadTable = true;
                    sb.Append('\t');
                    break;
                case '\u000B': sb.Append('\n'); break;
                case '\u000C':
                    if (sb.Length > 0) EndParagraph();
                    pendingPageBreak = true;
                    break;
                case '\u001E': sb.Append('\u2011'); break; // guion de no separación
                case '\u001F': break; // guion opcional
                case '\u00A0': sb.Append('\u00A0'); break;
                case '\u0001' or '\u0008':
                    hadObject = true;
                    break;
                case '\t': sb.Append('\t'); break;
                default:
                    if (ch >= ' ') sb.Append(ch);
                    break;
            }
        }
        if (sb.Length > 0) EndParagraph();
        // Las filas de tabla acaban con "\t\t" (fin de celda + fin de fila): limpieza.
        foreach (var p in doc.Paragraphs)
            if (p.Runs.Count == 1 && p.Runs[0].Text.EndsWith('\t'))
                p.Runs[0] = p.Runs[0] with { Text = p.Runs[0].Text.TrimEnd('\t') };
        if (doc.Paragraphs.Count == 0) doc.Paragraphs.Add(new Paragraph());
        if (hadTable) doc.LostFeatures.Add("tablas");
        if (hadObject) doc.LostFeatures.Add("imágenes");
        doc.LostFeatures.Add("formato (.doc antiguo: solo se importa el texto)");
        return doc;
    }
}

/// <summary>Lector mínimo de Compound File Binary (contenedor OLE de los .doc).</summary>
internal sealed class CompoundFile
{
    private const uint EndOfChain = 0xFFFFFFFE;
    private readonly byte[] _data;
    private readonly int _sectorSize;
    private readonly int _miniSectorSize;
    private readonly uint _miniCutoff;
    private readonly List<uint> _fat = new();
    private readonly List<uint> _miniFat = new();
    private readonly List<(string name, int type, uint start, long size)> _entries = new();
    private byte[] _miniStream = [];

    public CompoundFile(Stream stream)
    {
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        _data = ms.ToArray();
        if (_data.Length < 512 || BinaryPrimitives.ReadUInt64LittleEndian(_data) != 0xE11AB1A1E011CFD0)
            throw new InvalidDataException("El archivo no es un documento de Word 97-2003.");

        _sectorSize = 1 << BinaryPrimitives.ReadUInt16LittleEndian(_data.AsSpan(0x1E));
        _miniSectorSize = 1 << BinaryPrimitives.ReadUInt16LittleEndian(_data.AsSpan(0x20));
        uint firstDir = U32(0x30);
        _miniCutoff = U32(0x38);
        uint firstMiniFat = U32(0x3C);
        uint firstDifat = U32(0x44);
        uint numDifat = U32(0x48);

        // DIFAT: 109 entradas en la cabecera y el resto encadenado.
        var fatSectors = new List<uint>();
        for (int i = 0; i < 109; i++)
        {
            uint s = U32(0x4C + i * 4);
            if (s < 0xFFFFFFFA) fatSectors.Add(s);
        }
        uint difat = firstDifat;
        for (uint k = 0; k < numDifat && difat < 0xFFFFFFFA; k++)
        {
            int off = SectorOffset(difat);
            int perSector = _sectorSize / 4 - 1;
            for (int i = 0; i < perSector; i++)
            {
                uint s = U32(off + i * 4);
                if (s < 0xFFFFFFFA) fatSectors.Add(s);
            }
            difat = U32(off + perSector * 4);
        }
        foreach (var s in fatSectors)
        {
            int off = SectorOffset(s);
            for (int i = 0; i < _sectorSize / 4 && off + i * 4 + 4 <= _data.Length; i++) _fat.Add(U32(off + i * 4));
        }

        foreach (var s in Chain(firstMiniFat))
        {
            int off = SectorOffset(s);
            for (int i = 0; i < _sectorSize / 4; i++) _miniFat.Add(U32(off + i * 4));
        }

        var dir = ReadChain(firstDir, long.MaxValue);
        for (int off = 0; off + 128 <= dir.Length; off += 128)
        {
            int nameLen = BinaryPrimitives.ReadUInt16LittleEndian(dir.AsSpan(off + 0x40));
            var name = nameLen >= 2 ? Encoding.Unicode.GetString(dir, off, Math.Min(64, nameLen) - 2) : "";
            int type = dir[off + 0x42];
            uint start = BinaryPrimitives.ReadUInt32LittleEndian(dir.AsSpan(off + 0x74));
            long size = BinaryPrimitives.ReadUInt32LittleEndian(dir.AsSpan(off + 0x78));
            _entries.Add((name, type, start, size));
        }
        var root = _entries.FirstOrDefault(e => e.type == 5);
        if (root.type == 5) _miniStream = ReadChain(root.start, root.size);
    }

    private uint U32(int offset) => BinaryPrimitives.ReadUInt32LittleEndian(_data.AsSpan(offset));
    private int SectorOffset(uint sector) => (int)((sector + 1) * (long)_sectorSize);

    private IEnumerable<uint> Chain(uint start)
    {
        var seen = new HashSet<uint>();
        for (uint s = start; s < 0xFFFFFFFA && s < _fat.Count + 1 && seen.Add(s); s = s < _fat.Count ? _fat[(int)s] : EndOfChain)
            yield return s;
    }

    private byte[] ReadChain(uint start, long size)
    {
        using var ms = new MemoryStream();
        foreach (var s in Chain(start))
        {
            int off = SectorOffset(s);
            if (off >= _data.Length) break;
            ms.Write(_data, off, Math.Min(_sectorSize, _data.Length - off));
            if (ms.Length >= size) break;
        }
        var bytes = ms.ToArray();
        return size < bytes.Length ? bytes[..(int)size] : bytes;
    }

    private byte[] ReadMiniChain(uint start, long size)
    {
        using var ms = new MemoryStream();
        var seen = new HashSet<uint>();
        for (uint s = start; s < 0xFFFFFFFA && s < _miniFat.Count && seen.Add(s); s = _miniFat[(int)s])
        {
            int off = (int)(s * _miniSectorSize);
            if (off >= _miniStream.Length) break;
            ms.Write(_miniStream, off, Math.Min(_miniSectorSize, _miniStream.Length - off));
            if (ms.Length >= size) break;
        }
        var bytes = ms.ToArray();
        return size < bytes.Length ? bytes[..(int)size] : bytes;
    }

    public byte[]? ReadStream(string name)
    {
        var e = _entries.FirstOrDefault(x => x.type == 2 && x.name.Equals(name, StringComparison.OrdinalIgnoreCase));
        if (e.type != 2) return null;
        return e.size < _miniCutoff ? ReadMiniChain(e.start, e.size) : ReadChain(e.start, e.size);
    }
}
