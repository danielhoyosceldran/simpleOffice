using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;

namespace SimpleDocs.Core.Printing;

/// <summary>Márgenes de página (cm) y opciones de impresión.</summary>
public sealed record PageSetup(
    double MarginLeftCm = 3, double MarginRightCm = 3,
    double MarginTopCm = 2.5, double MarginBottomCm = 2.5,
    bool PageNumbers = true);

/// <summary>
/// Imprime un documento RTF con paginación real usando el control RichEdit de Windows
/// (msftedit.dll, el mismo motor que el editor) sobre un contexto de impresora GDI.
/// Sirve tanto para impresoras como para exportar a PDF con «Microsoft Print to PDF».
/// </summary>
[SupportedOSPlatform("windows")]
public static class RtfPrinter
{
    public const string PdfPrinterName = "Microsoft Print to PDF";

    // ========================= API =========================

    /// <summary>Diálogo de impresión de Windows. Devuelve el contexto de la impresora elegida o null si se cancela.</summary>
    public static IntPtr? ShowPrintDialog(IntPtr owner)
    {
        var pd = new PRINTDLGW
        {
            lStructSize = Marshal.SizeOf<PRINTDLGW>(),
            hwndOwner = owner,
            Flags = PD_RETURNDC | PD_NOSELECTION | PD_NOPAGENUMS | PD_USEDEVMODECOPIESANDCOLLATE,
            nCopies = 1,
        };
        try
        {
            if (!PrintDlgW(ref pd))
            {
                uint err = CommDlgExtendedError();
                if (err == 0) return null; // cancelado
                throw new InvalidOperationException($"No se ha podido abrir el diálogo de impresión (código {err:X}).");
            }
            return pd.hDC;
        }
        finally
        {
            if (pd.hDevMode != IntPtr.Zero) GlobalFree(pd.hDevMode);
            if (pd.hDevNames != IntPtr.Zero) GlobalFree(pd.hDevNames);
        }
    }

    /// <summary>Imprime en el contexto devuelto por <see cref="ShowPrintDialog"/> (y lo libera). Devuelve las páginas.</summary>
    public static Task<int> PrintAsync(IntPtr hdc, string rtf, string jobName, PageSetup? setup = null) =>
        RunSta(() =>
        {
            try { return Print(hdc, rtf, jobName, null, setup ?? new PageSetup()); }
            finally { DeleteDC(hdc); }
        });

    /// <summary>Exporta a PDF en A4 con la impresora «Microsoft Print to PDF» de Windows.</summary>
    public static Task<int> ExportPdfAsync(string rtf, string pdfPath, string jobName, PageSetup? setup = null) =>
        RunSta(() =>
        {
            var hdc = CreatePdfPrinterDc();
            try
            {
                var full = Path.GetFullPath(pdfPath);
                if (File.Exists(full)) File.Delete(full);
                return Print(hdc, rtf, jobName, full, setup ?? new PageSetup());
            }
            finally { DeleteDC(hdc); }
        });

    /// <summary>RichEdit y los diálogos de GDI quieren un hilo STA propio.</summary>
    private static Task<int> RunSta(Func<int> work)
    {
        var tcs = new TaskCompletionSource<int>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try { tcs.SetResult(work()); }
            catch (Exception ex) { tcs.SetException(ex); }
        }) { IsBackground = true, Name = "simpleDocs print" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return tcs.Task;
    }

    // ========================= Impresión =========================

    // Para los tests: páginas calculadas en la primera pasada y páginas impresas de verdad.
    internal static volatile int LastPaginatedPages;
    internal static volatile int LastRenderedPages;

    private static int Print(IntPtr hdc, string rtf, string jobName, string? outputFile, PageSetup setup)
    {
        if (LoadLibraryW("msftedit.dll") == IntPtr.Zero) throw new Win32Exception();
        var hwnd = CreateWindowExW(0, "RICHEDIT50W", "", ES_MULTILINE, 0, 0, 0, 0, HWND_MESSAGE, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
        if (hwnd == IntPtr.Zero) throw new Win32Exception();
        try
        {
            SendMessageW(hwnd, EM_EXLIMITTEXT, IntPtr.Zero, new IntPtr(int.MaxValue));
            // Sin tipografía avanzada RichEdit no justifica el texto.
            SendMessageW(hwnd, EM_SETTYPOGRAPHYOPTIONS, new IntPtr(TO_ADVANCEDTYPOGRAPHY), new IntPtr(TO_ADVANCEDTYPOGRAPHY));
            SetRtf(hwnd, rtf);

            var lenInfo = new GETTEXTLENGTHEX { flags = GTL_PRECISE | GTL_NUMCHARS, codepage = 1200 };
            int length = (int)SendMessageW(hwnd, EM_GETTEXTLENGTHEX, ref lenInfo, IntPtr.Zero);

            // Geometría de la página en twips (1/1440 de pulgada). El origen del DC es el área imprimible.
            int dpiX = GetDeviceCaps(hdc, LOGPIXELSX), dpiY = GetDeviceCaps(hdc, LOGPIXELSY);
            int physW = GetDeviceCaps(hdc, PHYSICALWIDTH), physH = GetDeviceCaps(hdc, PHYSICALHEIGHT);
            int offX = GetDeviceCaps(hdc, PHYSICALOFFSETX), offY = GetDeviceCaps(hdc, PHYSICALOFFSETY);
            if (dpiX <= 0 || dpiY <= 0 || physW <= 0 || physH <= 0) throw new InvalidOperationException("La impresora no ha devuelto el tamaño de página.");
            int Tw(int px, int dpi) => (int)((long)px * 1440 / dpi);
            static int CmTw(double cm) => (int)Math.Round(cm / 2.54 * 1440);
            int pageW = Tw(physW, dpiX), pageH = Tw(physH, dpiY), ox = Tw(offX, dpiX), oy = Tw(offY, dpiY);

            var fr = new FORMATRANGE
            {
                hdc = hdc,
                hdcTarget = hdc,
                rcPage = new RECT(-ox, -oy, pageW - ox, pageH - oy),
                rc = new RECT(CmTw(setup.MarginLeftCm) - ox, CmTw(setup.MarginTopCm) - oy,
                              pageW - CmTw(setup.MarginRightCm) - ox, pageH - CmTw(setup.MarginBottomCm) - oy),
            };

            // EM_FORMATRANGE sobrescribe rc.bottom con la altura usada: hay que restaurarlo en cada página.
            var area = fr.rc;

            // Primera pasada: contar páginas (para «Página N de M»).
            var breaks = PageBreaksBefore(hwnd, length);
            var starts = Paginate(hwnd, ref fr, area, length, breaks);

            var di = new DOCINFOW { cbSize = Marshal.SizeOf<DOCINFOW>(), lpszDocName = jobName, lpszOutput = outputFile };
            if (StartDocW(hdc, ref di) <= 0)
            {
                int err = Marshal.GetLastWin32Error();
                if (err == ERROR_CANCELLED) throw new OperationCanceledException();
                throw new Win32Exception(err, "No se ha podido iniciar la impresión.");
            }
            try
            {
                // Cada página empieza donde de verdad acabó la anterior, así nunca se pierde texto
                // aunque la primera pasada calculase otra cosa.
                int pos = 0, page = 0, total = starts.Count;
                do
                {
                    if (StartPage(hdc) <= 0) throw new Win32Exception(Marshal.GetLastWin32Error());
                    int next = length;
                    if (length > 0)
                    {
                        fr.chrg = new CHARRANGE { cpMin = pos, cpMax = NextBreak(breaks, pos) };
                        fr.rc = area;
                        next = (int)SendMessageW(hwnd, EM_FORMATRANGE, new IntPtr(1), ref fr);
                    }
                    page++;
                    total = Math.Max(total, page);
                    if (setup.PageNumbers)
                        DrawFooter(hdc, $"Página {page} de {total}",
                            physW / 2 - offX, physH - offY - (int)(setup.MarginBottomCm / 2.54 * dpiY / 2), dpiY);
                    if (EndPage(hdc) <= 0) throw new Win32Exception(Marshal.GetLastWin32Error());
                    if (next <= pos) break; // no cabe nada más (no debería pasar)
                    pos = next;
                } while (pos < length && page < 100_000);
                LastPaginatedPages = starts.Count;
                LastRenderedPages = page;
                if (EndDoc(hdc) <= 0) throw new Win32Exception(Marshal.GetLastWin32Error(), "No se ha podido terminar la impresión.");
            }
            catch
            {
                AbortDoc(hdc);
                throw;
            }
            finally
            {
                SendMessageW(hwnd, EM_FORMATRANGE, IntPtr.Zero, IntPtr.Zero); // libera la caché de formato
            }
            return LastRenderedPages;
        }
        finally
        {
            DestroyWindow(hwnd);
        }
    }

    /// <summary>Posición de inicio de cada página.</summary>
    private static List<int> Paginate(IntPtr hwnd, ref FORMATRANGE fr, RECT area, int length, List<int> breaks)
    {
        var starts = new List<int> { 0 };
        int pos = 0;
        while (pos < length)
        {
            fr.chrg = new CHARRANGE { cpMin = pos, cpMax = NextBreak(breaks, pos) };
            fr.rc = area;
            int next = (int)SendMessageW(hwnd, EM_FORMATRANGE, IntPtr.Zero, ref fr);
            if (next <= pos || next >= length) break;
            pos = next;
            starts.Add(pos);
            if (starts.Count > 100_000) break;
        }
        SendMessageW(hwnd, EM_FORMATRANGE, IntPtr.Zero, IntPtr.Zero);
        return starts;
    }

    /// <summary>Fin del bloque que empieza en <paramref name="pos"/>: el siguiente párrafo con «salto de página antes», o -1.</summary>
    private static int NextBreak(List<int> breaks, int pos)
    {
        foreach (var b in breaks) if (b > pos) return b;
        return -1;
    }

    /// <summary>
    /// Inicio de los párrafos con «salto de página antes». EM_FORMATRANGE solo respeta el carácter
    /// de salto de página, así que estos párrafos se tratan cortando la página justo antes.
    /// </summary>
    private static List<int> PageBreaksBefore(IntPtr hwnd, int length)
    {
        var result = new List<int>();
        if (length <= 0) return result;
        var buffer = Marshal.AllocHGlobal((length + 1) * 2);
        var pf = Marshal.AllocHGlobal(PARAFORMAT2_SIZE);
        try
        {
            var gt = new GETTEXTEX { cb = (uint)((length + 1) * 2), flags = 0 /* sin convertir \r */, codepage = 1200 };
            int n = (int)SendMessageW(hwnd, EM_GETTEXTEX, ref gt, buffer);
            var text = Marshal.PtrToStringUni(buffer, Math.Max(0, Math.Min(n, length))) ?? "";
            for (int start = 0; start < text.Length;)
            {
                if (start > 0)
                {
                    SendMessageW(hwnd, EM_SETSEL, new IntPtr(start), new IntPtr(start));
                    for (int i = 0; i < PARAFORMAT2_SIZE; i += 4) Marshal.WriteInt32(pf, i, 0);
                    Marshal.WriteInt32(pf, 0, PARAFORMAT2_SIZE);
                    Marshal.WriteInt32(pf, 4, unchecked((int)PFM_PAGEBREAKBEFORE));
                    SendMessageW(hwnd, EM_GETPARAFORMAT, IntPtr.Zero, pf);
                    if ((Marshal.ReadInt16(pf, 10) & PFE_PAGEBREAKBEFORE) != 0) result.Add(start);
                }
                int end = text.IndexOf('\r', start);
                if (end < 0) break;
                start = end + 1;
            }
        }
        finally
        {
            Marshal.FreeHGlobal(buffer);
            Marshal.FreeHGlobal(pf);
        }
        return result;
    }

    private static void SetRtf(IntPtr hwnd, string rtf)
    {
        // El RTF es ASCII (lo no ASCII va como \uN o \'xx): se pasa como bytes terminados en cero.
        var bytes = Encoding.Latin1.GetBytes(rtf + "\0");
        var st = new SETTEXTEX { flags = ST_DEFAULT, codepage = CP_ACP };
        var handle = GCHandle.Alloc(bytes, GCHandleType.Pinned);
        try { SendMessageW(hwnd, EM_SETTEXTEX, ref st, handle.AddrOfPinnedObject()); }
        finally { handle.Free(); }
    }

    private static void DrawFooter(IntPtr hdc, string text, int x, int y, int dpiY)
    {
        var font = CreateFontW(-(int)Math.Round(9.0 * dpiY / 72), 0, 0, 0, 400, 0, 0, 0, DEFAULT_CHARSET, 0, 0, 0, 0, "Calibri");
        var old = SelectObject(hdc, font);
        SetTextAlign(hdc, TA_CENTER | TA_BASELINE);
        SetBkMode(hdc, TRANSPARENT);
        SetTextColor(hdc, 0x00808080);
        TextOutW(hdc, x, y, text, text.Length);
        SelectObject(hdc, old);
        DeleteObject(font);
    }

    /// <summary>Contexto de «Microsoft Print to PDF» con papel A4 vertical.</summary>
    private static IntPtr CreatePdfPrinterDc()
    {
        if (!OpenPrinterW(PdfPrinterName, out var printer, IntPtr.Zero))
            throw new InvalidOperationException(
                "No se encuentra la impresora «Microsoft Print to PDF». Puedes activarla en " +
                "«Activar o desactivar las características de Windows».");
        IntPtr devMode = IntPtr.Zero;
        try
        {
            int size = DocumentPropertiesW(IntPtr.Zero, printer, PdfPrinterName, IntPtr.Zero, IntPtr.Zero, 0);
            if (size > 0)
            {
                devMode = Marshal.AllocHGlobal(size);
                if (DocumentPropertiesW(IntPtr.Zero, printer, PdfPrinterName, devMode, IntPtr.Zero, DM_OUT_BUFFER) == IDOK)
                {
                    // DEVMODEW: dmFields en el byte 72, dmOrientation en el 76 y dmPaperSize en el 78.
                    Marshal.WriteInt32(devMode, 72, Marshal.ReadInt32(devMode, 72) | DM_ORIENTATION | DM_PAPERSIZE);
                    Marshal.WriteInt16(devMode, 76, DMORIENT_PORTRAIT);
                    Marshal.WriteInt16(devMode, 78, DMPAPER_A4);
                    DocumentPropertiesW(IntPtr.Zero, printer, PdfPrinterName, devMode, devMode, DM_IN_BUFFER | DM_OUT_BUFFER);
                }
                else
                {
                    Marshal.FreeHGlobal(devMode);
                    devMode = IntPtr.Zero;
                }
            }
            var hdc = CreateDCW("WINSPOOL", PdfPrinterName, null, devMode);
            if (hdc == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "No se ha podido preparar la impresora PDF.");
            return hdc;
        }
        finally
        {
            if (devMode != IntPtr.Zero) Marshal.FreeHGlobal(devMode);
            ClosePrinter(printer);
        }
    }

    // ========================= Win32 =========================

    private const uint WM_USER = 0x0400;
    private const uint EM_EXLIMITTEXT = WM_USER + 53;
    private const uint EM_FORMATRANGE = WM_USER + 57;
    private const uint EM_GETTEXTLENGTHEX = WM_USER + 95;
    private const uint EM_SETTEXTEX = WM_USER + 97;
    private const uint EM_GETTEXTEX = WM_USER + 94;
    private const uint EM_GETPARAFORMAT = WM_USER + 61;
    private const uint EM_SETSEL = 0x00B1;
    private const uint PFM_PAGEBREAKBEFORE = 0x00080000;
    private const short PFE_PAGEBREAKBEFORE = 0x0008; // PFM_ >> 16
    private const int PARAFORMAT2_SIZE = 188;
    private const uint EM_SETTYPOGRAPHYOPTIONS = WM_USER + 202;
    private const int TO_ADVANCEDTYPOGRAPHY = 1;
    private const uint ST_DEFAULT = 0, CP_ACP = 0;
    private const uint GTL_PRECISE = 2, GTL_NUMCHARS = 8;
    private const uint ES_MULTILINE = 0x4;
    private static readonly IntPtr HWND_MESSAGE = new(-3);
    private const int LOGPIXELSX = 88, LOGPIXELSY = 90, PHYSICALWIDTH = 110, PHYSICALHEIGHT = 111, PHYSICALOFFSETX = 112, PHYSICALOFFSETY = 113;
    private const uint TA_CENTER = 6, TA_BASELINE = 24;
    private const int TRANSPARENT = 1;
    private const uint DEFAULT_CHARSET = 1;
    private const int ERROR_CANCELLED = 1223;
    private const int DM_OUT_BUFFER = 2, DM_IN_BUFFER = 8, IDOK = 1;
    private const int DM_ORIENTATION = 0x1, DM_PAPERSIZE = 0x2;
    private const short DMORIENT_PORTRAIT = 1, DMPAPER_A4 = 9;
    private const uint PD_NOSELECTION = 0x4, PD_NOPAGENUMS = 0x8, PD_RETURNDC = 0x100, PD_USEDEVMODECOPIESANDCOLLATE = 0x40000;

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT
    {
        public int Left, Top, Right, Bottom;
        public RECT(int l, int t, int r, int b) { Left = l; Top = t; Right = r; Bottom = b; }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct CHARRANGE { public int cpMin, cpMax; }

    [StructLayout(LayoutKind.Sequential)]
    private struct FORMATRANGE
    {
        public IntPtr hdc, hdcTarget;
        public RECT rc, rcPage;
        public CHARRANGE chrg;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct SETTEXTEX { public uint flags, codepage; }

    [StructLayout(LayoutKind.Sequential)]
    private struct GETTEXTLENGTHEX { public uint flags, codepage; }

    [StructLayout(LayoutKind.Sequential)]
    private struct GETTEXTEX
    {
        public uint cb, flags, codepage;
        public IntPtr lpDefaultChar, lpUsedDefChar;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct DOCINFOW
    {
        public int cbSize;
        public string lpszDocName;
        public string? lpszOutput;
        public string? lpszDatatype;
        public int fwType;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct PRINTDLGW
    {
        public int lStructSize;
        public IntPtr hwndOwner, hDevMode, hDevNames, hDC;
        public uint Flags;
        public ushort nFromPage, nToPage, nMinPage, nMaxPage, nCopies;
        public IntPtr hInstance, lCustData, lpfnPrintHook, lpfnSetupHook, lpPrintTemplateName, lpSetupTemplateName, hPrintTemplate, hSetupTemplate;
    }

    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)] private static extern IntPtr LoadLibraryW(string name);
    [DllImport("kernel32.dll")] private static extern IntPtr GlobalFree(IntPtr h);
    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateWindowExW(uint exStyle, string cls, string name, uint style, int x, int y, int w, int h, IntPtr parent, IntPtr menu, IntPtr inst, IntPtr param);
    [DllImport("user32.dll")] private static extern bool DestroyWindow(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern IntPtr SendMessageW(IntPtr hwnd, uint msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] private static extern IntPtr SendMessageW(IntPtr hwnd, uint msg, IntPtr w, ref FORMATRANGE l);
    [DllImport("user32.dll")] private static extern IntPtr SendMessageW(IntPtr hwnd, uint msg, ref SETTEXTEX w, IntPtr l);
    [DllImport("user32.dll")] private static extern IntPtr SendMessageW(IntPtr hwnd, uint msg, ref GETTEXTLENGTHEX w, IntPtr l);
    [DllImport("user32.dll")] private static extern IntPtr SendMessageW(IntPtr hwnd, uint msg, ref GETTEXTEX w, IntPtr l);
    [DllImport("gdi32.dll")] private static extern int GetDeviceCaps(IntPtr hdc, int index);
    [DllImport("gdi32.dll", SetLastError = true, CharSet = CharSet.Unicode)] private static extern int StartDocW(IntPtr hdc, ref DOCINFOW di);
    [DllImport("gdi32.dll", SetLastError = true)] private static extern int StartPage(IntPtr hdc);
    [DllImport("gdi32.dll", SetLastError = true)] private static extern int EndPage(IntPtr hdc);
    [DllImport("gdi32.dll", SetLastError = true)] private static extern int EndDoc(IntPtr hdc);
    [DllImport("gdi32.dll")] private static extern int AbortDoc(IntPtr hdc);
    [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr hdc);
    [DllImport("gdi32.dll", SetLastError = true, CharSet = CharSet.Unicode)] private static extern IntPtr CreateDCW(string driver, string device, string? output, IntPtr devMode);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateFontW(int h, int w, int esc, int orient, int weight, uint italic, uint underline, uint strike, uint charset, uint outPrec, uint clipPrec, uint quality, uint pitch, string face);
    [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr obj);
    [DllImport("gdi32.dll")] private static extern uint SetTextAlign(IntPtr hdc, uint align);
    [DllImport("gdi32.dll")] private static extern int SetBkMode(IntPtr hdc, int mode);
    [DllImport("gdi32.dll")] private static extern uint SetTextColor(IntPtr hdc, uint color);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern bool TextOutW(IntPtr hdc, int x, int y, string text, int len);
    [DllImport("comdlg32.dll", CharSet = CharSet.Unicode)] private static extern bool PrintDlgW(ref PRINTDLGW pd);
    [DllImport("comdlg32.dll")] private static extern uint CommDlgExtendedError();
    [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Unicode)] private static extern bool OpenPrinterW(string name, out IntPtr printer, IntPtr defaults);
    [DllImport("winspool.drv")] private static extern bool ClosePrinter(IntPtr printer);
    [DllImport("winspool.drv", CharSet = CharSet.Unicode)]
    private static extern int DocumentPropertiesW(IntPtr hwnd, IntPtr printer, string device, IntPtr devModeOut, IntPtr devModeIn, int mode);
}
