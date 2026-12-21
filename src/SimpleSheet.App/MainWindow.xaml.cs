using System.Runtime.InteropServices;
using System.Text;
using Microsoft.UI.Input;
using Microsoft.UI.Windowing;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Input;
using SimpleSheet.Core;
using SimpleSheet.IO;
using Windows.ApplicationModel.DataTransfer;
using Windows.Graphics;
using Windows.Storage;
using Windows.Storage.Pickers;
using Windows.System;
using Windows.UI.Core;
using WinRT.Interop;

namespace SimpleSheet.App;

public sealed partial class MainWindow : Window
{
    private SpreadsheetDocument _doc = SpreadsheetDocument.CreateNew();
    private readonly UndoStack _undo = new();
    private bool _forceClose;
    private bool _busy;
    private bool _syncingFormulaBox;
    private bool _formulaBoxDirty;

    public MainWindow(string? initialPath)
    {
        InitializeComponent();

        ExtendsContentIntoTitleBar = true;
        SetTitleBar(AppTitleBar);
        AppWindow.SetIcon(Path.Combine(AppContext.BaseDirectory, "Assets", "simpleSheet.ico"));
        ResizeToDpi(1280, 820);
        if (AppWindow.Presenter is OverlappedPresenter op) op.PreferredMinimumWidth = 640;
        AppWindow.Closing += AppWindow_Closing;

        SheetGrid.SelectionChanged += (_, _) => OnSelectionChanged();
        SheetGrid.EditTextChanged += (_, text) => SetFormulaBox(text);
        SheetGrid.CellsEdited += (_, edits) => ApplyEdits(edits);
        SheetGrid.KeyDown += SheetGrid_KeyDown;
        _undo.Changed += (_, _) =>
        {
            UndoButton.IsEnabled = _undo.CanUndo;
            RedoButton.IsEnabled = _undo.CanRedo;
        };

        SetDocument(_doc);
        if (initialPath is not null)
            Root.Loaded += async (_, _) => await OpenPathAsync(initialPath);
        else
            Root.Loaded += (_, _) => SheetGrid.FocusGrid();
    }

    // ================= Documento =================

    private Sheet CurrentSheet => SheetGrid.Sheet ?? _doc.Workbook.Sheets[0];
    private int CurrentSheetIndex => Math.Max(0, _doc.Workbook.Sheets.ToList().IndexOf(CurrentSheet));

    private void SetDocument(SpreadsheetDocument doc)
    {
        _doc.Workbook.Changed -= Workbook_Changed;
        _doc = doc;
        _doc.Workbook.Changed += Workbook_Changed;
        _undo.Clear();
        RebuildSheetTabs(0);
        UpdateTitle();
        UpdateFileInfo();
    }

    private void Workbook_Changed(object? sender, EventArgs e)
    {
        SheetGrid.Refresh();
        UpdateTitle();
        OnSelectionChanged();
    }

    private void RebuildSheetTabs(int selectIndex)
    {
        SheetTabs.Items.Clear();
        foreach (var s in _doc.Workbook.Sheets)
            SheetTabs.Items.Add(new SelectorBarItem { Text = s.Name, Tag = s });
        var item = SheetTabs.Items[Math.Clamp(selectIndex, 0, SheetTabs.Items.Count - 1)];
        if (SheetTabs.SelectedItem == item) ShowSheet((Sheet)item.Tag);
        else SheetTabs.SelectedItem = item;
    }

    private void SheetTabs_SelectionChanged(SelectorBar sender, SelectorBarSelectionChangedEventArgs args)
    {
        if (sender.SelectedItem?.Tag is Sheet s && s != SheetGrid.Sheet) ShowSheet(s);
    }

    private void ShowSheet(Sheet s)
    {
        SheetGrid.SetSheet(_doc.Workbook, s, autoFit: _doc.Kind == DocumentKind.Csv);
        SheetGrid.FocusGrid();
    }

    private void UpdateTitle()
    {
        var mark = _doc.Workbook.IsModified ? " •" : "";
        Title = $"{_doc.DisplayName}{mark} — simpleSheet";
        TitleText.Text = Title;
    }

    private void UpdateFileInfo()
    {
        FileInfo.Text = _doc.Kind switch
        {
            DocumentKind.Csv when _doc.CsvFormat is { } f => $"CSV · {f.DelimiterName} · {EncodingName(f.Encoding)}",
            DocumentKind.Xlsx => "Libro de Excel (.xlsx)",
            _ => "Documento nuevo",
        };
    }

    private static string EncodingName(Encoding e) => e.CodePage switch
    {
        65001 => e.GetPreamble().Length > 0 ? "UTF-8 con BOM" : "UTF-8",
        1200 => "UTF-16 LE",
        1201 => "UTF-16 BE",
        1252 => "Windows-1252",
        _ => e.WebName,
    };

    // ================= Abrir / guardar =================

    private async void New_Click(object sender, RoutedEventArgs e)
    {
        if (!await ConfirmDiscardAsync()) return;
        SetDocument(SpreadsheetDocument.CreateNew());
    }

    private async void Open_Click(object sender, RoutedEventArgs e)
    {
        if (!await ConfirmDiscardAsync()) return;
        var picker = new FileOpenPicker { SuggestedStartLocation = PickerLocationId.DocumentsLibrary };
        picker.FileTypeFilter.Add(".xlsx");
        picker.FileTypeFilter.Add(".csv");
        picker.FileTypeFilter.Add(".tsv");
        picker.FileTypeFilter.Add(".txt");
        InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(this));
        var file = await picker.PickSingleFileAsync();
        if (file is not null) await OpenPathAsync(file.Path);
    }

    public async Task OpenPathAsync(string path)
    {
        if (_busy) return;
        try
        {
            SetBusy(true, $"Abriendo {Path.GetFileName(path)}…");
            var doc = await Task.Run(() => SpreadsheetDocument.Open(path));
            SetDocument(doc);
        }
        catch (Exception ex)
        {
            ShowError($"No se ha podido abrir «{Path.GetFileName(path)}»", ex);
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async void Save_Click(object sender, RoutedEventArgs e) => await SaveAsync(saveAs: false);
    private async void SaveAs_Click(object sender, RoutedEventArgs e) => await SaveAsync(saveAs: true);

    /// <returns>true si se ha guardado.</returns>
    private async Task<bool> SaveAsync(bool saveAs)
    {
        if (_busy) return false;
        CommitPendingEdits();
        string? path = _doc.FilePath;
        if (saveAs || path is null || _doc.Kind == DocumentKind.New)
        {
            path = await PickSavePathAsync();
            if (path is null) return false;
        }

        if (SpreadsheetDocument.KindFromPath(path) == DocumentKind.Csv && _doc.Workbook.Sheets.Count > 1)
        {
            var ok = await AskAsync("Guardar como CSV",
                $"Un CSV solo puede contener una hoja. Se guardará únicamente «{CurrentSheet.Name}».",
                "Guardar", null, "Cancelar");
            if (ok != ContentDialogResult.Primary) return false;
        }

        int sheetIndex = CurrentSheetIndex;
        try
        {
            SetBusy(true, "Guardando…");
            await Task.Run(() => _doc.SaveAs(path, sheetIndex));
            UpdateTitle();
            UpdateFileInfo();
            return true;
        }
        catch (Exception ex)
        {
            ShowError("No se ha podido guardar el archivo", ex);
            return false;
        }
        finally
        {
            SetBusy(false);
        }
    }

    private async Task<string?> PickSavePathAsync()
    {
        var picker = new FileSavePicker { SuggestedStartLocation = PickerLocationId.DocumentsLibrary };
        bool csvFirst = _doc.Kind == DocumentKind.Csv;
        if (csvFirst) picker.FileTypeChoices.Add("CSV (delimitado)", [".csv"]);
        picker.FileTypeChoices.Add("Libro de Excel", [".xlsx"]);
        if (!csvFirst) picker.FileTypeChoices.Add("CSV (delimitado)", [".csv"]);
        picker.SuggestedFileName = _doc.FilePath is null ? "Libro1" : Path.GetFileNameWithoutExtension(_doc.FilePath);
        InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(this));
        StorageFile? file = await picker.PickSaveFileAsync();
        return file?.Path;
    }

    private async Task<bool> ConfirmDiscardAsync()
    {
        CommitPendingEdits();
        if (!_doc.Workbook.IsModified) return true;
        var result = await AskAsync("simpleSheet", $"¿Quieres guardar los cambios de «{_doc.DisplayName}»?",
            "Guardar", "No guardar", "Cancelar");
        return result switch
        {
            ContentDialogResult.Primary => await SaveAsync(saveAs: false),
            ContentDialogResult.Secondary => true,
            _ => false,
        };
    }

    private async void AppWindow_Closing(AppWindow sender, AppWindowClosingEventArgs args)
    {
        if (_forceClose) return;
        CommitPendingEdits();
        if (!_doc.Workbook.IsModified && !_busy) return;
        args.Cancel = true;
        if (_busy) return;
        if (await ConfirmDiscardAsync())
        {
            _forceClose = true;
            Close();
        }
    }

    private void SetBusy(bool busy, string text = "")
    {
        _busy = busy;
        SheetGrid.RenderingSuspended = busy;
        BusyText.Text = text;
        BusyOverlay.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
        Toolbar.IsEnabled = !busy;
        if (!busy) SheetGrid.Refresh();
    }

    // ================= Arrastrar y soltar =================

    private void Root_DragOver(object sender, DragEventArgs e)
    {
        if (e.DataView.Contains(StandardDataFormats.StorageItems))
        {
            e.AcceptedOperation = DataPackageOperation.Copy;
            e.DragUIOverride.Caption = "Abrir en simpleSheet";
        }
    }

    private async void Root_Drop(object sender, DragEventArgs e)
    {
        if (!e.DataView.Contains(StandardDataFormats.StorageItems)) return;
        var items = await e.DataView.GetStorageItemsAsync();
        var file = items.OfType<StorageFile>().FirstOrDefault(f =>
            SpreadsheetDocument.OpenExtensions.Contains(Path.GetExtension(f.Path).ToLowerInvariant()));
        if (file is null) return;
        if (!await ConfirmDiscardAsync()) return;
        await OpenPathAsync(file.Path);
    }

    // ================= Edición =================

    private void ApplyEdits(IReadOnlyList<(int row, int col, string? input)> edits)
    {
        var sheet = CurrentSheet;
        var wb = _doc.Workbook;
        var changes = new List<CellChange>(edits.Count);
        foreach (var (r, c, input) in edits)
        {
            var old = sheet.GetRaw(r, c);
            var normalized = string.IsNullOrEmpty(input) ? null : input;
            if (old == normalized) continue;
            changes.Add(new CellChange(r, c, old, normalized));
        }
        if (changes.Count == 0) return;
        wb.SetInputs(changes.Select(ch => (sheet, ch.Row, ch.Col, ch.New)));
        // Guardamos el contenido final real (p. ej. fechas convertidas) para rehacer exactamente.
        var final = changes.Select(ch => ch with { New = sheet.GetRaw(ch.Row, ch.Col) }).ToArray();
        _undo.Push(new CellEditAction(wb, sheet, final));
    }

    private void CommitPendingEdits()
    {
        if (SheetGrid.IsEditing) SheetGrid.CommitEdit(0, 0);
        if (_formulaBoxDirty) CommitFormulaBox();
    }

    private void Undo_Click(object sender, RoutedEventArgs e) => DoUndo(redo: false);
    private void Redo_Click(object sender, RoutedEventArgs e) => DoUndo(redo: true);

    private void DoUndo(bool redo)
    {
        if (SheetGrid.IsEditing) SheetGrid.CancelEdit();
        var action = redo ? _undo.Redo() : _undo.Undo();
        if (action is null) return;
        if (action.Sheet != SheetGrid.Sheet)
        {
            int idx = _doc.Workbook.Sheets.ToList().IndexOf(action.Sheet);
            if (idx >= 0) SheetTabs.SelectedItem = SheetTabs.Items[idx];
        }
        var (r1, c1, r2, c2) = action.Area;
        SheetGrid.Select(r1, c1, r2, c2);
        SheetGrid.FocusGrid();
    }

    private void SheetGrid_KeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (SheetGrid.IsEditing || e.Handled) return;
        bool ctrl = InputKeyboardSource.GetKeyStateForCurrentThread(VirtualKey.Control).HasFlag(CoreVirtualKeyStates.Down);
        if (!ctrl) return;
        switch (e.Key)
        {
            case VirtualKey.C: CopySelection(cut: false); break;
            case VirtualKey.X: CopySelection(cut: true); break;
            case VirtualKey.V: _ = PasteAsync(); break;
            case VirtualKey.Z: DoUndo(redo: false); break;
            case VirtualKey.Y: DoUndo(redo: true); break;
            default: return;
        }
        e.Handled = true;
    }

    // ================= Portapapeles =================

    private TextBox? FocusedTextBox =>
        Root.XamlRoot is { } xr ? FocusManager.GetFocusedElement(xr) as TextBox : null;

    private void Cut_Click(object sender, RoutedEventArgs e)
    {
        if (FocusedTextBox is { } tb) tb.CutSelectionToClipboard();
        else CopySelection(cut: true);
    }

    private void Copy_Click(object sender, RoutedEventArgs e)
    {
        if (FocusedTextBox is { } tb) tb.CopySelectionToClipboard();
        else CopySelection(cut: false);
    }

    private async void Paste_Click(object sender, RoutedEventArgs e)
    {
        if (FocusedTextBox is { } tb) tb.PasteFromClipboard();
        else await PasteAsync();
    }

    private void CopySelection(bool cut)
    {
        var sheet = CurrentSheet;
        var wb = _doc.Workbook;
        var (r1, c1, r2, c2) = SheetGrid.UsedSelection;
        long cells = (long)(r2 - r1 + 1) * (c2 - c1 + 1);
        if (cells > 5_000_000)
        {
            ShowMessage("Selección demasiado grande", "Selecciona menos de 5 millones de celdas para copiar.");
            return;
        }
        var sb = new StringBuilder();
        for (int r = r1; r <= r2; r++)
        {
            for (int c = c1; c <= c2; c++)
            {
                if (c > c1) sb.Append('\t');
                var raw = sheet.GetRaw(r, c);
                if (raw is null) continue;
                var text = Workbook.IsFormula(raw) ? wb.GetDisplayText(sheet, r, c) : wb.GetEditText(sheet, r, c);
                if (text.StartsWith('\'')) text = text[1..];
                if (text.AsSpan().IndexOfAny(['\t', '\n', '\r', '"']) >= 0)
                    text = "\"" + text.Replace("\"", "\"\"") + "\"";
                sb.Append(text);
            }
            sb.Append("\r\n");
        }
        var package = new DataPackage();
        package.SetText(sb.ToString());
        Clipboard.SetContent(package);

        if (cut)
        {
            var clear = new List<(int, int, string?)>();
            for (int r = r1; r <= r2; r++)
                for (int c = c1; c <= c2; c++)
                    if (sheet.GetRaw(r, c) is not null) clear.Add((r, c, null));
            ApplyEdits(clear);
        }
    }

    private async Task PasteAsync()
    {
        var content = Clipboard.GetContent();
        if (!content.Contains(StandardDataFormats.Text)) return;
        string text;
        try { text = await content.GetTextAsync(); }
        catch { return; }
        if (string.IsNullOrEmpty(text)) return;

        var data = CsvFile.ParseText(text, '\t');
        var (sr1, sc1, sr2, sc2) = SheetGrid.Selection;
        var edits = new List<(int, int, string?)>();
        if (data.RowCount == 1 && data.ColumnCount == 1)
        {
            // Un único valor: rellena toda la selección (limitada a la zona con datos o 100 000 celdas).
            var (ur1, uc1, ur2, uc2) = (sr1 == sr2 && sc1 == sc2) ? (sr1, sc1, sr2, sc2) : SheetGrid.UsedSelection;
            if ((long)(ur2 - ur1 + 1) * (uc2 - uc1 + 1) > 100_000) { ur2 = ur1; uc2 = uc1; }
            var v = data.GetRaw(0, 0);
            for (int r = ur1; r <= ur2; r++)
                for (int c = uc1; c <= uc2; c++)
                    edits.Add((r, c, v));
        }
        else
        {
            for (int r = 0; r < data.RowCount; r++)
                for (int c = 0; c < data.ColumnCount; c++)
                {
                    int tr = sr1 + r, tc = sc1 + c;
                    if (tr >= CellAddress.MaxRows || tc >= CellAddress.MaxColumns) continue;
                    edits.Add((tr, tc, data.GetRaw(r, c)));
                }
            SheetGrid.Select(sr1, sc1, Math.Min(CellAddress.MaxRows - 1, sr1 + Math.Max(0, data.RowCount - 1)),
                Math.Min(CellAddress.MaxColumns - 1, sc1 + Math.Max(0, data.ColumnCount - 1)), scroll: false);
        }
        ApplyEdits(edits);
    }

    // ================= Ordenar y hojas =================

    private void SortAsc_Click(object sender, RoutedEventArgs e) => Sort(ascending: true);
    private void SortDesc_Click(object sender, RoutedEventArgs e) => Sort(ascending: false);

    private void Sort(bool ascending)
    {
        CommitPendingEdits();
        var sheet = CurrentSheet;
        var (r1, _, r2, _) = SheetGrid.Selection;
        int col = SheetGrid.ActiveCell.Col;
        int first, last;
        if (r2 > r1 && r2 < CellAddress.MaxRows - 1)
        {
            first = r1;
            last = Math.Min(r2, sheet.RowCount - 1);
        }
        else
        {
            first = HeaderRowToggle.IsChecked ? 1 : 0;
            last = sheet.RowCount - 1;
        }
        if (last <= first) return;
        var order = _doc.Workbook.SortRows(sheet, first, last, col, ascending);
        _undo.Push(new SortAction(_doc.Workbook, sheet, first, order, col));
        SheetGrid.FocusGrid();
    }

    private void AddSheet_Click(object sender, RoutedEventArgs e)
    {
        var wb = _doc.Workbook;
        int n = wb.Sheets.Count + 1;
        while (wb.FindSheet($"Hoja{n}") is not null) n++;
        wb.AddSheet($"Hoja{n}");
        wb.IsModified = true;
        RebuildSheetTabs(wb.Sheets.Count - 1);
        UpdateTitle();
    }

    // ================= Barra de fórmulas =================

    private void OnSelectionChanged()
    {
        if (SheetGrid.Sheet is not { } sheet) return;
        var a = SheetGrid.ActiveCell;
        var (r1, c1, r2, c2) = SheetGrid.Selection;
        NameBox.Text = (r1 == r2 && c1 == c2) ? a.ToString()
            : $"{CellAddress.ColumnName(c1)}{r1 + 1}:{CellAddress.ColumnName(c2)}{r2 + 1}";
        if (!SheetGrid.IsEditing) SetFormulaBox(_doc.Workbook.GetEditText(sheet, a.Row, a.Col));
        UpdateSelectionStats();
    }

    private void SetFormulaBox(string text)
    {
        _syncingFormulaBox = true;
        FormulaBox.Text = text;
        _syncingFormulaBox = false;
        _formulaBoxDirty = false;
    }

    private void FormulaBox_GotFocus(object sender, RoutedEventArgs e)
    {
        if (SheetGrid.IsEditing) SheetGrid.CommitEdit(0, 0);
    }

    private void FormulaBox_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (!_syncingFormulaBox) _formulaBoxDirty = true;
    }

    private void FormulaBox_KeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (e.Key == VirtualKey.Enter)
        {
            CommitFormulaBox();
            SheetGrid.FocusGrid();
            e.Handled = true;
        }
        else if (e.Key == VirtualKey.Escape)
        {
            _formulaBoxDirty = false;
            OnSelectionChanged();
            SheetGrid.FocusGrid();
            e.Handled = true;
        }
    }

    private void CommitFormulaBox()
    {
        if (!_formulaBoxDirty) return;
        _formulaBoxDirty = false;
        var a = SheetGrid.ActiveCell;
        ApplyEdits(new[] { (a.Row, a.Col, (string?)FormulaBox.Text) });
    }

    private void NameBox_KeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (e.Key != VirtualKey.Enter) return;
        e.Handled = true;
        var text = NameBox.Text.Trim();
        var parts = text.Split(':');
        if (parts.Length == 2 && CellAddress.TryParse(parts[0], out var a1) && CellAddress.TryParse(parts[1], out var a2))
            SheetGrid.Select(Math.Min(a1.Row, a2.Row), Math.Min(a1.Col, a2.Col), Math.Max(a1.Row, a2.Row), Math.Max(a1.Col, a2.Col));
        else if (CellAddress.TryParse(text, out var a))
            SheetGrid.GoTo(a);
        else
            OnSelectionChanged();
        SheetGrid.FocusGrid();
    }

    private void UpdateSelectionStats()
    {
        if (SheetGrid.Sheet is not { } sheet) return;
        var (r1, c1, r2, c2) = SheetGrid.UsedSelection;
        var (sr1, sc1, sr2, sc2) = SheetGrid.Selection;
        if (sr1 == sr2 && sc1 == sc2 || (long)(r2 - r1 + 1) * (c2 - c1 + 1) > 2_000_000)
        {
            SelectionStats.Text = "";
            return;
        }
        double sum = 0;
        int numbers = 0, count = 0;
        for (int r = r1; r <= r2; r++)
            for (int c = c1; c <= c2; c++)
            {
                if (sheet.GetRaw(r, c) is null) continue;
                count++;
                var v = _doc.Workbook.GetValue(sheet, r, c);
                if (v.IsNumber) { sum += v.Number; numbers++; }
            }
        var ci = _doc.Workbook.Culture;
        SelectionStats.Text = numbers > 0
            ? $"Promedio: {NumberFormatter.General(sum / numbers, ci)}    Recuento: {count}    Suma: {NumberFormatter.General(sum, ci)}"
            : count > 0 ? $"Recuento: {count}" : "";
    }

    // ================= Buscar =================

    private void FindAccelerator_Invoked(KeyboardAccelerator sender, KeyboardAcceleratorInvokedEventArgs args)
    {
        SearchBox.Focus(FocusState.Keyboard);
        args.Handled = true;
    }

    private void SearchBox_QuerySubmitted(AutoSuggestBox sender, AutoSuggestBoxQuerySubmittedEventArgs args)
    {
        var query = args.QueryText;
        if (string.IsNullOrEmpty(query) || SheetGrid.Sheet is not { } sheet) return;
        var wb = _doc.Workbook;
        int rows = sheet.RowCount, cols = sheet.ColumnCount;
        if (rows == 0 || cols == 0) return;
        var start = SheetGrid.ActiveCell;
        long total = (long)rows * cols;
        long startIndex = Math.Min((long)start.Row * cols + start.Col, total - 1);
        for (long i = 1; i <= total; i++)
        {
            long idx = (startIndex + i) % total;
            int r = (int)(idx / cols), c = (int)(idx % cols);
            var raw = sheet.GetRaw(r, c);
            if (raw is null) continue;
            if (wb.GetDisplayText(sheet, r, c).Contains(query, StringComparison.CurrentCultureIgnoreCase) ||
                raw.Contains(query, StringComparison.CurrentCultureIgnoreCase))
            {
                SheetGrid.GoTo(new CellAddress(r, c));
                return;
            }
        }
        ShowMessage("Buscar", $"No se ha encontrado «{query}».");
    }

    // ================= Diálogos =================

    private async Task<ContentDialogResult> AskAsync(string title, string message, string primary, string? secondary, string close)
    {
        var dialog = new ContentDialog
        {
            Title = title,
            Content = message,
            PrimaryButtonText = primary,
            CloseButtonText = close,
            DefaultButton = ContentDialogButton.Primary,
            XamlRoot = Root.XamlRoot,
        };
        if (secondary is not null) dialog.SecondaryButtonText = secondary;
        return await dialog.ShowAsync();
    }

    private async void ShowMessage(string title, string message)
    {
        try
        {
            await new ContentDialog { Title = title, Content = message, CloseButtonText = "Aceptar", XamlRoot = Root.XamlRoot }.ShowAsync();
        }
        catch (Exception)
        {
            // Ya hay otro diálogo abierto.
        }
    }

    public void ShowError(string title, Exception ex) => ShowMessage(title, ex.Message);

    // ================= Ventana =================

    [DllImport("user32.dll")]
    private static extern uint GetDpiForWindow(IntPtr hwnd);

    private void ResizeToDpi(int width, int height)
    {
        var hwnd = WindowNative.GetWindowHandle(this);
        double scale = GetDpiForWindow(hwnd) / 96.0;
        if (scale <= 0) scale = 1;
        var area = DisplayArea.GetFromWindowId(AppWindow.Id, DisplayAreaFallback.Primary).WorkArea;
        int w = Math.Min((int)(width * scale), area.Width);
        int h = Math.Min((int)(height * scale), area.Height);
        AppWindow.MoveAndResize(new RectInt32(area.X + (area.Width - w) / 2, area.Y + (area.Height - h) / 2, w, h));
    }
}
