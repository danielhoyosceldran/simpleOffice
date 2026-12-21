using System.Numerics;
using Microsoft.Graphics.Canvas;
using Microsoft.Graphics.Canvas.Geometry;
using Microsoft.Graphics.Canvas.Text;
using Microsoft.Graphics.Canvas.UI.Xaml;
using Microsoft.UI.Dispatching;
using Microsoft.UI.Input;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Controls.Primitives;
using Microsoft.UI.Xaml.Input;
using SimpleSheet.Core;
using Windows.Foundation;
using Windows.System;
using Windows.UI;
using Windows.UI.Core;
using Windows.UI.ViewManagement;

namespace SimpleSheet.App.Controls;

/// <summary>
/// Cuadrícula de hoja de cálculo virtualizada: solo se dibujan las celdas visibles,
/// así que el coste no depende del tamaño del fichero.
/// </summary>
public sealed class SheetGridView : UserControl
{
    private const float RowHeight = 24;
    private const float HeaderHeight = 24;
    private const float ResizeGrip = 5;

    private readonly Grid _root = new();
    private readonly CanvasControl _canvas = new();
    private readonly ScrollBar _vbar = new() { Orientation = Orientation.Vertical, IndicatorMode = ScrollingIndicatorMode.MouseIndicator };
    private readonly ScrollBar _hbar = new() { Orientation = Orientation.Horizontal, IndicatorMode = ScrollingIndicatorMode.MouseIndicator };
    private readonly Canvas _overlay = new();
    private readonly TextBox _editor = new();

    private Workbook? _wb;
    private Sheet? _sheet;
    private int _topRow, _leftCol;
    private CellAddress _active, _anchor, _extent;
    private bool _updatingBars;

    private bool _editing, _editByTyping;
    private CellAddress _editCell;
    private bool _suppressEditorEvents;

    private enum DragMode { None, Cells, Rows, Columns, Resize }
    private DragMode _drag;
    private int _resizeCol;
    private double _resizeStartX, _resizeStartWidth;

    private Palette _p = Palette.Light;
    private CanvasTextFormat? _fmtLeft, _fmtRight, _fmtCenter, _fmtHeader, _fmtMeasure;
    private CanvasTypography? _tabular;
    private readonly Dictionary<string, float> _widthCache = new();
    private readonly Dictionary<string, CanvasTextLayout> _numberLayouts = new();

    /// <summary>Fuente de la cuadrícula: Segoe UI Variable en Windows 11, Segoe UI en Windows 10.</summary>
    private static readonly string GridFont =
        CanvasTextFormat.GetSystemFontFamilies().Contains("Segoe UI Variable Text") ? "Segoe UI Variable Text" : "Segoe UI";

    // Foco: la selección se atenúa cuando el teclado está en otro sitio (como en Windows).
    private bool _hasFocus, _windowActive = true;

    // Rango copiado («hormigas en marcha») y su animación.
    private (int r1, int c1, int r2, int c2)? _copyRange;
    private float _antsOffset;
    private readonly Microsoft.UI.Dispatching.DispatcherQueueTimer _antsTimer;
    private readonly UISettings _uiSettings = new();

    public SheetGridView()
    {
        IsTabStop = true;
        UseSystemFocusVisuals = false;
        TabFocusNavigation = KeyboardNavigationMode.Once;

        _root.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        _root.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        _root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        _root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

        _root.Children.Add(_canvas);
        _overlay.Children.Add(_editor);
        _root.Children.Add(_overlay);
        Grid.SetColumn(_vbar, 1);
        _root.Children.Add(_vbar);
        Grid.SetRow(_hbar, 1);
        _root.Children.Add(_hbar);
        Content = _root;

        _editor.Visibility = Visibility.Collapsed;
        _editor.MinHeight = 0;
        _editor.MinWidth = 0;
        _editor.Padding = new Thickness(3, 2, 4, 0);
        _editor.FontSize = 13;
        _editor.FontFamily = new Microsoft.UI.Xaml.Media.FontFamily(GridFont);
        _editor.BorderThickness = new Thickness(0);
        _editor.CornerRadius = new CornerRadius(0);
        _editor.VerticalContentAlignment = VerticalAlignment.Center;
        _editor.TextWrapping = TextWrapping.NoWrap;
        _editor.IsSpellCheckEnabled = false;
        _editor.PreviewKeyDown += Editor_PreviewKeyDown;
        _editor.TextChanged += Editor_TextChanged;
        _editor.LostFocus += (_, _) => { if (_editing) CommitEdit(0, 0); };

        _canvas.Draw += OnDraw;
        _canvas.CreateResources += (_, _) => { ClearNumberLayouts(); CreateFormats(); };
        _canvas.PointerPressed += Canvas_PointerPressed;
        _canvas.PointerMoved += Canvas_PointerMoved;
        _canvas.PointerReleased += Canvas_PointerReleased;
        _canvas.PointerCaptureLost += (_, _) => _drag = DragMode.None;
        _canvas.PointerWheelChanged += Canvas_PointerWheelChanged;
        _canvas.DoubleTapped += Canvas_DoubleTapped;
        _canvas.SizeChanged += (_, _) => { UpdateScrollBars(); _canvas.Invalidate(); };

        _vbar.ValueChanged += (_, e) =>
        {
            if (_updatingBars) return;
            _topRow = (int)Math.Round(e.NewValue);
            AfterScroll();
        };
        _hbar.ValueChanged += (_, e) =>
        {
            if (_updatingBars) return;
            _leftCol = (int)Math.Round(e.NewValue);
            AfterScroll();
        };

        KeyDown += OnKeyDown;
        CharacterReceived += OnCharacterReceived;
        GotFocus += (_, _) => UpdateFocus();
        LostFocus += (_, _) => DispatcherQueue.TryEnqueue(UpdateFocus);
        ActualThemeChanged += (_, _) => ApplyTheme();
        Loaded += (_, _) => ApplyTheme();
        Unloaded += (_, _) =>
        {
            _antsTimer.Stop();
            ClearNumberLayouts();
            _canvas.RemoveFromVisualTree();
        };

        _antsTimer = DispatcherQueue.CreateTimer();
        _antsTimer.Interval = TimeSpan.FromMilliseconds(70);
        _antsTimer.Tick += (_, _) =>
        {
            _antsOffset = (_antsOffset + 0.25f) % 4f;
            _canvas.Invalidate();
        };
    }

    private void UpdateFocus()
    {
        bool focused = XamlRoot is { } xr && FocusManager.GetFocusedElement(xr) is DependencyObject f && IsSelfOrDescendant(f);
        if (focused == _hasFocus) return;
        _hasFocus = focused;
        _canvas.Invalidate();
    }

    private bool IsSelfOrDescendant(DependencyObject? d)
    {
        for (; d is not null; d = Microsoft.UI.Xaml.Media.VisualTreeHelper.GetParent(d))
            if (ReferenceEquals(d, this)) return true;
        return false;
    }

    /// <summary>La selección se dibuja con el acento solo si la cuadrícula tiene el foco y la ventana está activa.</summary>
    private bool LooksActive => _hasFocus && _windowActive;

    // ================= API pública =================

    public event EventHandler? SelectionChanged;
    /// <summary>El texto del editor de celda ha cambiado (para reflejarlo en la barra de fórmulas).</summary>
    public event EventHandler<string>? EditTextChanged;
    /// <summary>El usuario quiere escribir estos valores. El receptor los aplica (con deshacer).</summary>
    public event EventHandler<IReadOnlyList<(int row, int col, string? input)>>? CellsEdited;

    public Sheet? Sheet => _sheet;
    public CellAddress ActiveCell => _active;
    public bool IsEditing => _editing;
    public bool RenderingSuspended { get; set; }

    /// <summary>La ventana que contiene la cuadrícula está activa (si no, la selección se atenúa).</summary>
    public bool IsWindowActive
    {
        get => _windowActive;
        set
        {
            if (_windowActive == value) return;
            _windowActive = value;
            _canvas.Invalidate();
        }
    }

    /// <summary>Marca un rango como copiado al portapapeles con un borde discontinuo animado.</summary>
    public void ShowCopyRange(int r1, int c1, int r2, int c2)
    {
        _copyRange = (r1, c1, r2, c2);
        _antsOffset = 0;
        if (_uiSettings.AnimationsEnabled) _antsTimer.Start();
        _canvas.Invalidate();
    }

    public void ClearCopyRange()
    {
        if (_copyRange is null) return;
        _copyRange = null;
        _antsTimer.Stop();
        _canvas.Invalidate();
    }

    /// <summary>Rango seleccionado (inclusivo).</summary>
    public (int r1, int c1, int r2, int c2) Selection =>
        (Math.Min(_anchor.Row, _extent.Row), Math.Min(_anchor.Col, _extent.Col),
         Math.Max(_anchor.Row, _extent.Row), Math.Max(_anchor.Col, _extent.Col));

    /// <summary>Selección recortada al rango con datos.</summary>
    public (int r1, int c1, int r2, int c2) UsedSelection
    {
        get
        {
            var (r1, c1, r2, c2) = Selection;
            if (_sheet is null) return (r1, c1, r2, c2);
            return (r1, c1, Math.Max(r1, Math.Min(r2, _sheet.RowCount - 1)), Math.Max(c1, Math.Min(c2, _sheet.ColumnCount - 1)));
        }
    }

    public void SetSheet(Workbook wb, Sheet sheet, bool autoFit = false)
    {
        CancelEdit();
        ClearCopyRange();
        ClearNumberLayouts();
        _wb = wb;
        _sheet = sheet;
        _topRow = _leftCol = 0;
        _active = _anchor = _extent = new CellAddress(0, 0);
        if (autoFit && sheet.ColumnWidths.Count == 0) AutoFitAll(sheet);
        UpdateScrollBars();
        _canvas.Invalidate();
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    public void Refresh()
    {
        UpdateScrollBars();
        _canvas.Invalidate();
    }

    public void Select(int r1, int c1, int r2, int c2, bool scroll = true)
    {
        _active = _anchor = new CellAddress(r1, c1);
        _extent = new CellAddress(r2, c2);
        if (scroll) EnsureVisible(_active);
        OnSelectionChanged();
    }

    public void GoTo(CellAddress a) => Select(a.Row, a.Col, a.Row, a.Col);

    public void FocusGrid() => Focus(FocusState.Programmatic);

    /// <summary>Empieza a editar la celda activa con el texto dado (desde la barra de fórmulas no se usa).</summary>
    public void BeginEdit(string? initial = null, bool byTyping = false)
    {
        if (_wb is null || _sheet is null) return;
        ClearCopyRange();
        _editing = true;
        _editByTyping = byTyping;
        _editCell = _active;
        EnsureVisible(_active);
        _suppressEditorEvents = true;
        _editor.Text = initial ?? _wb.GetEditText(_sheet, _active.Row, _active.Col);
        _suppressEditorEvents = false;
        PositionEditor();
        _editor.Visibility = Visibility.Visible;
        _editor.Focus(FocusState.Programmatic);
        _editor.SelectionStart = _editor.Text.Length;
        EditTextChanged?.Invoke(this, _editor.Text);
        _canvas.Invalidate();
    }

    public void CancelEdit()
    {
        if (!_editing) return;
        _editing = false;
        _editor.Visibility = Visibility.Collapsed;
        if (_wb is not null && _sheet is not null)
            EditTextChanged?.Invoke(this, _wb.GetEditText(_sheet, _active.Row, _active.Col));
        _canvas.Invalidate();
        FocusGrid();
    }

    /// <summary>Confirma la edición en curso y mueve la celda activa.</summary>
    public void CommitEdit(int dRow, int dCol)
    {
        if (!_editing) return;
        _editing = false;
        var text = _editor.Text;
        _editor.Visibility = Visibility.Collapsed;
        CellsEdited?.Invoke(this, new[] { (_editCell.Row, _editCell.Col, (string?)text) });
        FocusGrid();
        if (dRow != 0 || dCol != 0) Move(dRow, dCol, false);
        else _canvas.Invalidate();
    }

    // ================= Tema y formatos =================

    private sealed record Palette(Color Background, Color Grid, Color HeaderBg, Color HeaderText, Color HeaderSelBg,
        Color HeaderSelText, Color Text, Color ErrorText, Color Accent, Color SelectionFill,
        Color InactiveHeaderSelBg, Color InactiveHeaderSelText, Color InactiveAccent, Color InactiveSelectionFill)
    {
        public static readonly Palette Light = new(
            Color.FromArgb(255, 255, 255, 255), Color.FromArgb(255, 226, 226, 226),
            Color.FromArgb(255, 245, 245, 245), Color.FromArgb(255, 90, 90, 90),
            Color.FromArgb(255, 210, 234, 222), Color.FromArgb(255, 18, 100, 70),
            Color.FromArgb(255, 20, 20, 20), Color.FromArgb(255, 196, 43, 28),
            Color.FromArgb(255, 30, 130, 90), Color.FromArgb(40, 30, 130, 90),
            Color.FromArgb(255, 228, 228, 228), Color.FromArgb(255, 60, 60, 60),
            Color.FromArgb(255, 150, 150, 150), Color.FromArgb(22, 0, 0, 0));

        public static readonly Palette Dark = new(
            Color.FromArgb(255, 32, 32, 32), Color.FromArgb(255, 58, 58, 58),
            Color.FromArgb(255, 43, 43, 43), Color.FromArgb(255, 190, 190, 190),
            Color.FromArgb(255, 40, 80, 62), Color.FromArgb(255, 140, 220, 180),
            Color.FromArgb(255, 235, 235, 235), Color.FromArgb(255, 255, 120, 100),
            Color.FromArgb(255, 70, 190, 130), Color.FromArgb(50, 70, 190, 130),
            Color.FromArgb(255, 62, 62, 62), Color.FromArgb(255, 220, 220, 220),
            Color.FromArgb(255, 140, 140, 140), Color.FromArgb(28, 255, 255, 255));
    }

    private void ApplyTheme()
    {
        _p = ActualTheme == ElementTheme.Dark ? Palette.Dark : Palette.Light;
        _editor.Background = new Microsoft.UI.Xaml.Media.SolidColorBrush(_p.Background);
        _canvas.ClearColor = _p.Background;
        _canvas.Invalidate();
    }

    private void CreateFormats()
    {
        CanvasTextFormat Make(CanvasHorizontalAlignment align, float size) => new()
        {
            FontFamily = GridFont,
            FontSize = size,
            WordWrapping = CanvasWordWrapping.NoWrap,
            VerticalAlignment = CanvasVerticalAlignment.Center,
            HorizontalAlignment = align,
            Options = CanvasDrawTextOptions.Clip,
        };
        _fmtLeft = Make(CanvasHorizontalAlignment.Left, 13);
        _fmtRight = Make(CanvasHorizontalAlignment.Right, 13);
        _fmtCenter = Make(CanvasHorizontalAlignment.Center, 13);
        _fmtHeader = Make(CanvasHorizontalAlignment.Center, 12);
        _fmtMeasure = Make(CanvasHorizontalAlignment.Left, 13);
        _fmtMeasure.Options = CanvasDrawTextOptions.Default;
        // Cifras tabulares: en Segoe UI Variable el «1» es estrecho por defecto y las columnas no cuadrarían.
        _tabular = new CanvasTypography();
        _tabular.AddFeature(CanvasTypographyFeatureName.TabularFigures, 1);
    }

    private void ClearNumberLayouts()
    {
        foreach (var l in _numberLayouts.Values) l.Dispose();
        _numberLayouts.Clear();
    }

    /// <summary>Texto con cifras tabulares (para números alineados a la derecha), con caché por texto.</summary>
    private CanvasTextLayout NumberLayout(ICanvasResourceCreator rc, string text)
    {
        if (_numberLayouts.TryGetValue(text, out var layout)) return layout;
        if (_numberLayouts.Count > 4000) ClearNumberLayouts();
        layout = new CanvasTextLayout(rc, text, _fmtMeasure!, 100000, RowHeight);
        layout.SetTypography(0, text.Length, _tabular);
        _numberLayouts[text] = layout;
        return layout;
    }

    private float MeasureText(string text)
    {
        if (_widthCache.TryGetValue(text, out var w)) return w;
        if (_widthCache.Count > 20000) _widthCache.Clear();
        if (_fmtMeasure is null) CreateFormats();
        using var layout = new CanvasTextLayout(CanvasDevice.GetSharedDevice(), text, _fmtMeasure!, 100000, RowHeight);
        layout.SetTypography(0, text.Length, _tabular);
        w = (float)layout.LayoutBounds.Width;
        _widthCache[text] = w;
        return w;
    }

    // ================= Geometría =================

    private float RowHeaderWidth
    {
        get
        {
            int maxRow = _topRow + VisibleRowCount + 1;
            int digits = Math.Max(3, maxRow.ToString().Length);
            return digits * 8 + 14;
        }
    }

    private int VisibleRowCount => Math.Max(1, (int)Math.Ceiling((_canvas.ActualHeight - HeaderHeight) / RowHeight));
    private int FullyVisibleRows => Math.Max(1, (int)Math.Floor((_canvas.ActualHeight - HeaderHeight) / RowHeight));

    private double ColWidth(int c) => _sheet?.GetColumnWidth(c) ?? Sheet.DefaultColumnWidth;

    private List<(int col, float x, float w)> VisibleColumns()
    {
        var list = new List<(int, float, float)>();
        float x = RowHeaderWidth;
        double width = _canvas.ActualWidth;
        for (int c = _leftCol; c < CellAddress.MaxColumns && x < width; c++)
        {
            float w = (float)ColWidth(c);
            list.Add((c, x, w));
            x += w;
        }
        return list;
    }

    private Rect? CellRect(CellAddress a)
    {
        if (a.Row < _topRow || a.Col < _leftCol) return null;
        float y = HeaderHeight + (a.Row - _topRow) * RowHeight;
        if (y > _canvas.ActualHeight) return null;
        double x = RowHeaderWidth;
        for (int c = _leftCol; c < a.Col; c++)
        {
            x += ColWidth(c);
            if (x > _canvas.ActualWidth) return null;
        }
        return new Rect(x, y, ColWidth(a.Col), RowHeight);
    }

    private enum HitArea { None, Corner, ColumnHeader, RowHeader, Cell }

    private (HitArea area, int row, int col, int resizeCol) HitTest(Point p)
    {
        float rhw = RowHeaderWidth;
        int row = p.Y < HeaderHeight ? -1 : _topRow + (int)((p.Y - HeaderHeight) / RowHeight);
        int col = -1, resize = -1;
        if (p.X >= rhw)
        {
            double x = rhw;
            for (int c = _leftCol; c < CellAddress.MaxColumns; c++)
            {
                double w = ColWidth(c);
                if (Math.Abs(p.X - (x + w)) <= ResizeGrip) resize = c;
                if (p.X < x + w) { col = c; break; }
                x += w;
                if (x > _canvas.ActualWidth + 2000) break;
            }
            // El borde izquierdo de la columna pertenece a la anterior.
            if (resize < 0 && col > _leftCol)
            {
                double left = rhw;
                for (int c = _leftCol; c < col; c++) left += ColWidth(c);
                if (Math.Abs(p.X - left) <= ResizeGrip) resize = col - 1;
            }
        }
        row = Math.Min(row, CellAddress.MaxRows - 1);
        if (p.Y < HeaderHeight && p.X < rhw) return (HitArea.Corner, -1, -1, -1);
        if (p.Y < HeaderHeight) return (HitArea.ColumnHeader, -1, col, resize);
        if (p.X < rhw) return (HitArea.RowHeader, row, -1, -1);
        if (col < 0) return (HitArea.None, row, -1, -1);
        return (HitArea.Cell, row, col, -1);
    }

    // ================= Scroll =================

    private void UpdateScrollBars()
    {
        if (_sheet is null) return;
        _updatingBars = true;
        int vis = FullyVisibleRows;
        int maxRow = Math.Max(Math.Max(_sheet.RowCount, Math.Max(_active.Row, _extent.Row) + 1), _topRow + vis) + vis;
        _vbar.Minimum = 0;
        _vbar.Maximum = Math.Max(0, maxRow - vis);
        _vbar.ViewportSize = vis;
        _vbar.LargeChange = Math.Max(1, vis - 1);
        _vbar.SmallChange = 1;
        _vbar.Value = _topRow;

        int visCols = Math.Max(1, VisibleColumns().Count - 1);
        int maxCol = Math.Max(Math.Max(_sheet.ColumnCount, Math.Max(_active.Col, _extent.Col) + 1), _leftCol + visCols) + 5;
        maxCol = Math.Min(maxCol, CellAddress.MaxColumns);
        _hbar.Minimum = 0;
        _hbar.Maximum = Math.Max(0, maxCol - visCols);
        _hbar.ViewportSize = visCols;
        _hbar.LargeChange = visCols;
        _hbar.SmallChange = 1;
        _hbar.Value = _leftCol;
        _updatingBars = false;
    }

    private void AfterScroll()
    {
        if (_editing) PositionEditor();
        UpdateScrollBars();
        _canvas.Invalidate();
    }

    private void ScrollBy(int rows, int cols)
    {
        _topRow = Math.Clamp(_topRow + rows, 0, CellAddress.MaxRows - 1);
        _leftCol = Math.Clamp(_leftCol + cols, 0, CellAddress.MaxColumns - 1);
        AfterScroll();
    }

    private void EnsureVisible(CellAddress a)
    {
        int full = FullyVisibleRows;
        if (a.Row < _topRow) _topRow = a.Row;
        else if (a.Row >= _topRow + full) _topRow = a.Row - full + 1;

        if (a.Col < _leftCol) _leftCol = a.Col;
        else
        {
            double avail = _canvas.ActualWidth - RowHeaderWidth;
            while (_leftCol < a.Col)
            {
                double w = 0;
                for (int c = _leftCol; c <= a.Col; c++) w += ColWidth(c);
                if (w <= avail) break;
                _leftCol++;
            }
        }
        AfterScroll();
    }

    // ================= Dibujo =================

    private void OnDraw(CanvasControl sender, CanvasDrawEventArgs args)
    {
        var ds = args.DrawingSession;
        ds.Clear(_p.Background);
        if (_sheet is null || _wb is null || RenderingSuspended) return;
        if (_fmtLeft is null) CreateFormats();

        float scale = sender.Dpi / 96f;
        float px = 1f / scale;
        float Snap(float v) => (MathF.Round(v * scale) + 0.5f) / scale;

        float width = (float)sender.ActualWidth, height = (float)sender.ActualHeight;
        float rhw = RowHeaderWidth;
        var cols = VisibleColumns();
        int visRows = VisibleRowCount;
        var (s1r, s1c, s2r, s2c) = Selection;
        bool active = LooksActive;
        var accent = active ? _p.Accent : _p.InactiveAccent;
        var headerSelBg = active ? _p.HeaderSelBg : _p.InactiveHeaderSelBg;
        var headerSelText = active ? _p.HeaderSelText : _p.InactiveHeaderSelText;

        // --- Relleno de la selección ---
        if (!(s1r == s2r && s1c == s2c))
        {
            var selRect = RangeRect(s1r, s1c, s2r, s2c, cols, visRows, rhw);
            if (selRect is { } sr) ds.FillRectangle(sr, active ? _p.SelectionFill : _p.InactiveSelectionFill);
            var act = CellRect(_active);
            if (act is { } ar) ds.FillRectangle(ar, _p.Background);
        }

        // --- Celdas ---
        int n = cols.Count;
        var displays = new CellDisplay[n];
        var suppress = new bool[n];
        for (int i = 0; i < visRows; i++)
        {
            int r = _topRow + i;
            float y = HeaderHeight + i * RowHeight;
            for (int k = 0; k < n; k++)
            {
                displays[k] = r < _sheet.RowCount && cols[k].col < _sheet.ColumnCount + 1
                    ? _wb.GetDisplay(_sheet, r, cols[k].col)
                    : CellDisplay.Empty;
                suppress[k] = false;
            }

            // Desbordamiento de texto hacia celdas vacías de la derecha (como Excel).
            var drawWidth = new float[n];
            for (int k = 0; k < n; k++)
            {
                drawWidth[k] = cols[k].w;
                var d = displays[k];
                if (d.Text.Length == 0 || d.Alignment != CellAlignment.Left || d.IsError) continue;
                if (d.Text.Length * 4 < cols[k].w - 8) continue;
                float need = MeasureText(Clean(d.Text)) + 8;
                int j = k;
                float acc = cols[k].w;
                while (acc < need && j + 1 < n && displays[j + 1].Text.Length == 0 &&
                       !(_editing && _editCell.Row == r && _editCell.Col == cols[j + 1].col))
                {
                    suppress[j] = true;
                    j++;
                    acc += cols[j].w;
                }
                // Si el texto sigue fuera de la vista y las celdas siguientes están vacías, sigue desbordando.
                drawWidth[k] = acc;
            }

            // Líneas de la cuadrícula
            float yLine = Snap(y + RowHeight);
            ds.DrawLine(rhw, yLine, width, yLine, _p.Grid, px);
            for (int k = 0; k < n; k++)
            {
                if (suppress[k]) continue;
                float xLine = Snap(cols[k].x + cols[k].w);
                ds.DrawLine(xLine, y, xLine, y + RowHeight, _p.Grid, px);
            }

            // Texto
            for (int k = 0; k < n; k++)
            {
                var d = displays[k];
                if (d.Text.Length == 0) continue;
                if (_editing && _editCell.Row == r && _editCell.Col == cols[k].col) continue;
                var text = Clean(d.Text);
                var fmt = d.Alignment switch
                {
                    CellAlignment.Right => _fmtRight!,
                    CellAlignment.Center => _fmtCenter!,
                    _ => _fmtLeft!,
                };
                if (d.Alignment == CellAlignment.Right && text.Length * 5 > cols[k].w - 8 && MeasureText(text) > cols[k].w - 8)
                    text = "###";
                var color = d.IsError ? _p.ErrorText : _p.Text;
                if (d.Alignment == CellAlignment.Right && !d.IsError)
                {
                    // Números: cifras tabulares para que las columnas cuadren dígito a dígito.
                    var layout = NumberLayout(ds, text);
                    float tx = cols[k].x + cols[k].w - 4 - (float)layout.LayoutBounds.Width;
                    ds.DrawTextLayout(layout, MathF.Max(cols[k].x + 4, tx), y, color);
                    continue;
                }
                var rect = new Rect(cols[k].x + 4, y, Math.Max(0, drawWidth[k] - 8), RowHeight);
                ds.DrawText(text, rect, color, fmt);
            }
        }

        // --- Rango copiado («hormigas en marcha») ---
        if (_copyRange is { } copied && RangeRect(copied.r1, copied.c1, copied.r2, copied.c2, cols, visRows, rhw) is { } copyRect)
        {
            var cr = InsetStroke(copyRect, scale, 2);
            ds.DrawRectangle(cr, _p.Background, 2);
            using var dashes = new CanvasStrokeStyle { CustomDashStyle = [2f, 2f], DashOffset = -_antsOffset, DashCap = CanvasCapStyle.Flat };
            ds.DrawRectangle(cr, _p.Accent, 2, dashes);
        }

        // --- Borde de selección y celda activa ---
        if (!(s1r == s2r && s1c == s2c) && RangeRect(s1r, s1c, s2r, s2c, cols, visRows, rhw) is { } border)
            ds.DrawRectangle(InsetStroke(border, scale, 1), accent, 1);
        if (CellRect(_active) is { } activeRect)
        {
            if (_editing)
            {
                // En edición el borde sigue al editor (que crece con el texto) y lleva un halo suave.
                activeRect.Width = Math.Max(activeRect.Width, _editor.Width + 3);
                var halo = InsetStroke(activeRect, scale, 2);
                halo = new Rect(halo.X - 2, halo.Y - 2, halo.Width + 4, halo.Height + 4);
                ds.DrawRoundedRectangle(halo, 2, 2, Color.FromArgb(70, _p.Accent.R, _p.Accent.G, _p.Accent.B), 2);
            }
            ds.DrawRectangle(InsetStroke(activeRect, scale, 2), accent, 2);
        }

        // --- Controlador de relleno (esquina inferior derecha de la selección) ---
        if (!_editing && s2r < CellAddress.MaxRows - 1 && CellRect(new CellAddress(s2r, s2c)) is { } cornerCell)
        {
            float cx = MathF.Round((float)(cornerCell.X + cornerCell.Width) * scale) / scale + px / 2;
            float cy = MathF.Round((float)(cornerCell.Y + cornerCell.Height) * scale) / scale + px / 2;
            const float h = 3.5f;
            ds.FillRectangle(cx - h - 1, cy - h - 1, 2 * h + 2, 2 * h + 2, _p.Background);
            ds.FillRectangle(cx - h, cy - h, 2 * h, 2 * h, accent);
        }

        // --- Cabeceras de columna ---
        ds.FillRectangle(0, 0, width, HeaderHeight, _p.HeaderBg);
        foreach (var (col, x, w) in cols)
        {
            bool sel = col >= s1c && col <= s2c;
            if (sel) ds.FillRectangle(x, 0, w, HeaderHeight, headerSelBg);
            ds.DrawText(CellAddress.ColumnName(col), new Rect(x, 0, w, HeaderHeight), sel ? headerSelText : _p.HeaderText, _fmtHeader!);
            float xl = Snap(x + w);
            ds.DrawLine(xl, 0, xl, HeaderHeight, _p.Grid, px);
            if (sel) ds.DrawLine(x, HeaderHeight - 1, x + w, HeaderHeight - 1, accent, 2);
        }
        ds.DrawLine(0, Snap(HeaderHeight), width, Snap(HeaderHeight), _p.Grid, px);

        // --- Cabeceras de fila ---
        ds.FillRectangle(0, HeaderHeight, rhw, height - HeaderHeight, _p.HeaderBg);
        for (int i = 0; i < visRows; i++)
        {
            int r = _topRow + i;
            float y = HeaderHeight + i * RowHeight;
            bool sel = r >= s1r && r <= s2r;
            if (sel) ds.FillRectangle(0, y, rhw, RowHeight, headerSelBg);
            ds.DrawText((r + 1).ToString(), new Rect(0, y, rhw - 2, RowHeight), sel ? headerSelText : _p.HeaderText, _fmtHeader!);
            ds.DrawLine(0, Snap(y + RowHeight), rhw, Snap(y + RowHeight), _p.Grid, px);
            if (sel) ds.DrawLine(rhw - 1, y, rhw - 1, y + RowHeight, accent, 2);
        }
        ds.DrawLine(Snap(rhw), 0, Snap(rhw), height, _p.Grid, px);

        // Esquina
        ds.FillRectangle(0, 0, rhw, HeaderHeight, _p.HeaderBg);
        ds.FillGeometry(Microsoft.Graphics.Canvas.Geometry.CanvasGeometry.CreatePolygon(ds,
            [new Vector2(rhw - 4, 6), new Vector2(rhw - 4, HeaderHeight - 4), new Vector2(rhw - HeaderHeight + 8, HeaderHeight - 4)]),
            _p.Grid);
    }

    /// <summary>
    /// Rectángulo para un trazo de <paramref name="thickness"/> que cubre exactamente las líneas de cuadrícula
    /// del contorno y crece hacia dentro: nítido y sin invadir las celdas vecinas.
    /// </summary>
    private static Rect InsetStroke(Rect r, float scale, float thickness)
    {
        float l = MathF.Round((float)r.X * scale) / scale;
        float t = MathF.Round((float)r.Y * scale) / scale;
        float rr = (MathF.Round((float)(r.X + r.Width) * scale) + 1) / scale;
        float b = (MathF.Round((float)(r.Y + r.Height) * scale) + 1) / scale;
        float half = thickness / 2;
        return new Rect(l + half, t + half, Math.Max(0, rr - l - thickness), Math.Max(0, b - t - thickness));
    }

    private static string Clean(string text) =>
        text.Contains('\n') || text.Contains('\r') ? text.ReplaceLineEndings(" ") : text;

    private Rect? RangeRect(int r1, int c1, int r2, int c2, List<(int col, float x, float w)> cols, int visRows, float rhw)
    {
        int lastVisRow = _topRow + visRows - 1;
        if (r2 < _topRow || r1 > lastVisRow || cols.Count == 0) return null;
        if (c2 < cols[0].col || c1 > cols[^1].col) return null;
        float y1 = HeaderHeight + (Math.Max(r1, _topRow) - _topRow) * RowHeight;
        float y2 = HeaderHeight + (Math.Min(r2, lastVisRow + 1) - _topRow + 1) * RowHeight;
        float x1 = c1 < cols[0].col ? rhw : cols.First(c => c.col == c1).x;
        var last = c2 > cols[^1].col ? cols[^1] : cols.First(c => c.col == c2);
        float x2 = last.x + last.w;
        if (r1 < _topRow) y1 = HeaderHeight - 2;
        return new Rect(x1, y1, Math.Max(0, x2 - x1), Math.Max(0, y2 - y1));
    }

    // ================= Teclado =================

    private static bool IsDown(VirtualKey key) =>
        InputKeyboardSource.GetKeyStateForCurrentThread(key).HasFlag(CoreVirtualKeyStates.Down);

    private void OnKeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (_editing || _sheet is null) return;
        bool ctrl = IsDown(VirtualKey.Control);
        bool shift = IsDown(VirtualKey.Shift);
        bool handled = true;
        switch (e.Key)
        {
            case VirtualKey.Up: if (ctrl) Jump(-1, 0, shift); else Move(-1, 0, shift); break;
            case VirtualKey.Down: if (ctrl) Jump(1, 0, shift); else Move(1, 0, shift); break;
            case VirtualKey.Left: if (ctrl) Jump(0, -1, shift); else Move(0, -1, shift); break;
            case VirtualKey.Right: if (ctrl) Jump(0, 1, shift); else Move(0, 1, shift); break;
            case VirtualKey.Tab: Move(0, shift ? -1 : 1, false); break;
            case VirtualKey.Enter: Move(shift ? -1 : 1, 0, false); break;
            case VirtualKey.PageDown: Move(FullyVisibleRows, 0, shift); break;
            case VirtualKey.PageUp: Move(-FullyVisibleRows, 0, shift); break;
            case VirtualKey.Home:
                if (ctrl) MoveTo(new CellAddress(0, 0), shift);
                else MoveTo(new CellAddress(shift ? _extent.Row : _active.Row, 0), shift);
                break;
            case VirtualKey.End:
                if (ctrl) MoveTo(new CellAddress(Math.Max(0, _sheet.RowCount - 1), Math.Max(0, _sheet.ColumnCount - 1)), shift);
                else handled = false;
                break;
            case VirtualKey.F2: BeginEdit(); break;
            case VirtualKey.Delete: ClearSelection(); break;
            case VirtualKey.Back: BeginEdit("", byTyping: true); break;
            case VirtualKey.A when ctrl: SelectAll(); break;
            case VirtualKey.Escape:
                if (_copyRange is not null) ClearCopyRange();
                else handled = false;
                break;
            default: handled = false; break;
        }
        if (handled) e.Handled = true;
    }

    private void OnCharacterReceived(UIElement sender, CharacterReceivedRoutedEventArgs e)
    {
        if (_editing || _sheet is null) return;
        if (e.Character < ' ' || IsDown(VirtualKey.Control) && !IsDown(VirtualKey.Menu)) return;
        e.Handled = true;
        BeginEdit(e.Character.ToString(), byTyping: true);
    }

    private void Editor_PreviewKeyDown(object sender, KeyRoutedEventArgs e)
    {
        bool shift = IsDown(VirtualKey.Shift);
        switch (e.Key)
        {
            case VirtualKey.Enter:
                if (IsDown(VirtualKey.Menu))
                {
                    // Alt+Intro: salto de línea dentro de la celda.
                    int pos = _editor.SelectionStart;
                    _editor.Text = _editor.Text.Insert(pos, "\n");
                    _editor.SelectionStart = pos + 1;
                }
                else CommitEdit(shift ? -1 : 1, 0);
                e.Handled = true;
                break;
            case VirtualKey.Tab:
                CommitEdit(0, shift ? -1 : 1);
                e.Handled = true;
                break;
            case VirtualKey.Escape:
                CancelEdit();
                e.Handled = true;
                break;
            case VirtualKey.Up or VirtualKey.Down or VirtualKey.Left or VirtualKey.Right when _editByTyping:
                int dr = e.Key == VirtualKey.Up ? -1 : e.Key == VirtualKey.Down ? 1 : 0;
                int dc = e.Key == VirtualKey.Left ? -1 : e.Key == VirtualKey.Right ? 1 : 0;
                CommitEdit(dr, dc);
                e.Handled = true;
                break;
        }
    }

    private void Editor_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (_suppressEditorEvents || !_editing) return;
        PositionEditor();
        EditTextChanged?.Invoke(this, _editor.Text);
    }

    private void PositionEditor()
    {
        var rect = CellRect(_editCell);
        if (rect is not { } r)
        {
            _editor.Opacity = 0;
            return;
        }
        _editor.Opacity = 1;
        double needed = MeasureText(Clean(_editor.Text)) + 16;
        double maxW = Math.Max(r.Width, _canvas.ActualWidth - r.X - 4);
        // Dentro del borde de 2 px de la celda activa.
        Canvas.SetLeft(_editor, r.X + 2);
        Canvas.SetTop(_editor, r.Y + 2);
        _editor.Width = Math.Max(r.Width - 3, Math.Min(needed, maxW));
        _editor.Height = r.Height - 3;
        _canvas.Invalidate();
    }

    // ================= Movimiento y selección =================

    private void OnSelectionChanged()
    {
        UpdateScrollBars();
        _canvas.Invalidate();
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    private void Move(int dRow, int dCol, bool extend)
    {
        var from = extend ? _extent : _active;
        MoveTo(new CellAddress(Math.Clamp(from.Row + dRow, 0, CellAddress.MaxRows - 1),
                               Math.Clamp(from.Col + dCol, 0, CellAddress.MaxColumns - 1)), extend);
    }

    private void MoveTo(CellAddress target, bool extend)
    {
        if (extend) _extent = target;
        else _active = _anchor = _extent = target;
        EnsureVisible(target);
        OnSelectionChanged();
    }

    private bool HasValue(int r, int c) => _sheet!.GetRaw(r, c) is not null;

    /// <summary>Ctrl+flecha: salta al borde del bloque de datos.</summary>
    private void Jump(int dRow, int dCol, bool extend)
    {
        var from = extend ? _extent : _active;
        int r = from.Row, c = from.Col;
        int maxR = Math.Max(_sheet!.RowCount - 1, r), maxC = Math.Max(_sheet.ColumnCount - 1, c);
        bool In(int rr, int cc) => rr >= 0 && cc >= 0 && rr <= maxR && cc <= maxC;
        int nr = r + dRow, nc = c + dCol;
        if (!In(nr, nc)) return;
        if (HasValue(r, c) && HasValue(nr, nc))
        {
            while (In(nr + dRow, nc + dCol) && HasValue(nr + dRow, nc + dCol)) { nr += dRow; nc += dCol; }
        }
        else
        {
            while (In(nr, nc) && !HasValue(nr, nc)) { nr += dRow; nc += dCol; }
            if (!In(nr, nc)) { nr -= dRow; nc -= dCol; }
        }
        MoveTo(new CellAddress(nr, nc), extend);
    }

    private void SelectAll()
    {
        if (_sheet is null) return;
        _anchor = new CellAddress(0, 0);
        _extent = new CellAddress(Math.Max(0, _sheet.RowCount - 1), Math.Max(0, _sheet.ColumnCount - 1));
        _active = _anchor;
        OnSelectionChanged();
    }

    private void ClearSelection()
    {
        if (_sheet is null) return;
        ClearCopyRange();
        var (r1, c1, r2, c2) = UsedSelection;
        var list = new List<(int, int, string?)>();
        for (int r = r1; r <= r2; r++)
            for (int c = c1; c <= c2; c++)
                if (_sheet.GetRaw(r, c) is not null) list.Add((r, c, null));
        if (list.Count > 0) CellsEdited?.Invoke(this, list);
    }

    // ================= Ratón =================

    private void Canvas_PointerPressed(object sender, PointerRoutedEventArgs e)
    {
        if (_sheet is null) return;
        var pt = e.GetCurrentPoint(_canvas);
        if (!pt.Properties.IsLeftButtonPressed && !pt.Properties.IsRightButtonPressed) return;
        if (_editing) CommitEdit(0, 0);
        FocusGrid();
        bool shift = IsDown(VirtualKey.Shift);
        var hit = HitTest(pt.Position);
        bool left = pt.Properties.IsLeftButtonPressed;

        if (hit.area == HitArea.ColumnHeader && hit.resizeCol >= 0 && left)
        {
            _drag = DragMode.Resize;
            _resizeCol = hit.resizeCol;
            _resizeStartX = pt.Position.X;
            _resizeStartWidth = ColWidth(hit.resizeCol);
            _canvas.CapturePointer(e.Pointer);
            e.Handled = true;
            return;
        }

        switch (hit.area)
        {
            case HitArea.Corner:
                SelectAll();
                break;
            case HitArea.ColumnHeader when hit.col >= 0:
                if (shift) _extent = new CellAddress(CellAddress.MaxRows - 1, hit.col);
                else
                {
                    _active = new CellAddress(_topRow, hit.col);
                    _anchor = new CellAddress(0, hit.col);
                    _extent = new CellAddress(CellAddress.MaxRows - 1, hit.col);
                }
                _drag = left ? DragMode.Columns : DragMode.None;
                OnSelectionChanged();
                break;
            case HitArea.RowHeader when hit.row >= 0:
                if (shift) _extent = new CellAddress(hit.row, CellAddress.MaxColumns - 1);
                else
                {
                    _active = new CellAddress(hit.row, _leftCol);
                    _anchor = new CellAddress(hit.row, 0);
                    _extent = new CellAddress(hit.row, CellAddress.MaxColumns - 1);
                }
                _drag = left ? DragMode.Rows : DragMode.None;
                OnSelectionChanged();
                break;
            case HitArea.Cell:
            {
                var a = new CellAddress(hit.row, hit.col);
                var (r1, c1, r2, c2) = Selection;
                bool insideSel = a.Row >= r1 && a.Row <= r2 && a.Col >= c1 && a.Col <= c2;
                if (!left && insideSel) break; // clic derecho dentro de la selección: la conserva
                if (shift) _extent = a;
                else _active = _anchor = _extent = a;
                _drag = left ? DragMode.Cells : DragMode.None;
                OnSelectionChanged();
                break;
            }
        }
        if (_drag != DragMode.None) _canvas.CapturePointer(e.Pointer);
        e.Handled = true;
    }

    private void Canvas_PointerMoved(object sender, PointerRoutedEventArgs e)
    {
        if (_sheet is null) return;
        var pos = e.GetCurrentPoint(_canvas).Position;

        if (_drag == DragMode.Resize)
        {
            double w = Math.Max(12, _resizeStartWidth + pos.X - _resizeStartX);
            _sheet.SetColumnWidth(_resizeCol, w);
            if (_wb is not null) _wb.IsModified = true;
            _canvas.Invalidate();
            return;
        }

        if (_drag == DragMode.None)
        {
            var hover = HitTest(pos);
            ProtectedCursor = hover.area == HitArea.ColumnHeader && hover.resizeCol >= 0
                ? InputSystemCursor.Create(InputSystemCursorShape.SizeWestEast)
                : null;
            return;
        }

        // Auto-scroll al arrastrar fuera de la vista.
        if (pos.Y > _canvas.ActualHeight) ScrollBy(1, 0);
        else if (pos.Y < HeaderHeight && _topRow > 0 && _drag != DragMode.Columns) ScrollBy(-1, 0);
        if (pos.X > _canvas.ActualWidth) ScrollBy(0, 1);
        else if (pos.X < RowHeaderWidth && _leftCol > 0 && _drag != DragMode.Rows) ScrollBy(0, -1);

        var clamped = new Point(Math.Clamp(pos.X, RowHeaderWidth + 1, Math.Max(RowHeaderWidth + 1, _canvas.ActualWidth - 1)),
                                Math.Clamp(pos.Y, HeaderHeight + 1, Math.Max(HeaderHeight + 1, _canvas.ActualHeight - 1)));
        var hit = HitTest(clamped);
        if (hit.row < 0 || hit.col < 0) return;
        var newExtent = _drag switch
        {
            DragMode.Columns => new CellAddress(CellAddress.MaxRows - 1, hit.col),
            DragMode.Rows => new CellAddress(hit.row, CellAddress.MaxColumns - 1),
            _ => new CellAddress(hit.row, hit.col),
        };
        if (newExtent != _extent)
        {
            _extent = newExtent;
            OnSelectionChanged();
        }
    }

    private void Canvas_PointerReleased(object sender, PointerRoutedEventArgs e)
    {
        _drag = DragMode.None;
        _canvas.ReleasePointerCapture(e.Pointer);
    }

    private void Canvas_PointerWheelChanged(object sender, PointerRoutedEventArgs e)
    {
        var props = e.GetCurrentPoint(_canvas).Properties;
        int delta = props.MouseWheelDelta;
        int steps = Math.Max(1, Math.Abs(delta) / 40) * Math.Sign(-delta);
        if (props.IsHorizontalMouseWheel) ScrollBy(0, Math.Sign(delta));
        else if (IsDown(VirtualKey.Shift)) ScrollBy(0, Math.Sign(steps));
        else ScrollBy(steps, 0);
        e.Handled = true;
    }

    private void Canvas_DoubleTapped(object sender, DoubleTappedRoutedEventArgs e)
    {
        if (_sheet is null) return;
        var hit = HitTest(e.GetPosition(_canvas));
        if (hit.area == HitArea.ColumnHeader && hit.resizeCol >= 0)
        {
            AutoFitColumn(_sheet, hit.resizeCol, 5000, markDirty: true);
            _canvas.Invalidate();
        }
        else if (hit.area == HitArea.Cell)
        {
            BeginEdit();
        }
        e.Handled = true;
    }

    // ================= Ancho automático =================

    private void AutoFitAll(Sheet sheet)
    {
        if (_wb is null) return;
        for (int c = 0; c < Math.Min(sheet.ColumnCount, 200); c++) AutoFitColumn(sheet, c, 300, markDirty: false);
    }

    private void AutoFitColumn(Sheet sheet, int col, int maxRows, bool markDirty)
    {
        if (_wb is null) return;
        if (_fmtLeft is null) CreateFormats();
        float max = 0;
        // Primeras filas y también las últimas (los valores suelen crecer hacia el final).
        int rows = Math.Min(sheet.RowCount, maxRows);
        var sample = Enumerable.Range(0, rows);
        if (sheet.RowCount > rows)
            sample = sample.Concat(Enumerable.Range(Math.Max(rows, sheet.RowCount - 100), Math.Min(100, sheet.RowCount - rows)));
        foreach (int r in sample)
        {
            var t = _wb.GetDisplayText(sheet, r, col);
            if (t.Length == 0) continue;
            max = Math.Max(max, MeasureText(Clean(t)));
        }
        double w = Math.Clamp(max + 14, 48, markDirty ? 1000 : 320);
        if (markDirty) sheet.SetColumnWidth(col, w);
        else if (Math.Abs(w - Sheet.DefaultColumnWidth) > 2) sheet.ColumnWidths[col] = w;
    }
}
