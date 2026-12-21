using System.Globalization;
using System.Text;
using Microsoft.UI.Dispatching;
using Microsoft.UI.Text;
using Microsoft.UI.Windowing;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Controls.Primitives;
using Microsoft.UI.Xaml.Input;
using Microsoft.UI.Composition;
using Microsoft.UI.Xaml.Hosting;
using Microsoft.UI.Xaml.Media;
using System.Numerics;
using Microsoft.UI.Xaml.Shapes;
using SimpleDocs.Core;
using SimpleDocs.Core.Printing;
using SimpleOffice.Common;
using SimpleOffice.Localization;
using Windows.ApplicationModel.DataTransfer;
using Windows.Storage;
using Windows.System;
using DispatcherQueueTimer = Microsoft.UI.Dispatching.DispatcherQueueTimer;
using DispatcherQueuePriority = Microsoft.UI.Dispatching.DispatcherQueuePriority;
using Windows.UI;
using WinRT.Interop;

namespace SimpleDocs.App;

public sealed partial class DocsWindow : Window
{
    private const string AppName = "simpleDocs";

    private static readonly string[] Fonts =
    [
        "Arial", "Calibri", "Cambria", "Candara", "Comic Sans MS", "Consolas", "Constantia", "Corbel",
        "Courier New", "Georgia", "Palatino Linotype", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana",
    ];
    private static readonly double[] Sizes = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36, 48, 72];

    private static readonly Color[] TextColors =
    [
        C(0, 0, 0), C(64, 64, 64), C(128, 128, 128), C(192, 0, 0), C(255, 0, 0), C(255, 140, 0), C(191, 143, 0), C(0, 176, 80),
        C(0, 112, 60), C(0, 176, 240), C(0, 112, 192), C(0, 32, 96), C(112, 48, 160), C(199, 21, 133), C(139, 69, 19), C(47, 84, 150),
    ];
    private static readonly Color[] HighlightColors =
    [
        C(255, 255, 0), C(0, 255, 0), C(0, 255, 255), C(255, 0, 255), C(255, 192, 0), C(255, 153, 153),
        C(153, 204, 255), C(204, 255, 204), C(211, 211, 211), C(255, 229, 153),
    ];

    private static Color C(byte r, byte g, byte b) => Color.FromArgb(255, r, g, b);

    private string? _path;
    private DocFormat _format = DocFormat.Docx;
    private bool _isNew = true;
    private bool _modified;
    private bool _loading;
    private bool _updatingUi;
    private bool _busy;
    private bool _forceClose;
    private Color _textColor = C(192, 0, 0);
    private Color _highlightColor = C(255, 255, 0);
    private readonly DispatcherQueueTimer _countTimer;

    private RichEditTextDocument Doc => Editor.Document;

    public DocsWindow(string? initialPath, string? exportPdfTo = null)
    {
        InitializeComponent();
        WindowSetup.Apply(this, AppTitleBar, "simpleDocs.ico", 1180, 860);
        AppWindow.Closing += AppWindow_Closing;

        Editor.Language = Loc.DocumentLanguageTag;   // idioma del corrector ortográfico
        LanguageMenu.Populate(LanguageMenuFlyout, () => Root.XamlRoot);
        foreach (var item in SpacingMenu.Items.OfType<RadioMenuFlyoutItem>())
            item.Text = double.Parse((string)item.Tag, CultureInfo.InvariantCulture).ToString("0.0#", CultureInfo.CurrentCulture);
        foreach (var f in Fonts) FontBox.Items.Add(f);
        foreach (var s in Sizes) SizeBox.Items.Add(FormatSize(s));
        BuildPalette(ColorFlyout, TextColors, Loc.T("Docs.Color.Auto"), c => { if (c is { } col) { _textColor = col; ColorSwatch.Fill = new SolidColorBrush(col); } ApplyTextColor(c); });
        BuildPalette(HighlightFlyout, HighlightColors, Loc.T("Docs.Highlight.None"), c => { if (c is { } col) { _highlightColor = col; HighlightSwatch.Fill = new SolidColorBrush(col); } ApplyHighlight(c); });

        SpacingMenu.Opening += (_, _) => SyncSpacingMenu();
        AttachPageShadow();

        _countTimer = DispatcherQueue.CreateTimer();
        _countTimer.Interval = TimeSpan.FromMilliseconds(300);
        _countTimer.IsRepeating = false;
        _countTimer.Tick += (_, _) => UpdateCounts();

        // Ctrl+rueda llega al ScrollViewer exterior aunque el puntero esté sobre el editor.
        Editor.AddHandler(UIElement.PointerWheelChangedEvent, new PointerEventHandler(Editor_PointerWheelChanged), true);
        Editor.AddHandler(UIElement.KeyDownEvent, new KeyEventHandler(Editor_KeyDown), true);

        NewDocument();
        Root.Loaded += async (_, _) =>
        {
            if (initialPath is not null) await OpenPathAsync(initialPath);
            if (exportPdfTo is not null) { await ExportFromCommandLineAsync(initialPath, exportPdfTo); return; }
            Editor.Focus(FocusState.Programmatic);
        };
    }

    /// <summary>
    /// Sombra de papel bajo el folio: una sombra corta y nítida más otra amplia y difusa.
    /// Se dibuja en un visual de composición del mismo tamaño que la página, así acompaña al zoom.
    /// </summary>
    private void AttachPageShadow()
    {
        var compositor = ElementCompositionPreview.GetElementVisual(PageShadowHost).Compositor;
        var container = compositor.CreateContainerVisual();
        SpriteVisual Layer(float blur, float opacity, float offsetY)
        {
            var shadow = compositor.CreateDropShadow();
            shadow.BlurRadius = blur;
            shadow.Opacity = opacity;
            shadow.Offset = new Vector3(0, offsetY, 0);
            shadow.Color = Microsoft.UI.Colors.Black;
            var sprite = compositor.CreateSpriteVisual();
            sprite.Shadow = shadow;
            container.Children.InsertAtTop(sprite);
            return sprite;
        }
        var near = Layer(3, 0.14f, 1);
        var far = Layer(24, 0.2f, 8);
        ElementCompositionPreview.SetElementChildVisual(PageShadowHost, container);
        Page.SizeChanged += (_, e) =>
        {
            var size = new Vector2((float)e.NewSize.Width, (float)e.NewSize.Height);
            container.Size = near.Size = far.Size = size;
        };
    }

    // ================= Documento =================

    private string DisplayName => _path is null ? Loc.T("Docs.DefaultName") : System.IO.Path.GetFileName(_path);

    private void NewDocument()
    {
        LoadModel(TextDocument.FromPlainText(""));
        _path = null;
        _format = DocFormat.Docx;
        _isNew = true;
        Notice.IsOpen = false;
        SetModified(false);
        UpdateFileInfo();
    }

    private void LoadModel(TextDocument model)
    {
        _loading = true;
        try { EditorBridge.Load(Doc, model); }
        finally { EndLoading(); }
    }

    private void LoadRtf(string rtf)
    {
        _loading = true;
        try
        {
            EditorBridge.SetDefaults(Doc);
            Doc.SetText(TextSetOptions.FormatRtf, rtf);
            Doc.Selection.SetRange(0, 0);
            Doc.ClearUndoRedoHistory();
        }
        finally { EndLoading(); }
    }

    /// <summary>Los eventos del editor pueden llegar después de cargar: se ignoran hasta que se vacía la cola.</summary>
    private void EndLoading()
    {
        DispatcherQueue.TryEnqueue(DispatcherQueuePriority.Low, () =>
        {
            _loading = false;
            SetModified(false);
            UpdateUndoButtons();
            UpdateCounts();
            UpdateFormatState();
        });
    }

    private void SetModified(bool modified)
    {
        _modified = modified;
        UpdateTitle();
    }

    private void UpdateTitle()
    {
        var mark = _modified ? " •" : "";
        Title = $"{DisplayName}{mark} — {AppName}";
        TitleText.Text = Title;
    }

    private void UpdateFileInfo()
    {
        FileInfo.Text = _isNew ? Loc.T("Common.NewDocument") : _format switch
        {
            DocFormat.Docx => Loc.T("Docs.Info.Docx"),
            DocFormat.Odt => Loc.T("Docs.Info.Odt"),
            DocFormat.Doc => Loc.T("Docs.Info.Doc"),
            DocFormat.Rtf => Loc.T("Docs.Info.Rtf"),
            _ => Loc.T("Docs.Info.Txt"),
        };
    }

    private void ShowNotice(string title, string message, InfoBarSeverity severity = InfoBarSeverity.Warning,
        (string label, Action action)? button = null)
    {
        if (button is { } b)
        {
            var btn = new Button { Content = b.label };
            btn.Click += (_, _) => b.action();
            Notice.ActionButton = btn;
        }
        else Notice.ActionButton = null;
        Notice.Title = title;
        Notice.Message = message;
        Notice.Severity = severity;
        Notice.IsOpen = true;
    }

    // ================= Abrir / guardar =================

    private async void New_Click(object sender, RoutedEventArgs e)
    {
        if (!await ConfirmDiscardAsync()) return;
        NewDocument();
        Editor.Focus(FocusState.Programmatic);
    }

    private async void Open_Click(object sender, RoutedEventArgs e)
    {
        if (!await ConfirmDiscardAsync()) return;
        var path = await FilePickers.OpenAsync(this, DocumentFile.OpenExtensions);
        if (path is not null) await OpenPathAsync(path);
    }

    public async Task OpenPathAsync(string path)
    {
        if (_busy) return;
        try
        {
            SetBusy(true, Loc.T("Common.Opening", System.IO.Path.GetFileName(path)));
            var format = await Task.Run(() => DocumentFile.DetectFormat(path));
            TextDocument? model = null;
            string? rtf = null;
            if (format == DocFormat.Rtf)
                rtf = await Task.Run(() => File.ReadAllText(path, Encoding.Latin1));
            else
            {
                model = await Task.Run(() => DocumentFile.Read(path, format));
                if (!await ImageImport.PrepareAsync(model)) model.LostFeatures.Add(LostFeature.Images);
            }

            if (rtf is not null) LoadRtf(rtf);
            else LoadModel(model!);

            _path = path;
            _format = format;
            _isNew = false;
            UpdateFileInfo();
            Notice.IsOpen = false;
            if (format == DocFormat.Doc)
                ShowNotice(Loc.T("Docs.Notice.Doc.Title"),
                    Loc.T("Docs.Notice.Doc.Body"),
                    InfoBarSeverity.Informational);
            else if (model is { LostFeatures.Count: > 0 })
                ShowNotice(Loc.T("Docs.Notice.Simplified.Title"),
                    Loc.T("Docs.Notice.Simplified.Body", string.Join(Loc.T("Docs.Join"), model.LostFeatures.Select(f => Loc.T(f)))));
            Editor.Focus(FocusState.Programmatic);
        }
        catch (Exception ex)
        {
            ShowError(Loc.T("Common.OpenFailed", System.IO.Path.GetFileName(path)), ex);
        }
        finally
        {
            SetBusy(false);
        }
        UpdateTitle();
    }

    private async void Save_Click(object sender, RoutedEventArgs e) => await SaveAsync(saveAs: false);
    private async void SaveAs_Click(object sender, RoutedEventArgs e) => await SaveAsync(saveAs: true);

    /// <returns>true si se ha guardado.</returns>
    private async Task<bool> SaveAsync(bool saveAs)
    {
        if (_busy) return false;
        string? path = _path;
        var format = _format;
        if (saveAs || path is null || _isNew || format == DocFormat.Doc)
        {
            path = await PickSavePathAsync();
            if (path is null) return false;
            format = DocumentFile.FormatFromPath(path);
            if (format == DocFormat.Doc) { path = System.IO.Path.ChangeExtension(path, ".docx"); format = DocFormat.Docx; }
            if (format == DocFormat.Txt && _format != DocFormat.Txt)
            {
                var ok = await Dialogs.AskAsync(Root.XamlRoot, Loc.T("Docs.SaveTxt.Title"),
                    Loc.T("Docs.SaveTxt.Body"),
                    Loc.T("Common.Save"), null, Loc.T("Common.Cancel"));
                if (ok != ContentDialogResult.Primary) return false;
            }
        }

        try
        {
            SetBusy(true, Loc.T("Common.Saving"));
            if (format == DocFormat.Rtf)
            {
                Doc.GetText(TextGetOptions.FormatRtf, out var rtf);
                await Task.Run(() => DocumentFile.WriteText(rtf, path, Encoding.Latin1));
            }
            else
            {
                var model = EditorBridge.Read(Doc);
                await Task.Run(() => DocumentFile.Write(model, path, format));
            }
            _path = path;
            _format = format;
            _isNew = false;
            SetModified(false);
            UpdateFileInfo();
            if (Notice.Severity == InfoBarSeverity.Informational) Notice.IsOpen = false;
            return true;
        }
        catch (Exception ex)
        {
            ShowError(Loc.T("Docs.SaveFailed"), ex);
            return false;
        }
        finally
        {
            SetBusy(false);
        }
    }

    private Task<string?> PickSavePathAsync()
    {
        (string, string[]) docx = (Loc.T("Docs.Filter.Docx"), [".docx"]), odt = (Loc.T("Docs.Filter.Odt"), [".odt"]),
            rtf = (Loc.T("Docs.Filter.Rtf"), [".rtf"]), txt = (Loc.T("Docs.Filter.Txt"), [".txt"]);
        var choices = _format switch
        {
            DocFormat.Odt => new[] { odt, docx, rtf, txt },
            DocFormat.Rtf when !_isNew => new[] { rtf, docx, odt, txt },
            DocFormat.Txt when !_isNew => new[] { txt, docx, odt, rtf },
            _ => new[] { docx, odt, rtf, txt },
        };
        var name = _path is null ? Loc.T("Docs.DefaultName") : System.IO.Path.GetFileNameWithoutExtension(_path);
        return FilePickers.SaveAsync(this, choices, name);
    }

    private async Task<bool> ConfirmDiscardAsync()
    {
        if (!_modified) return true;
        var result = await Dialogs.AskSaveChangesAsync(Root.XamlRoot, AppName, DisplayName);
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
        if (!_modified && !_busy) return;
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
        BusyText.Text = text;
        BusyOverlay.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
        Toolbar.IsEnabled = FormatBar.IsEnabled = !busy;
    }

    // ================= Imprimir / PDF =================

    private string DocumentTitle => System.IO.Path.GetFileNameWithoutExtension(DisplayName);

    private string GetRtf()
    {
        Doc.GetText(TextGetOptions.FormatRtf, out var rtf);
        return rtf;
    }

    private async void Print_Click(object sender, RoutedEventArgs e)
    {
        if (_busy) return;
        IntPtr? hdc;
        try { hdc = RtfPrinter.ShowPrintDialog(WindowNative.GetWindowHandle(this)); }
        catch (Exception ex) { ShowError(Loc.T("Docs.Print.Cant"), ex); return; }
        if (hdc is null) return;

        try
        {
            SetBusy(true, Loc.T("Docs.Print.Busy"));
            int pages = await RtfPrinter.PrintAsync(hdc.Value, GetRtf(), DocumentTitle);
            ShowNotice(Loc.T("Docs.Print.Sent"), Loc.Plural("Docs.Pages", pages), InfoBarSeverity.Success);
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) { ShowError(Loc.T("Docs.Print.Failed"), ex); }
        finally { SetBusy(false); }
    }

    private async void ExportPdf_Click(object sender, RoutedEventArgs e)
    {
        if (_busy) return;
        var path = await FilePickers.SaveAsync(this, [(Loc.T("Docs.Filter.Pdf"), [".pdf"])], DocumentTitle);
        if (path is null) return;
        try
        {
            SetBusy(true, Loc.T("Docs.Pdf.Busy"));
            int pages = await RtfPrinter.ExportPdfAsync(GetRtf(), path, DocumentTitle);
            ShowNotice(Loc.T("Docs.Pdf.Created"), Loc.T("Docs.Pdf.CreatedBody", System.IO.Path.GetFileName(path), Loc.Plural("Docs.Pages", pages)),
                InfoBarSeverity.Success, (Loc.T("Common.Open"), () => OpenWithShell(path)));
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) { ShowError(Loc.T("Docs.Pdf.Failed"), ex); }
        finally { SetBusy(false); }
    }

    /// <summary>Modo línea de comandos: exporta el documento abierto y cierra la app (código 0 = bien).</summary>
    private async Task ExportFromCommandLineAsync(string? source, string pdfPath)
    {
        int code = 1;
        try
        {
            if (source is not null && _path == source)
            {
                await RtfPrinter.ExportPdfAsync(GetRtf(), pdfPath, DocumentTitle);
                code = 0;
            }
        }
        catch (Exception) { code = 1; }
        Environment.Exit(code);
    }

    private void OpenWithShell(string path)
    {
        try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true }); }
        catch (Exception ex) { ShowError(Loc.T("Docs.OpenFileFailed"), ex); }
    }

    // ================= Arrastrar y soltar =================

    // Un documento se abre; las imágenes se insertan donde está el cursor.
    private async void Root_DragOver(object sender, DragEventArgs e)
    {
        if (!e.DataView.Contains(StandardDataFormats.StorageItems)) return;
        var deferral = e.GetDeferral();
        try
        {
            var items = await e.DataView.GetStorageItemsAsync();
            bool images = items.OfType<StorageFile>().Any(f => ImageImport.IsImageFile(f.Path));
            e.AcceptedOperation = DataPackageOperation.Copy;
            e.DragUIOverride.Caption = images ? Loc.T("Docs.Image.DragInsert") : Loc.T("Common.DragOpen", AppName);
        }
        finally { deferral.Complete(); }
    }

    private async void Root_Drop(object sender, DragEventArgs e)
    {
        if (!e.DataView.Contains(StandardDataFormats.StorageItems)) return;
        var items = (await e.DataView.GetStorageItemsAsync()).OfType<StorageFile>().ToList();
        var images = items.Where(f => ImageImport.IsImageFile(f.Path)).Select(f => f.Path).ToList();
        if (images.Count > 0)
        {
            await InsertImagesAsync(images);
            return;
        }
        var file = items.FirstOrDefault(f =>
            DocumentFile.OpenExtensions.Contains(System.IO.Path.GetExtension(f.Path).ToLowerInvariant()));
        if (file is null) return;
        if (!await ConfirmDiscardAsync()) return;
        await OpenPathAsync(file.Path);
    }

    // ================= Editor =================

    private void Editor_TextChanging(RichEditBox sender, RichEditBoxTextChangingEventArgs args)
    {
        if (_loading) return;
        if (!_modified) SetModified(true);
    }

    private void Editor_TextChanged(object sender, RoutedEventArgs e)
    {
        if (_loading) return;
        UpdateUndoButtons();
        _countTimer.Stop();
        _countTimer.Start();
    }

    private void Editor_SelectionChanged(object sender, RoutedEventArgs e)
    {
        if (_loading) return;
        UpdateFormatState();
        UpdateUndoButtons();
    }

    private void Editor_KeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (e.Key == VirtualKey.Escape && FindBar.Visibility == Visibility.Visible)
        {
            CloseFind();
            e.Handled = true;
        }
    }

    private void Editor_PointerWheelChanged(object sender, PointerRoutedEventArgs e)
    {
        if ((e.KeyModifiers & VirtualKeyModifiers.Control) == 0) return;
        var delta = e.GetCurrentPoint(Editor).Properties.MouseWheelDelta;
        SetZoom(PageScroller.ZoomFactor * (delta > 0 ? 1.1f : 1 / 1.1f));
        e.Handled = true;
    }

    private void UpdateUndoButtons()
    {
        UndoButton.IsEnabled = Doc.CanUndo();
        RedoButton.IsEnabled = Doc.CanRedo();
    }

    private void UpdateCounts()
    {
        Doc.GetText(TextGetOptions.None, out var text);
        int chars = 0;
        foreach (var ch in text) if (ch is not ('\r' or '\n' or '\v' or '\uFFFC')) chars++;
        int words = TextDocument.CountWords(text);
        CountText.Text = Loc.T("Docs.Status.Counts", Loc.Plural("Docs.Words", words), chars);
    }

    private void Undo_Click(object sender, RoutedEventArgs e) { Doc.Undo(); UpdateUndoButtons(); Editor.Focus(FocusState.Programmatic); }
    private void Redo_Click(object sender, RoutedEventArgs e) { Doc.Redo(); UpdateUndoButtons(); Editor.Focus(FocusState.Programmatic); }
    private void Cut_Click(object sender, RoutedEventArgs e) { Doc.Selection.Cut(); Editor.Focus(FocusState.Programmatic); }
    private void Copy_Click(object sender, RoutedEventArgs e) { Doc.Selection.Copy(); Editor.Focus(FocusState.Programmatic); }
    private void Paste_Click(object sender, RoutedEventArgs e) { Doc.Selection.Paste(0); Editor.Focus(FocusState.Programmatic); }

    // ================= Formato: estado de la barra =================

    private void UpdateFormatState()
    {
        _updatingUi = true;
        try
        {
            var sel = Doc.Selection;
            var cf = sel.CharacterFormat;
            BoldButton.IsChecked = cf.Bold == FormatEffect.On;
            ItalicButton.IsChecked = cf.Italic == FormatEffect.On;
            UnderlineButton.IsChecked = cf.Underline is not (UnderlineType.None or UnderlineType.Undefined);
            StrikeButton.IsChecked = cf.Strikethrough == FormatEffect.On;

            var name = cf.Name;
            if (string.IsNullOrEmpty(name)) { FontBox.SelectedIndex = -1; FontBox.Text = ""; }
            else if (Fonts.Contains(name)) FontBox.SelectedItem = name;
            else { FontBox.SelectedIndex = -1; FontBox.Text = name; }

            var size = cf.Size;
            var sizeText = size > 0 && size < 2000 ? FormatSize(size) : "";
            if (SizeBox.Items.Contains(sizeText)) SizeBox.SelectedItem = sizeText;
            else { SizeBox.SelectedIndex = -1; SizeBox.Text = sizeText; }

            var pf = sel.ParagraphFormat;
            var align = pf.Alignment;
            AlignLeftButton.IsChecked = align == ParagraphAlignment.Left;
            AlignCenterButton.IsChecked = align == ParagraphAlignment.Center;
            AlignRightButton.IsChecked = align == ParagraphAlignment.Right;
            AlignJustifyButton.IsChecked = align == ParagraphAlignment.Justify;
            var list = pf.ListType;
            BulletsButton.IsChecked = list == MarkerType.Bullet;
            NumberingButton.IsChecked = list is not (MarkerType.None or MarkerType.Undefined or MarkerType.Bullet);
            StyleBox.SelectedIndex = pf.Style switch
            {
                ParagraphStyle.Heading1 => 1,
                ParagraphStyle.Heading2 => 2,
                ParagraphStyle.Heading3 => 3,
                ParagraphStyle.Undefined => -1,
                _ => 0,
            };
        }
        finally
        {
            _updatingUi = false;
        }
    }

    private static string FormatSize(double size) =>
        (Math.Round(size * 2) / 2).ToString("0.#", CultureInfo.CurrentCulture);

    /// <summary>Aplica un cambio como un único paso de deshacer y devuelve el foco al texto.</summary>
    private void Apply(Action action)
    {
        if (_loading) return;
        Doc.BeginUndoGroup();
        try { action(); }
        finally { Doc.EndUndoGroup(); }
        SetModified(true);
        UpdateFormatState();
        UpdateUndoButtons();
        Editor.Focus(FocusState.Programmatic);
        // El editor actualiza el formato de la selección de forma diferida.
        DispatcherQueue.TryEnqueue(DispatcherQueuePriority.Low, UpdateFormatState);
    }

    // ================= Formato de caracteres =================

    private void Bold_Click(object sender, RoutedEventArgs e) => Apply(() => Doc.Selection.CharacterFormat.Bold = FormatEffect.Toggle);
    private void Italic_Click(object sender, RoutedEventArgs e) => Apply(() => Doc.Selection.CharacterFormat.Italic = FormatEffect.Toggle);
    private void Strike_Click(object sender, RoutedEventArgs e) => Apply(() => Doc.Selection.CharacterFormat.Strikethrough = FormatEffect.Toggle);

    private void Underline_Click(object sender, RoutedEventArgs e) => Apply(() =>
    {
        var cf = Doc.Selection.CharacterFormat;
        cf.Underline = cf.Underline is UnderlineType.None or UnderlineType.Undefined ? UnderlineType.Single : UnderlineType.None;
    });

    private void FontBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_updatingUi || FontBox.SelectedItem is not string font) return;
        Apply(() => Doc.Selection.CharacterFormat.Name = font);
    }

    private void FontBox_TextSubmitted(ComboBox sender, ComboBoxTextSubmittedEventArgs args)
    {
        var font = args.Text.Trim();
        if (font.Length > 0) Apply(() => Doc.Selection.CharacterFormat.Name = font);
        args.Handled = true;
    }

    private void SizeBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_updatingUi || SizeBox.SelectedItem is not string text) return;
        SetSize(text);
    }

    private void SizeBox_TextSubmitted(ComboBox sender, ComboBoxTextSubmittedEventArgs args)
    {
        SetSize(args.Text);
        args.Handled = true;
    }

    private void SetSize(string text)
    {
        if (!double.TryParse(text.Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out var size)) return;
        size = Math.Clamp(Math.Round(size * 2) / 2, 1, 1638);
        Apply(() => Doc.Selection.CharacterFormat.Size = (float)size);
    }

    private void ColorButton_Click(SplitButton sender, SplitButtonClickEventArgs args) => ApplyTextColor(_textColor);
    private void HighlightButton_Click(SplitButton sender, SplitButtonClickEventArgs args) => ApplyHighlight(_highlightColor);

    private void ApplyTextColor(Color? color) =>
        Apply(() => Doc.Selection.CharacterFormat.ForegroundColor = color ?? C(0, 0, 0));

    private void ApplyHighlight(Color? color) =>
        Apply(() => Doc.Selection.CharacterFormat.BackgroundColor = color ?? Color.FromArgb(0, 255, 255, 255));

    private void ClearFormat_Click(object sender, RoutedEventArgs e) => Apply(() => EditorBridge.ResetCharacter(Doc.Selection.CharacterFormat));

    private static void BuildPalette(Flyout flyout, Color[] colors, string noneText, Action<Color?> pick)
    {
        var panel = new StackPanel { Spacing = 8 };
        var none = new Button { Content = noneText, HorizontalAlignment = HorizontalAlignment.Stretch };
        none.Click += (_, _) => { flyout.Hide(); pick(null); };
        panel.Children.Add(none);
        var grid = new VariableSizedWrapGrid { Orientation = Orientation.Horizontal, MaximumRowsOrColumns = 8, ItemWidth = 30, ItemHeight = 30 };
        foreach (var color in colors)
        {
            var swatch = new Button
            {
                Width = 26, Height = 26, Padding = new Thickness(0), MinWidth = 0,
                Content = new Rectangle { Width = 20, Height = 20, RadiusX = 3, RadiusY = 3, Fill = new SolidColorBrush(color) },
            };
            ToolTipService.SetToolTip(swatch, $"#{color.R:X2}{color.G:X2}{color.B:X2}");
            var c = color;
            swatch.Click += (_, _) => { flyout.Hide(); pick(c); };
            grid.Children.Add(swatch);
        }
        panel.Children.Add(grid);
        flyout.Content = panel;
    }

    // ================= Formato de párrafo =================

    private void StyleBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_updatingUi || StyleBox.SelectedIndex < 0) return;
        int level = StyleBox.SelectedIndex;
        Apply(() =>
        {
            var r = EditorBridge.SelectedParagraphs(Doc);
            var align = r.ParagraphFormat.Alignment;
            var pf = r.ParagraphFormat;
            pf.Style = EditorBridge.HeadingStyle(level);
            if (align != ParagraphAlignment.Undefined) pf.Alignment = align;
            pf.SpaceBefore = level switch { 1 => 18, 2 or 3 => 12, _ => 0 };
            pf.SpaceAfter = 6;
            pf.KeepWithNext = level > 0 ? FormatEffect.On : FormatEffect.Off;
            var cf = r.CharacterFormat;
            cf.Bold = level > 0 ? FormatEffect.On : FormatEffect.Off;
            cf.Size = (float)TextDocument.HeadingSize(level);
        });
    }

    private void Align_Click(object sender, RoutedEventArgs e)
    {
        var align = ((FrameworkElement)sender).Tag switch
        {
            "Center" => ParagraphAlignment.Center,
            "Right" => ParagraphAlignment.Right,
            "Justify" => ParagraphAlignment.Justify,
            _ => ParagraphAlignment.Left,
        };
        Apply(() => Doc.Selection.ParagraphFormat.Alignment = align);
    }

    private void Bullets_Click(object sender, RoutedEventArgs e) => ToggleList(ListKind.Bullet);
    private void Numbering_Click(object sender, RoutedEventArgs e) => ToggleList(ListKind.Number);

    private void ToggleList(ListKind kind) => Apply(() =>
    {
        var r = EditorBridge.SelectedParagraphs(Doc);
        var current = r.ParagraphFormat.ListType;
        bool isSame = kind == ListKind.Bullet
            ? current == MarkerType.Bullet
            : current is not (MarkerType.None or MarkerType.Undefined or MarkerType.Bullet);
        EditorBridge.SetList(r.ParagraphFormat, isSame ? ListKind.None : kind, 0);
    });

    private void Indent_Click(object sender, RoutedEventArgs e) => ChangeIndent(+1);
    private void Outdent_Click(object sender, RoutedEventArgs e) => ChangeIndent(-1);

    /// <summary>En listas cambia el nivel; en párrafos normales, la sangría izquierda (1,27 cm).</summary>
    private void ChangeIndent(int direction) => Apply(() =>
    {
        var r = EditorBridge.SelectedParagraphs(Doc);
        // Párrafo a párrafo: cada uno puede tener una sangría distinta.
        int pos = r.StartPosition, end = r.EndPosition;
        while (pos < end)
        {
            var p = Doc.GetRange(pos, pos);
            p.Expand(TextRangeUnit.Paragraph);
            var pf = p.ParagraphFormat;
            var type = pf.ListType;
            if (type is MarkerType.None or MarkerType.Undefined)
                pf.SetIndents(pf.FirstLineIndent, Math.Max(0, pf.LeftIndent + direction * 36), pf.RightIndent);
            else
            {
                int level = Math.Clamp((int)Math.Round(pf.LeftIndent / EditorBridge.ListIndentPt) - 1 + direction, 0, 8);
                EditorBridge.SetList(pf, type == MarkerType.Bullet ? ListKind.Bullet : ListKind.Number, level);
            }
            if (p.EndPosition <= pos) break;
            pos = p.EndPosition;
        }
    });

    private void LineSpacing_Click(object sender, RoutedEventArgs e)
    {
        var value = float.Parse((string)((FrameworkElement)sender).Tag, CultureInfo.InvariantCulture);
        Apply(() => EditorBridge.SelectedParagraphs(Doc).ParagraphFormat.SetLineSpacing(LineSpacingRule.Multiple, value));
    }

    private void SpaceAfter_Click(object sender, RoutedEventArgs e)
    {
        bool on = SpaceAfterItem.IsChecked;
        Apply(() => EditorBridge.SelectedParagraphs(Doc).ParagraphFormat.SpaceAfter = on ? 6 : 0);
    }

    private void PageBreak_Click(object sender, RoutedEventArgs e) => Apply(() =>
    {
        var pf = EditorBridge.SelectedParagraphs(Doc).ParagraphFormat;
        pf.PageBreakBefore = pf.PageBreakBefore == FormatEffect.On ? FormatEffect.Off : FormatEffect.On;
    });

    // Sincroniza el menú de interlineado con el párrafo actual al abrirlo.
    private void SyncSpacingMenu()
    {
        var pf = Doc.Selection.ParagraphFormat;
        double ls = pf.LineSpacingRule switch
        {
            LineSpacingRule.Multiple => pf.LineSpacing,
            LineSpacingRule.OneAndHalf => 1.5,
            LineSpacingRule.Double => 2,
            _ => 1,
        };
        foreach (var item in SpacingMenu.Items.OfType<RadioMenuFlyoutItem>())
            item.IsChecked = Math.Abs(double.Parse((string)item.Tag, CultureInfo.InvariantCulture) - ls) < 0.01;
        SpaceAfterItem.IsChecked = pf.SpaceAfter > 0;
    }

    // ================= Imágenes =================

    private async void InsertImage_Click(object sender, RoutedEventArgs e)
    {
        var path = await FilePickers.OpenAsync(this, ImageImport.Extensions);
        if (path is not null) await InsertImagesAsync(new[] { path });
    }

    /// <summary>Inserta las imágenes donde está el cursor (en lugar de la selección), en un solo paso de deshacer.</summary>
    private async Task InsertImagesAsync(IReadOnlyList<string> paths)
    {
        if (_busy) return;
        var images = new List<InlineImage>();
        foreach (var path in paths)
        {
            try { images.Add(await ImageImport.FromFileAsync(path)); }
            catch (Exception ex) { ShowError(Loc.T("Docs.Image.Failed"), ex); }
        }
        if (images.Count == 0) return;
        Apply(() =>
        {
            var sel = Doc.Selection;
            foreach (var image in images)
            {
                EditorBridge.PutImage(sel, image);
                sel.Collapse(false);
            }
        });
    }

    private void ImageMenu_Opening(object sender, object e)
    {
        var sel = Doc.Selection;
        ImageSizeMenu.IsEnabled = EditorBridge.ImagePositions(Doc, sel.StartPosition, sel.EndPosition).Count > 0;
    }

    /// <summary>Cambia el ancho de las imágenes seleccionadas a una fracción del ancho útil de la página.</summary>
    private void ImageSize_Click(object sender, RoutedEventArgs e)
    {
        var fraction = double.Parse((string)((FrameworkElement)sender).Tag, CultureInfo.InvariantCulture);
        int start = Doc.Selection.StartPosition, end = Doc.Selection.EndPosition;
        var positions = EditorBridge.ImagePositions(Doc, start, end);
        if (positions.Count == 0) return;
        Apply(() =>
        {
            foreach (var pos in positions)
                if (EditorBridge.ImageAt(Doc, pos) is { } image)
                    EditorBridge.PutImage(Doc.GetRange(pos, pos + 1), image.WithWidth(Math.Round(TextDocument.ContentWidthPt * fraction, 1)));
            Doc.Selection.SetRange(start, end);
        });
    }

    // ================= Buscar y reemplazar =================

    private void Find_Click(object sender, RoutedEventArgs e) => OpenFind();

    private void FindAccelerator_Invoked(KeyboardAccelerator sender, KeyboardAcceleratorInvokedEventArgs args)
    {
        args.Handled = true;
        OpenFind();
    }

    private void ReplaceAccelerator_Invoked(KeyboardAccelerator sender, KeyboardAcceleratorInvokedEventArgs args)
    {
        args.Handled = true;
        OpenFind();
        ReplaceBox.Focus(FocusState.Programmatic);
    }

    private void OpenFind()
    {
        FindBar.Visibility = Visibility.Visible;
        var selected = Doc.Selection.Text;
        if (!string.IsNullOrEmpty(selected) && selected.Length < 100 && !selected.Contains('\r')) FindBox.Text = selected;
        FindBox.Focus(FocusState.Programmatic);
        FindBox.SelectAll();
    }

    private void CloseFind()
    {
        FindBar.Visibility = Visibility.Collapsed;
        FindStatus.Text = "";
        Editor.Focus(FocusState.Programmatic);
    }

    private void CloseFind_Click(object sender, RoutedEventArgs e) => CloseFind();
    private void FindNext_Click(object sender, RoutedEventArgs e) => FindNext();
    private void FindBox_TextChanged(object sender, TextChangedEventArgs e) => FindStatus.Text = "";

    private void FindBox_KeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (e.Key == VirtualKey.Enter) { FindNext(); e.Handled = true; }
        else if (e.Key == VirtualKey.Escape) { CloseFind(); e.Handled = true; }
    }

    private void ReplaceBox_KeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (e.Key == VirtualKey.Enter) { ReplaceOne(); e.Handled = true; }
        else if (e.Key == VirtualKey.Escape) { CloseFind(); e.Handled = true; }
    }

    private bool FindNext()
    {
        var query = FindBox.Text;
        if (query.Length == 0) return false;
        bool matchCase = MatchCaseBox.IsChecked == true;
        int from = Doc.Selection.EndPosition;
        if (EditorBridge.FindForward(Doc, from, query, matchCase, out var r) == 0 &&
            EditorBridge.FindForward(Doc, 0, query, matchCase, out r) == 0)
        {
            FindStatus.Text = Loc.T("Docs.Find.NotFound");
            return false;
        }
        FindStatus.Text = r.StartPosition < from ? Loc.T("Docs.Find.Wrapped") : "";
        Doc.Selection.SetRange(r.StartPosition, r.EndPosition);
        Doc.Selection.ScrollIntoView(PointOptions.None);
        return true;
    }

    private void Replace_Click(object sender, RoutedEventArgs e) => ReplaceOne();

    private void ReplaceOne()
    {
        var query = FindBox.Text;
        if (query.Length == 0) return;
        var comparison = MatchCaseBox.IsChecked == true ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        if (string.Equals(Doc.Selection.Text, query, comparison))
        {
            Doc.Selection.SetText(TextSetOptions.None, ReplaceBox.Text);
            Doc.Selection.Collapse(false);
        }
        FindNext();
    }

    private void ReplaceAll_Click(object sender, RoutedEventArgs e)
    {
        var query = FindBox.Text;
        if (query.Length == 0) return;
        bool matchCase = MatchCaseBox.IsChecked == true;
        var replacement = ReplaceBox.Text;
        int count = 0;
        Doc.BeginUndoGroup();
        try
        {
            int pos = 0;
            while (EditorBridge.FindForward(Doc, pos, query, matchCase, out var r) > 0)
            {
                r.SetText(TextSetOptions.None, replacement);
                pos = r.StartPosition + replacement.Length;
                count++;
                if (count > 100_000) break;
            }
        }
        finally
        {
            Doc.EndUndoGroup();
        }
        FindStatus.Text = count == 0 ? Loc.T("Docs.Find.NotFound") : Loc.Plural("Docs.Replaced", count);
        if (count > 0) SetModified(true);
        UpdateUndoButtons();
    }

    // ================= Zoom =================

    private void ZoomIn_Click(object sender, RoutedEventArgs e) => SetZoom(PageScroller.ZoomFactor * 1.1f);
    private void ZoomOut_Click(object sender, RoutedEventArgs e) => SetZoom(PageScroller.ZoomFactor / 1.1f);
    private void ZoomReset_Click(object sender, RoutedEventArgs e) => SetZoom(1);

    private void SetZoom(float factor)
    {
        factor = Math.Clamp(factor, PageScroller.MinZoomFactor, PageScroller.MaxZoomFactor);
        PageScroller.ChangeView(null, null, factor, disableAnimation: true);
    }

    private void PageScroller_ViewChanged(object? sender, ScrollViewerViewChangedEventArgs e) =>
        ZoomText.Content = $"{Math.Round(PageScroller.ZoomFactor * 100)} %";

    // ================= Mensajes =================

    public void ShowError(string title, Exception ex) => Dialogs.ShowMessage(Root.XamlRoot, title, ex.Message);
}
