using Microsoft.UI.Xaml;
using Windows.Storage.Pickers;
using WinRT.Interop;

namespace SimpleOffice.Common;

/// <summary>Selectores de archivo para apps de escritorio (sin empaquetar).</summary>
public static class FilePickers
{
    public static async Task<string?> OpenAsync(Window owner, IEnumerable<string> extensions)
    {
        var picker = new FileOpenPicker { SuggestedStartLocation = PickerLocationId.DocumentsLibrary };
        foreach (var ext in extensions) picker.FileTypeFilter.Add(ext);
        InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(owner));
        var file = await picker.PickSingleFileAsync();
        return file?.Path;
    }

    /// <param name="choices">Tipos ofrecidos, en orden (el primero es el predeterminado).</param>
    public static async Task<string?> SaveAsync(Window owner, IEnumerable<(string label, string[] extensions)> choices, string suggestedName)
    {
        var picker = new FileSavePicker { SuggestedStartLocation = PickerLocationId.DocumentsLibrary, SuggestedFileName = suggestedName };
        foreach (var (label, exts) in choices) picker.FileTypeChoices.Add(label, exts);
        InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(owner));
        var file = await picker.PickSaveFileAsync();
        return file?.Path;
    }
}
