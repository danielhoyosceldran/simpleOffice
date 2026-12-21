using Microsoft.UI.Xaml.Markup;
using SimpleOffice.Localization;

namespace SimpleOffice.Common;

/// <summary>Texto traducido en XAML: <c>Label="{loc:Tr Key=Common.Save}"</c>.</summary>
[MarkupExtensionReturnType(ReturnType = typeof(string))]
public sealed class Tr : MarkupExtension
{
    public string Key { get; set; } = "";

    protected override object ProvideValue() => Loc.T(Key);
}
