# simpleOffice — convenciones

## Idiomas (en · es · ca · it · fr)
Todo texto que ve el usuario va traducido a los 5 idiomas, en las apps **y** en el instalador.
Nada de literales en XAML ni en C#.

- **Textos de las apps**: `src/SimpleOffice.Localization/Strings/{en,es,ca,it,fr}.json` (clave → texto).
  Inglés es la referencia y el idioma de reserva. Prefijos: `Common.*` (toda la suite), `Sheet.*`, `Docs.*`
  y uno nuevo por cada app (`Slides.*`…).
  - XAML: `Label="{loc:Tr Key=Common.Save}"` con `xmlns:loc="using:SimpleOffice.Common"`.
  - C#: `Loc.T("Clave", args)`; plurales con `Loc.Plural("Clave", n)` (claves `Clave.one` / `Clave.other`).
  - Marcadores `{0}` iguales en todos los idiomas; comillas «» (en: “”), y en francés espacio de no separación
    antes de `: ? ! »` y después de `«`.
  - Las excepciones que verá el usuario también se traducen (`Loc.T` en Core/IO). Los identificadores internos
    (p. ej. `LostFeature.*`) son claves, no texto.
- **Arranque**: cada `App` llama a `Loc.Initialize()` antes de `InitializeComponent()`. Cada ventana principal
  añade un `AppBarButton` con un `MenuFlyout` y llama a `LanguageMenu.Populate(...)`.
- **Idioma ≠ formato regional**: solo se cambia `CurrentUICulture`; los números y fechas usan `CurrentCulture`.
- **No se traduce**: nombres de funciones de fórmulas, códigos de error (`#DIV/0!`), `TRUE/FALSE`, nombres de archivo/extensión.
- **Instalador**: `installer/i18n/<idioma>.isl` (`[CustomMessages]`) + `{cm:Clave}` en `simpleOffice.iss`.
  El asistente de Inno Setup usa sus propios `.isl` oficiales. Si se añade una app: componente, tarea
  «Abrir con» y tipos de archivo en los 5 `.isl`.
- **Tests** (`tests/SimpleOffice.Localization.Tests`): fallan si falta una clave en algún idioma, si los marcadores
  no coinciden, si se usa una clave inexistente o si hay un literal visible en un `.xaml`.

## Build
`.\build.ps1` → tests + publicación + instalador único (`artifacts\installer`).
