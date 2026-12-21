# simpleOffice

Una suite ofimática **para Windows** que solo incluye lo esencial de cada programa:
las opciones que se usan a diario, bien elegidas, en aplicaciones nativas, rápidas y ligeras.

| Aplicación | Estado | Para qué |
|---|---|---|
| **simpleSheet** | 🟢 v0.1 | Hoja de cálculo: abrir, editar y guardar CSV y XLSX |
| **simpleDocs** | 🟢 v0.1 | Procesador de textos: abrir, editar y guardar DOCX, ODT, RTF y TXT (y abrir DOC) |
| simpleSlides | Pendiente | Presentaciones |

Todas se instalan con **un único instalador** en el que se eligen las apps que se quieren.
Comparten carpeta y runtime, así que añadir una segunda app apenas ocupa unos megas más.
Cada app es un programa independiente, con su propio acceso en el menú Inicio y en «Abrir con».

**Idiomas:** inglés, español, català, italiano y français, tanto en las apps como en el instalador.
Se usa el idioma de Windows (o inglés si es otro) y se puede cambiar con el botón del globo
de la barra de herramientas; la elección vale para toda la suite y se aplica al reabrir la app.
Los números y fechas siguen la configuración regional de Windows, no el idioma elegido.

---

## simpleSheet

![icono](src/SimpleSheet.App/Assets/AppIcon.png)

### Qué hace (v0.1)

- **Abrir** `.csv`, `.tsv`, `.txt` y `.xlsx` (también arrastrando el archivo a la ventana o con «Abrir con»).
- **CSV inteligente**: detecta el delimitador (`,` `;` tabulador `|`), la codificación
  (UTF-8, UTF-8 con BOM, UTF-16 o Windows-1252) y el separador decimal
  (los CSV con `;` usan coma decimal, como los que genera Excel en español).
- **XLSX**: lee todas las hojas, fórmulas, formatos de número/fecha/porcentaje y anchos de columna.
  Al guardar solo se reescriben las celdas modificadas, así que se conservan estilos, gráficos, etc.
- **Cuadrícula virtualizada**: solo se dibuja lo visible; archivos de cientos de miles de filas
  se abren en segundos y se desplazan sin tirones.
- **Edición** directa de celdas o desde la barra de fórmulas; deshacer/rehacer.
- **Fórmulas**: operadores `+ - * / ^ & %`, comparaciones, referencias `A1`, `$A$1`, `A1:B5`,
  `A:A`, `Hoja2!A1`, `'Mi hoja'!A1`. Separador de argumentos `,` o `;`.
  Funciones: `SUM AVERAGE MIN MAX COUNT COUNTA COUNTBLANK PRODUCT IF IFERROR IFNA AND OR NOT
  ROUND ROUNDUP ROUNDDOWN INT ABS SQRT POWER MOD PI CONCAT CONCATENATE LEN UPPER LOWER TRIM
  LEFT RIGHT MID VALUE SUMIF COUNTIF AVERAGEIF VLOOKUP MATCH INDEX`.
  Si un XLSX usa una función no soportada, se muestra el valor que traía calculado el archivo.
- **Copiar/pegar** compatible con Excel (texto separado por tabuladores).
- **Ordenar** por la columna activa (ascendente/descendente, con o sin fila de encabezado).
- **Buscar** (Ctrl+F) y barra de estado con suma, promedio y recuento de la selección.
- Tema claro/oscuro según Windows, fondo Mica.

### Atajos de teclado

| Atajo | Acción |
|---|---|
| Ctrl+N / Ctrl+O / Ctrl+S / Ctrl+Mayús+S | Nuevo / Abrir / Guardar / Guardar como |
| Ctrl+Z / Ctrl+Y | Deshacer / Rehacer |
| Ctrl+C / Ctrl+X / Ctrl+V | Copiar / Cortar / Pegar |
| Ctrl+F | Buscar |
| F2 o doble clic | Editar la celda |
| Intro / Tab (con Mayús: al revés) | Confirmar y moverse |
| Alt+Intro | Salto de línea dentro de la celda |
| Esc | Cancelar la edición |
| Supr | Borrar la selección |
| Ctrl+flechas | Saltar al borde de los datos |
| Mayús+flechas / Mayús+clic | Ampliar la selección |
| Ctrl+Inicio / Ctrl+Fin | Ir a A1 / a la última celda con datos |
| Ctrl+A | Seleccionar todo |
| Doble clic en el borde de una columna | Ajustar el ancho al contenido |

### Limitaciones conocidas

- Al guardar como CSV solo se guarda la hoja activa (se avisa antes).
- Al ordenar, las referencias de las fórmulas no se ajustan.
- Todavía no hay filtros, formato de celdas (colores, negrita) ni autocompletado de fórmulas.

---

## simpleDocs

![icono](src/SimpleDocs.App/Assets/DocsIcon.png)

### Qué hace (v0.1)

- **Abrir** `.docx`, `.odt`, `.rtf`, `.txt` y `.doc` (Word 97-2003); también arrastrando el archivo
  a la ventana o con «Abrir con».
- **Guardar** como `.docx`, `.odt`, `.rtf` o `.txt`. Los `.doc` antiguos se guardan como `.docx`.
- **Texto**: fuente, tamaño, negrita, cursiva, subrayado, tachado, color y resaltado; borrar formato.
- **Párrafos**: estilos Normal / Título 1-3, alineación (izquierda, centro, derecha, justificado),
  viñetas y numeración con varios niveles, sangría, interlineado, espacio entre párrafos y salto de página.
- **Imprimir** (Ctrl+P) con el diálogo de impresión de Windows y **exportar a PDF** con un clic.
  Página A4, márgenes de 3 / 2,5 cm y «Página N de M» al pie; respeta los saltos de página.
  El PDF se genera con la impresora «Microsoft Print to PDF», que viene con Windows.
  Desde la línea de comandos: `simpleDocs.exe documento.docx --pdf salida.pdf`.
- **Buscar y reemplazar** (Ctrl+F / Ctrl+H), con «Reemplazar todo» que se deshace de una vez.
- Deshacer/rehacer, cortar/copiar/pegar (con formato), corrector ortográfico, zoom (Ctrl+rueda)
  y recuento de palabras y caracteres.
- Página blanca tamaño A4 aunque Windows esté en tema oscuro.

### Atajos de teclado

| Atajo | Acción |
|---|---|
| Ctrl+N / Ctrl+O / Ctrl+S / Ctrl+Mayús+S | Nuevo / Abrir / Guardar / Guardar como |
| Ctrl+P | Imprimir |
| Ctrl+Z / Ctrl+Y | Deshacer / Rehacer |
| Ctrl+B / Ctrl+I / Ctrl+U | Negrita / Cursiva / Subrayado |
| Ctrl+L / Ctrl+E / Ctrl+R / Ctrl+J | Alinear a la izquierda / Centrar / Derecha / Justificar |
| Ctrl+F / Ctrl+H | Buscar / Reemplazar |
| Ctrl+rueda del ratón | Zoom |

### Limitaciones conocidas

- De los `.doc` antiguos solo se importa el texto (sin formato). Los `.doc` protegidos con contraseña no se abren.
- Las tablas se convierten en texto separado por tabuladores y las imágenes en «[imagen]» (se avisa al abrir).
- Se edita como un documento continuo: no se ven los saltos de página, encabezados ni pies.
- Exportar a PDF necesita la impresora «Microsoft Print to PDF» (si se ha quitado, se reactiva en
  «Características opcionales» de Windows). Los márgenes y el pie de página no se pueden cambiar todavía.

---

## Tecnología

- **C# / .NET 10** + **WinUI 3** (Windows App SDK, autocontenido: no hace falta instalar nada más).
- **Win2D** para dibujar la cuadrícula de simpleSheet; **RichEditBox** de WinUI como editor de simpleDocs.
- **ClosedXML** para XLSX (no necesita Excel instalado).
- Lector de CSV y motor de fórmulas propios (sin dependencias, en `SimpleSheet.Core`/`SimpleSheet.IO`).
- Lectura y escritura de DOCX y ODT (ZIP + XML) y lectura de DOC (formato binario de Word 97) propias, sin dependencias.
- **Inno Setup** para el instalador.

```
simpleOffice/
├─ src/
│  ├─ SimpleOffice.Common/ Código común de las apps (ventana, diálogos, selectores de archivo)
│  ├─ SimpleSheet.Core/   Modelo de hoja, valores, formatos y motor de fórmulas
│  ├─ SimpleSheet.IO/     Lectura/escritura de CSV y XLSX
│  ├─ SimpleSheet.App/    Aplicación WinUI 3 (ventana y cuadrícula)
│  ├─ SimpleDocs.Core/    Modelo de documento y formatos DOCX, ODT y DOC
│  └─ SimpleDocs.App/     Aplicación WinUI 3 (editor de documentos)
├─ tests/                   Tests (xUnit) de simpleSheet y simpleDocs
├─ installer/simpleOffice.iss Instalador único (Inno Setup)
├─ tools/make-icons.ps1      Genera los iconos
├─ samples/                  Archivos de ejemplo
└─ build.ps1                 Tests + publicación + instalador
```

## Compilar

Requisitos: Windows 10 (2004) o superior, **.NET SDK 10 o posterior** e **Inno Setup 6/7**
(solo para el instalador).

```powershell
# Ejecutar en modo depuración
dotnet run --project src\SimpleSheet.App
dotnet run --project src\SimpleDocs.App

# Tests
dotnet test tests\SimpleSheet.Tests
dotnet test tests\SimpleDocs.Tests

# Todo: tests, publicación (artifacts\publish) e instalador (artifacts\installer)
.\build.ps1
```

El instalador (`artifacts\installer\simpleOffice-<versión>-setup-x64.exe`) deja elegir qué apps instalar
(todas por defecto). Se instala por usuario sin pedir permisos de administrador (o para todos si se elige),
en una sola carpeta, crea un acceso en el menú Inicio por app y las añade a «Abrir con»
(`.csv` y `.xlsx` para simpleSheet; `.docx`, `.odt`, `.doc` y `.rtf` para simpleDocs).
Volviendo a ejecutarlo se pueden añadir o quitar apps.

`build.ps1` publica cada app por separado y reparte los archivos: los idénticos en todas las apps
(runtime de .NET y Windows App SDK) se instalan siempre y los propios de cada app solo si se elige.
Si un mismo archivo aparece con contenido distinto en dos apps, la compilación se detiene.
