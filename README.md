# simpleOffice

Una suite ofimática **para Windows** que solo incluye lo esencial de cada programa:
las opciones que se usan a diario, bien elegidas, en aplicaciones nativas, rápidas y ligeras.

| Aplicación | Estado | Para qué |
|---|---|---|
| **simpleSheet** | 🟢 v0.1 | Hoja de cálculo: abrir, editar y guardar CSV y XLSX |
| simpleDoc | Pendiente | Procesador de textos |
| simpleSlides | Pendiente | Presentaciones |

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

## Tecnología

- **C# / .NET 10** + **WinUI 3** (Windows App SDK, autocontenido: no hace falta instalar nada más).
- **Win2D** para dibujar la cuadrícula.
- **ClosedXML** para XLSX (no necesita Excel instalado).
- Lector de CSV y motor de fórmulas propios (sin dependencias, en `SimpleSheet.Core`/`SimpleSheet.IO`).
- **Inno Setup** para el instalador.

```
simpleOffice/
├─ src/
│  ├─ SimpleSheet.Core/   Modelo de hoja, valores, formatos y motor de fórmulas
│  ├─ SimpleSheet.IO/     Lectura/escritura de CSV y XLSX
│  └─ SimpleSheet.App/    Aplicación WinUI 3 (ventana y cuadrícula)
├─ tests/SimpleSheet.Tests/  Tests (xUnit)
├─ installer/simpleSheet.iss Script de Inno Setup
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

# Tests
dotnet test tests\SimpleSheet.Tests

# Todo: tests, publicación (artifacts\publish) e instalador (artifacts\installer)
.\build.ps1
```

El instalador (`artifacts\installer\simpleSheet-<versión>-setup-x64.exe`) se instala por usuario
sin pedir permisos de administrador (o para todos si se elige), crea el acceso en el menú Inicio
y añade simpleSheet a «Abrir con» para `.csv` y `.xlsx`.
