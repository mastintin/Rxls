# Rxls (`TRsXlsx` / `TRxls`)

Motor **Excel + OpenDocument + DBF + SQLite** de alto rendimiento escrito en **Rust** (100 % Open Source, licencia **MIT**), empaquetado como DLL nativa para Windows de **32 bits (`rxls32.dll`)** y **64 bits (`rxls64.dll`)** sin necesidad de tener Microsoft Excel instalado.

Diseñado específicamente para **FiveWin, Harbour y xHarbour** (compatible con **Borland BCC32 / BCC64, Microsoft Visual C++ 32/64 y MinGW/Clang** sin necesidad de enlazar `.lib` estáticas).

---

## Características principales

1. **Generación avanzada de `.xlsx` y `.xlsm` (`TRsXlsx` / `rust_xlsxwriter`)**
   - **Múltiples hojas** con colores de pestaña, protección con contraseña y configuración de página/impresión (A4, horizontal/vertical, ajustar a 1 página de ancho).
   - **Estilos completos (`TRsXlsxFormat`)**: fuentes, tamaños, negrita, cursiva, subrayado, colores RGB/Hex de texto y fondo, todos los bordes y colores de borde, alineación horizontal/vertical, *wrap text*, rotación y formatos numéricos/moneda/fecha.
   - **Productividad Excel**: *autofit* automático de columnas, *freeze panes* (inmovilizar cabeceras), autofiltros, celdas combinadas, fórmulas, hipervínculos, notas/comentarios, imágenes (`PNG`/`JPG`/`BMP`), **tablas nativas de Excel** y **gráficos vectoriales nativos** (columnas, barras, líneas, tarta, áreas, dispersión).
   - **Soporte `.xlsm` (Macros VBA)**: inyecta `vbaProject.bin` o extrae automáticamente las macros directamente desde cualquier archivo `.xlsm` modelo.
   - **Modo de memoria constante** para exportar cientos de miles de filas con consumo mínimo de RAM.

2. **Lectura universal sin Excel instalado (`TRsXlsxReader` / `calamine`)**
   - Abre directamente **`.xls` (Excel 97–2003)**, **`.xlsx`**, **`.xlsm`**, **`.xlsb` (binario)** y **`.ods` (LibreOffice)**.
   - Lectura tipada en coordenadas **base 1** (`GetString`, `GetNumber`, `GetDate`, `GetLogical`, `GetValue`, `ToArray`).

3. **Puente directo de alta velocidad Excel ⇄ DBF (`DBFCDX` + Memos `.fpt`/`.dbt`)**
   - `RsXlsx_XlsToDbf()`: convierte cualquier hoja `.xls` / `.xlsx` / `.ods` directamente en un `.dbf` (+ `.fpt` si hay textos de más de 254 caracteres) detectando automáticamente tipos (`C`, `N`, `D`, `L`, `M`), anchos y decimales.
   - `RsXlsx_DbfToXlsx()`: convierte cualquier `.dbf` en disco directamente desde Rust a `.xlsx` formateado en milisegundos.
   - `RsXlsx_AliasToXlsx()`: exporta un área DBF abierta en Harbour respetando índices `CDX`, `SET FILTER` y `OrdScope`.

4. **Puente directo Excel ⇄ SQLite (motor SQLite integrado en la DLL)**
   - `RsXlsx_XlsToSqlite()`: importa cualquier `.xls` / `.xlsx` / `.ods` a una tabla SQLite en una sola transacción nativa sin necesitar `sqlite3.dll` ni `hbsqlite3.lib`.
   - `RsXlsx_SqliteToXlsx()`: ejecuta cualquier `SELECT ...` o nombre de tabla sobre un archivo `.sqlite`/`.db` y genera el `.xlsx` formateado directamente.

5. **Integración directa con FiveWin `TXBrowse`**
   - `RsXlsx_XBrowseToXlsx( oBrw, "listado.xlsx", "Clientes", .t. )`

---

## Instalación rápida en FiveWin / Harbour

1. Copia **`fivewin/rxls.prg`** a tu proyecto y añade la carpeta **`include/`** (`-Iinclude`) para usar `#include "rsxlsx.ch"` (o `#include "rxls.ch"`).
2. Coloca junto a tu `.exe`:
   - En **32 bits**: `rxls32.dll` *(o `rxls32_standalone.dll` renombrada o directa si usas Borland BCC32 en equipos sin VC++ Redistributable)*.
   - En **64 bits**: `rxls64.dll` *(o `rxls64_standalone.dll`)*.
3. **No necesitas añadir ninguna `.lib`** a tu script de compilación: `rxls.prg` carga la DLL dinámicamente vía `LoadLibrary`.

---

## Ejemplo rápido (`TRsXlsx` — Filas y Columnas en Base 1)

```harbour
#include "rsxlsx.ch"

function Demo()

   local oXls   := TRsXlsx():New( "ventas.xlsx" )
   local oHoja  := oXls:AddSheet( "Facturas", "#1F4E78" )
   local oHdr   := oXls:CreateFormat():Font( "Calibri", 11, .t. ):Color( "#FFFFFF", "#1F4E78" ):Center():Border( RXLS_BORDER_THIN )
   local oEuro  := oXls:CreateFormat():NumFormat( "#,##0.00 €" )

   oHoja:WriteRow( 1, 1, { "Factura", "Cliente", "Fecha", "Importe" }, oHdr )
   oHoja:WriteRow( 2, 1, { "F-001", "Comercial Norte S.L.", Date(), 1250.50 } )
   oHoja:WriteNumber( 2, 4, 1250.50, oEuro )
   oHoja:WriteFormula( 3, 4, "=SUM(D2:D2)", oEuro )

   oHoja:FreezePanes( 1, 0 )
   oHoja:AutoFit()

   oXls:Save( nil, .t. )
   oXls:Close()

return nil
```

Consulta la guía completa de clases, métodos y ejemplos en **[docs/GUIA_RSXLSX.md](docs/GUIA_RSXLSX.md)**.

---

## Licencia

Distribuido bajo licencia **MIT**.
