# Guía Completa de `TRsXlsx` / `Rxls` para FiveWin y Harbour

Todas las clases y funciones de alto nivel utilizan **índices en Base 1** (Fila `1`, Columna `1` = celda `A1`; Hoja `1` = primera pestaña), siguiendo la convención natural de Harbour, Clipper y Excel.

> Puedes usar indistintamente los nombres **`TRsXlsx` / `RsXlsx_*`** (`#include "rsxlsx.ch"`) o los nombres cortos **`TRxls` / `Rxls_*`** (`#include "rxls.ch"`).

---

## 1. Creación de libros `.xlsx` y `.xlsm` (`TRsXlsx`)

### Creación del libro y pestañas
```harbour
local oXls := TRsXlsx():New( "informe.xlsx", /*cPrimeraHoja*/, /*lConstantMemory*/ )

oXls:SetProperties( "Título", "Autor", "Asunto", "Empresa", "Comentarios" )

local oHoja1 := oXls:AddSheet( "Ventas", "#2E5B88" )
local oHoja2 := oXls:AddSheet( "Gráficos", "#27AE60" )
```

* Si activas `lConstantMemory := .t.`, las filas se vuelcan en *streaming* a disco para exportar tablas masivas (100.000+ filas) sin consumir memoria RAM (en ese modo debes escribir las filas secuencialmente de arriba abajo).
* Para generar un **`.xlsm` con macros VBA**:
  ```harbour
  oXls:AddVbaProject( "plantilla_macros.xlsm" ) // o "vbaProject.bin"
  oXls:Save( "resultado_con_macros.xlsm" )
  ```

### Estilos fluidos (`TRsXlsxFormat`)
```harbour
local oFmt := oXls:CreateFormat() ;
   :Font( "Calibri", 11, .t., .f., RXLS_UNDERLINE_NONE ) ;
   :Color( "#FFFFFF", "#1F4E78" ) ;
   :Align( RXLS_ALIGN_CENTER, RXLS_VALIGN_CENTER, .t. ) ;
   :Border( RXLS_BORDER_THIN, "#D0D7DE" ) ;
   :NumFormat( "#,##0.00 €" )
```
* **Colores**: aceptan cadenas HTML (`"#1F4E78"`), enteros hexadecimales (`0x1F4E78` / `RXLS_RGB( 31, 78, 120 )`), o colores `nRGB()` de FiveWin convertidos con `Rxls_WinRgbToHex( nClr )`.
* **Clonado de formato**: `oFmt2 := oXls:CloneFormat( oFmt ):BgColor( "#F2F4F8" )`.

### Escritura de celdas (sobre `oHoja` o sobre `oXls`)
* `oHoja:Say( nRow, nCol, uValue, [oFmt], [cPicture] )` — detecta automáticamente `C`, `M`, `N`, `D`, `T`, `L`, `NIL` y fórmulas que empiezan por `"="`.
* `oHoja:WriteRow( nRow, nColIni, { uVal1, uVal2, ... }, [oFmt] )`
* `oHoja:WriteString( nRow, nCol, cText, [oFmt] )`
* `oHoja:WriteNumber( nRow, nCol, nVal, [oFmt], [cNumFmt] )`
* `oHoja:WriteDate( nRow, nCol, dDate, [oFmt], [cDateFmt] )`
* `oHoja:WriteDateTime( nRow, nCol, tDateTime, [oFmt], [cDateTimeFmt] )`
* `oHoja:WriteLogical( nRow, nCol, lVal, [oFmt] )`
* `oHoja:WriteFormula( nRow, nCol, "=SUM(D2:D50)", [oFmt] )`
* `oHoja:WriteUrl( nRow, nCol, "https://...", "Texto visible", [oFmt] )`
* `oHoja:AddNote( nRow, nCol, "Comentario emergente en la celda" )`
* `oHoja:SayImage( nRow, nCol, "logo.png", [nScaleW], [nScaleH] )`
* `oHoja:MergeRange( nRow1, nCol1, nRow2, nCol2, "Título combinado", [oFmt] )`

### Diseño, Tablas, Gráficos e Impresión
* `oHoja:SetColumnWidth( nColIni, nColFin, nAncho )`
* `oHoja:SetRowHeight( nRow, nAlto )`
* `oHoja:AutoFit()`
* `oHoja:FreezePanes( 1, 0 )` *(inmoviliza la fila 1 superior)*
* `oHoja:AutoFilter( nRow1, nCol1, nRow2, nCol2 )`
* `oHoja:AddTable( nRow1, nCol1, nRow2, nCol2, "TablaVentas", { "Codigo", "Importe" }, .f. )`
* `oHoja:AddChart( nRow, nCol, RXLS_CHART_COLUMN, "Ventas", "Ventas!$D$2:$D$10", "Ventas!$A$2:$A$10", "Importe", 520, 320 )`
* `oHoja:SetupPage( .t. /*lLandscape*/, RXLS_PAPER_A4, 1 /*nFitWide*/, 0 /*nFitTall*/ )`
* `oHoja:Protect( "claveOpcional" )`
* `oHoja:SetGridlines( .t. )`

---

## 2. Lectura e importación de `.xls`, `.xlsx`, `.xlsm`, `.xlsb` y `.ods` (`TRsXlsxReader`)

```harbour
local oRd := TRsXlsxReader():New( "tarifa_proveedor.xls" )
local r, aDatos

if oRd:IsOpen()
   ? "Pestañas:", hb_ValToExp( oRd:SheetNames() )
   oRd:SelectSheet( 1 ) // o por nombre: oRd:SelectSheet( "Tarifas" )

   for r := 1 to oRd:RowCount()
      ? oRd:GetString( r, 1 ), oRd:GetNumber( r, 2 ), oRd:GetDate( r, 3 )
   next

   // O volcar toda la hoja tipada a un Array 2D para TXBrowse:
   aDatos := oRd:ToArray( .t. )
   oRd:Close()
endif
```

---

## 3. Funciones directas para DBF, SQLite, Array y TXBrowse

| Función | Descripción |
| :--- | :--- |
| `RsXlsx_XlsToDbf( cXls, cDbf, [nHoja], [lCabecera] )` | Convierte `.xls`/`.xlsx`/`.ods` directamente a `.dbf` (+ `.fpt` si hay textos >254 bytes) en código nativo Rust. |
| `RsXlsx_DbfToXlsx( cDbf, cXlsx, [cHoja], [lSaltarBorrados], [lAbrir] )` | Convierte un `.dbf` (+ `.fpt`/`.dbt`) en disco directamente a `.xlsx` formateado en Rust. |
| `RsXlsx_AliasToXlsx( [cAlias], cXlsx, [cHoja], [lAbrir] )` | Exporta un área DBF abierta en Harbour respetando el índice `CDX` activo, `SET FILTER` y `OrdScope`. |
| `RsXlsx_XlsToSqlite( cXls, cSqlite, cTabla, [nHoja], [lCabecera], [lDrop] )` | Importa una hoja Excel/ODS a una tabla SQLite en una transacción nativa (sin librerías SQLite externas). |
| `RsXlsx_SqliteToXlsx( cSqlite, cSqlOTabla, cXlsx, [cHoja], [lAbrir] )` | Ejecuta una tabla o `SELECT ...` en SQLite y exporta el resultado directamente a `.xlsx`. |
| `RsXlsx_XlsToArray( cXls, [uHoja], [lTipado] )` | Devuelve un Array 2D con el contenido de la hoja. |
| `RsXlsx_ArrayToXlsx( aDatos, cXlsx, [aCabeceras], [cHoja], [lAbrir] )` | Exporta un Array 2D de Harbour a `.xlsx` con cabecera fija, autofiltro y *autofit*. |
| `RsXlsx_XBrowseToXlsx( oBrw, cXlsx, [cHoja], [lAbrir] )` | Exporta las columnas visibles de un `TXBrowse` de FiveWin directamente a `.xlsx`. |
