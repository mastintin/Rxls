//----------------------------------------------------------------------------//
// Demo y suite de validación en Harbour (32 y 64 bits) para Rxls / TRsXlsx
// Verifica:
//   1. Creación multi-hoja .xlsx con estilos, fórmulas, tablas, gráficos y notas
//   2. Lectura tipada con TRsXlsxReader
//   3. Conversión directa Excel -> DBF (+ .fpt Memo) y apertura real con DBFCDX
//   4. Exportación de área DBF abierta (RsXlsx_AliasToXlsx) y DBF en disco
//   5. Conversión directa Excel -> SQLite y consulta SQL SELECT -> Excel
//----------------------------------------------------------------------------//

#include "rsxlsx.ch"

REQUEST DBFCDX

function Main( cOutDir )

   local cDir := If( Empty( cOutDir ), "sample_output", AllTrim( cOutDir ) )
   local cXlsx1, cDbfFile, cXlsxFromAlias, cXlsxFromDbf, cSqliteFile, cXlsxFromSql
   local oXls, oHoja1, oHoja2, oTit, oHdr, oMoneda, oFechaFmt
   local oRd, aArr, cMemoLargo, nImpDbf, nExpDbf, nImpSql, nExpSql

   SET DATE FORMAT "yyyy-mm-dd"
   rddSetDefault( "DBFCDX" )

   if ! hb_DirExists( cDir )
      hb_DirBuild( cDir )
   endif

   ? "=== Rxls / TRsXlsx Harbour Demo ==="
   if ! Rxls_IsLoaded()
      ? "ERROR: No se pudo cargar rxls32.dll / rxls64.dll"
      ErrorLevel( 1 )
      return nil
   endif
   ? "DLL cargada correctamente. Version:", RsXlsx_Version()

   cXlsx1         := cDir + hb_ps() + "informe_facturas.xlsx"
   cDbfFile       := cDir + hb_ps() + "facturas_importadas.dbf"
   cXlsxFromAlias := cDir + hb_ps() + "desde_alias_harbour.xlsx"
   cXlsxFromDbf   := cDir + hb_ps() + "desde_dbf_directo.xlsx"
   cSqliteFile    := cDir + hb_ps() + "facturas.sqlite"
   cXlsxFromSql   := cDir + hb_ps() + "desde_sqlite_query.xlsx"

   cMemoLargo := Replicate( "Observaciones de factura con acentos (áéíóú) y eñes (ñ/Ñ). ", 6 )

   // -----------------------------------------------------------------------
   // 1. Generar libro Excel multi-hoja con TRsXlsx (coordenadas BASE 1)
   // -----------------------------------------------------------------------
   DEFINE RSXLSX oXls FILE cXlsx1
   oXls:SetProperties( "Facturación 2026", "TRsXlsx Harbour", "Demo CI", "OpenSource MIT" )

   oHoja1 := oXls:AddSheet( "Facturas", "#1F4E78" )
   oHoja2 := oXls:AddSheet( "Resumen",  "#27AE60" )

   oTit      := oXls:CreateFormat():Font( "Calibri", 13, .t. ):Color( "#FFFFFF", "#1F4E78" ):Center()
   oHdr      := oXls:CreateFormat():Font( "Calibri", 11, .t. ):Color( "#FFFFFF", "#2E5B88" ):Center():Border( RXLS_BORDER_THIN )
   oMoneda   := oXls:CreateFormat():NumFormat( "#,##0.00" ):Border( RXLS_BORDER_THIN )
   oFechaFmt := oXls:CreateFormat():NumFormat( "yyyy-mm-dd" ):Center():Border( RXLS_BORDER_THIN )

   // Hoja 1: Tabla de datos limpia en fila 1 para importación directa a DBF y SQLite
   oHoja1:WriteRow( 1, 1, { "NUMERO", "CLIENTE", "FECHA", "IMPORTE", "PAGADO", "DETALLE" }, oHdr )

   oHoja1:WriteString(  2, 1, "F-2026-001" )
   oHoja1:WriteString(  2, 2, "Distribuciones Atlántico S.L." )
   oHoja1:WriteDate(    2, 3, hb_SToD( "20261201" ), oFechaFmt )
   oHoja1:WriteNumber(  2, 4, 1540.50, oMoneda )
   oHoja1:WriteLogical( 2, 5, .t. )
   oHoja1:WriteString(  2, 6, cMemoLargo )

   oHoja1:WriteString(  3, 1, "F-2026-002" )
   oHoja1:WriteString(  3, 2, "Suministros Coruña S.A." )
   oHoja1:WriteDate(    3, 3, hb_SToD( "20261205" ), oFechaFmt )
   oHoja1:WriteNumber(  3, 4, 890.25, oMoneda )
   oHoja1:WriteLogical( 3, 5, .f. )
   oHoja1:WriteString(  3, 6, "Entrega urgente 24h" )

   oHoja1:WriteString(  4, 1, "F-2026-003" )
   oHoja1:WriteString(  4, 2, "Bodegas Ribera Duero" )
   oHoja1:WriteDate(    4, 3, hb_SToD( "20261209" ), oFechaFmt )
   oHoja1:WriteNumber(  4, 4, 3120.00, oMoneda )
   oHoja1:WriteLogical( 4, 5, .t. )
   oHoja1:WriteString(  4, 6, "Pedido exportación" )

   oHoja1:AddNote( 2, 4, "Importe verificado con IVA excluido" )
   oHoja1:FreezePanes( 1, 0 )
   oHoja1:AutoFilter( 1, 1, 4, 6 )
   oHoja1:AutoFit()
   oHoja1:SetupPage( .t., RXLS_PAPER_A4, 1, 0 )

   // Hoja 2: Resumen con celdas combinadas, fórmula, enlace URL y gráfico
   oHoja2:MergeRange( 1, 1, 1, 3, "RESUMEN EJECUTIVO DE FACTURACIÓN", oTit )
   oHoja2:SetRowHeight( 1, 24 )
   oHoja2:WriteString(  3, 1, "Total Facturado:", oHdr )
   oHoja2:WriteFormula( 3, 2, "=SUM(Facturas!D2:D4)", oMoneda )
   oHoja2:WriteUrl(     5, 1, "https://github.com/mastintin/Rxls", "Repositorio Rxls en GitHub" )
   oHoja2:AddChart(     7, 1, RXLS_CHART_COLUMN, "Importe por Cliente", ;
      "Facturas!$D$2:$D$4", "Facturas!$B$2:$B$4", "Facturación €", 520, 300 )
   oHoja2:AutoFit()

   if ! oXls:Save()
      ? "ERROR al guardar XLSX:", oXls:cLastError
      ErrorLevel( 1 )
      return nil
   endif
   oXls:Close()
   ? "[OK] Generado XLSX multi-hoja:", cXlsx1

   // -----------------------------------------------------------------------
   // 2. Leer y verificar el archivo con TRsXlsxReader
   // -----------------------------------------------------------------------
   oRd := TRsXlsxReader():New( cXlsx1 )
   if ! oRd:IsOpen()
      ? "ERROR al abrir lector:", oRd:cLastError
      ErrorLevel( 1 )
      return nil
   endif
   AssertTrue( oRd:SheetCount() == 2, "SheetCount debe ser 2" )
   AssertTrue( oRd:SheetName( 1 ) == "Facturas", "Hoja 1 debe llamarse Facturas" )
   AssertTrue( oRd:RowCount() == 4 .and. oRd:ColCount() == 6, "Dimensiones deben ser 4x6" )
   AssertTrue( oRd:GetString( 2, 1 ) == "F-2026-001", "Lectura celda A2" )
   AssertTrue( Abs( oRd:GetNumber( 2, 4 ) - 1540.50 ) < 0.01, "Lectura numérica D2" )
   AssertTrue( oRd:GetLogical( 2, 5 ) == .t., "Lectura lógica E2" )
   AssertTrue( oRd:GetDate( 2, 3 ) == hb_SToD( "20261201" ), "Lectura fecha C2" )
   aArr := oRd:ToArray( .t. )
   AssertTrue( Len( aArr ) == 4 .and. Len( aArr[ 1 ] ) == 6, "ToArray 4x6" )
   oRd:Close()
   ? "[OK] Lectura verificada con TRsXlsxReader (4 filas x 6 columnas)"

   // -----------------------------------------------------------------------
   // 3. Importar Excel -> DBF (+ .fpt Memo) y abrirlo con Harbour DBFCDX
   // -----------------------------------------------------------------------
   nImpDbf := RsXlsx_XlsToDbf( cXlsx1, cDbfFile, 1, .t. )
   AssertTrue( nImpDbf == 3, "RsXlsx_XlsToDbf debe importar 3 registros" )
   AssertTrue( File( cDbfFile ), "Archivo DBF creado" )

   USE ( cDbfFile ) ALIAS "FACIMP" NEW SHARED VIA "DBFCDX"
   AssertTrue( ! NetErr(), "Apertura nativa DBFCDX en Harbour sin errores" )
   AssertTrue( FACIMP->( LastRec() ) == 3, "LastRec() en Harbour == 3" )
   AssertTrue( AllTrim( FACIMP->NUMERO ) == "F-2026-001", "Campo NUMERO en DBF" )
   AssertTrue( Abs( FACIMP->IMPORTE - 1540.50 ) < 0.01, "Campo IMPORTE en DBF" )
   AssertTrue( FACIMP->PAGADO == .t., "Campo PAGADO lógico en DBF" )
   AssertTrue( FACIMP->FECHA == hb_SToD( "20261201" ), "Campo FECHA en DBF" )
   AssertTrue( AllTrim( FACIMP->DETALLE ) == AllTrim( cMemoLargo ), "Campo Memo FPT leído por Harbour DBFCDX" )
   ? "[OK] DBF + Memo FPT importado desde Excel y verificado con RDD DBFCDX de Harbour"

   // -----------------------------------------------------------------------
   // 4. Exportar tanto desde el ALIAS abierto como desde el DBF en disco
   // -----------------------------------------------------------------------
   AssertTrue( RsXlsx_AliasToXlsx( "FACIMP", cXlsxFromAlias, "DesdeAlias" ) == 3, "Exportación desde Alias Harbour" )
   FACIMP->( dbCloseArea() )

   nExpDbf := RsXlsx_DbfToXlsx( cDbfFile, cXlsxFromDbf, "DesdeDbfRust", .t. )
   AssertTrue( nExpDbf == 3, "Exportación directa DBF -> XLSX en Rust" )
   ? "[OK] Exportación DBF -> XLSX verificada (vía Alias Harbour y vía motor directo Rust)"

   // -----------------------------------------------------------------------
   // 5. Importar Excel -> SQLite y exportar consulta SQL -> Excel
   // -----------------------------------------------------------------------
   nImpSql := RsXlsx_XlsToSqlite( cXlsx1, cSqliteFile, "facturas", 1, .t., .t. )
   AssertTrue( nImpSql == 3, "RsXlsx_XlsToSqlite debe importar 3 filas" )

   nExpSql := RsXlsx_SqliteToXlsx( cSqliteFile, ;
      "SELECT NUMERO, CLIENTE, IMPORTE FROM facturas WHERE IMPORTE >= 1500 ORDER BY IMPORTE DESC", ;
      cXlsxFromSql, "Mayores1500" )
   AssertTrue( nExpSql == 2, "Consulta SQLite filtrada debe exportar 2 facturas (>= 1500)" )
   ? "[OK] Puente bidireccional Excel <-> SQLite verificado (2 facturas filtradas por SQL)"

   ? "=== TODAS LAS PRUEBAS DE RXLS SUPERADAS CON EXITO ==="

return nil

static procedure AssertTrue( lCond, cMsg )
   if ! lCond
      ? "FALLO DE ASERCION:", cMsg
      ? "Ultimo error DLL:", RsXlsx_LastError()
      ErrorLevel( 1 )
      QUIT
   endif
return
