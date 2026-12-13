//----------------------------------------------------------------------------//
// Ejemplo de integración en FiveWin (TRsXlsx / TRxls, TXBrowse, DBF y SQLite)
// Compilar añadiendo fivewin/rxls.prg e include/ al path de includes (-Iinclude)
//----------------------------------------------------------------------------//

#include "FiveWin.ch"
#include "xbrowse.ch"
#include "rxls.ch"

function Main()

   local aVentas := { ;
      { "FAC-2026-01", "Comercial Atlántico S.L.", Date() - 10, 1850.40, .t. }, ;
      { "FAC-2026-02", "Industrias del Norte S.A.", Date() - 5,  3420.00, .t. }, ;
      { "FAC-2026-03", "Talleres Mediterráneo",     Date() - 1,   915.75, .f. }  ;
   }
   local oDlg, oBrw

   DEFINE DIALOG oDlg TITLE "Demo Rxls en FiveWin (" + Rxls_Version() + ")" SIZE 780, 420 PIXEL

   @ 10, 10 XBROWSE oBrw SIZE 370, 155 PIXEL OF oDlg ;
      DATASOURCE aVentas ;
      COLUMNS 1, 2, 3, 4, 5 ;
      HEADERS "Factura", "Cliente", "Fecha", "Importe", "Cobrado" ;
      CELL LINES NOBORDER

   oBrw:CreateFromCode()

   @ 175, 10 BUTTON "Exportar XBrowse -> Excel" SIZE 110, 22 PIXEL OF oDlg ;
      ACTION Rxls_XBrowseToXlsx( oBrw, "xbrowse_ventas.xlsx", "Ventas", .t. )

   @ 175, 130 BUTTON "Informe Multi-Hoja + Gráfico" SIZE 120, 22 PIXEL OF oDlg ;
      ACTION GenerarInformeCompleto()

   @ 175, 260 BUTTON "Importar Excel -> DBF + SQLite" SIZE 120, 22 PIXEL OF oDlg ;
      ACTION ImportarDatos()

   ACTIVATE DIALOG oDlg CENTERED

return nil

static function GenerarInformeCompleto()

   local oXls   := TRsXlsx():New( "informe_ejecutivo.xlsx" )
   local oHoja1 := oXls:AddSheet( "Facturación", "#2E5B88" )
   local oHoja2 := oXls:AddSheet( "Gráfico Trimestral", "#27AE60" )
   local oTit, oHdr, oMoneda

   oXls:SetProperties( "Informe Ejecutivo 2026", "FiveWin + Rxls", "Facturación", "Mi Empresa S.L." )

   oTit    := oXls:CreateFormat():Font( "Calibri", 14, .t. ):Color( "#FFFFFF", "#1F4E78" ):Center()
   oHdr    := oXls:CreateFormat():Font( "Calibri", 11, .t. ):Color( "#FFFFFF", "#2E5B88" ):Center():Border( RXLS_BORDER_THIN )
   oMoneda := oXls:CreateFormat():NumFormat( "#,##0.00 €" ):Border( RXLS_BORDER_THIN )

   // Hoja 1 (coordenadas BASE 1: 1,1 = A1)
   oHoja1:MergeRange( 1, 1, 1, 4, "FACTURACIÓN ANUAL 2026", oTit )
   oHoja1:SetRowHeight( 1, 26 )

   oHoja1:WriteRow( 3, 1, { "Trimestre", "Norte", "Centro", "Total" }, oHdr )
   oHoja1:WriteString( 4, 1, "T1" ) ; oHoja1:WriteNumber( 4, 2, 14500, oMoneda ) ; oHoja1:WriteNumber( 4, 3, 18200, oMoneda ) ; oHoja1:WriteFormula( 4, 4, "=SUM(B4:C4)", oMoneda )
   oHoja1:WriteString( 5, 1, "T2" ) ; oHoja1:WriteNumber( 5, 2, 17800, oMoneda ) ; oHoja1:WriteNumber( 5, 3, 21400, oMoneda ) ; oHoja1:WriteFormula( 5, 4, "=SUM(B5:C5)", oMoneda )
   oHoja1:WriteString( 6, 1, "T3" ) ; oHoja1:WriteNumber( 6, 2, 16100, oMoneda ) ; oHoja1:WriteNumber( 6, 3, 19950, oMoneda ) ; oHoja1:WriteFormula( 6, 4, "=SUM(B6:C6)", oMoneda )
   oHoja1:WriteString( 7, 1, "T4" ) ; oHoja1:WriteNumber( 7, 2, 22300, oMoneda ) ; oHoja1:WriteNumber( 7, 3, 26800, oMoneda ) ; oHoja1:WriteFormula( 7, 4, "=SUM(B7:C7)", oMoneda )

   oHoja1:FreezePanes( 3, 0 )
   oHoja1:AutoFit()
   oHoja1:SetupPage( .t., RXLS_PAPER_A4, 1, 1 )

   // Hoja 2: Gráfico vectorial nativo de Excel apuntando a Hoja 1
   oHoja2:AddChart( 2, 2, RXLS_CHART_COLUMN, "Evolución por Trimestre", ;
      "Facturación!$D$4:$D$7", "Facturación!$A$4:$A$7", "Total €", 600, 360 )

   oXls:Save( nil, .t. )
   oXls:Close()

return nil

static function ImportarDatos()

   local nDbf, nSql

   if ! File( "xbrowse_ventas.xlsx" )
      MsgStop( "Primero pulsa 'Exportar XBrowse -> Excel'" )
      return nil
   endif

   nDbf := Rxls_XlsToDbf( "xbrowse_ventas.xlsx", "ventas_imp.dbf", 1, .t. )
   nSql := Rxls_XlsToSqlite( "xbrowse_ventas.xlsx", "ventas_imp.sqlite", "ventas", 1, .t., .t. )

   MsgInfo( "Registros importados a DBF: " + LTrim( Str( nDbf ) ) + CRLF + ;
            "Registros importados a SQLite: " + LTrim( Str( nSql ) ), "Rxls" )

return nil
