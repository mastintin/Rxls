//----------------------------------------------------------------------------//
// Rxls - Motor Excel (.xlsx/.xlsm/.xls/.xlsb/.ods) + DBF + SQLite para
// Harbour, xHarbour y FiveWin (Windows 32 y 64 bits)
//
// Incluye:
//   1. TRsXlsx / TRxls (+ Sheet & Format) -> Creación .xlsx/.xlsm (base 1)
//   2. TRsXlsxReader / TRxlsReader        -> Lectura .xls/.xlsx/.xlsm/.xlsb/.ods (base 1)
//   3. Funciones directas DBF / SQLite / Array / TXBrowse
//
// Licencia: MIT - https://github.com/mastintin/Rxls
//----------------------------------------------------------------------------//

#include "hbclass.ch"
#include "rxls.ch"

//----------------------------------------------------------------------------//
// Utilidades públicas de librería y colores
//----------------------------------------------------------------------------//

function Rxls_Version()
return RXLS_C_VERSION()

function Rxls_LastError()
return RXLS_C_LAST_ERROR()

function Rxls_SetDllPath( cDllPath )
return RXLS_C_SET_DLL_PATH( cDllPath )

function Rxls_IsLoaded()
return RXLS_C_LOAD()

// Convierte COLORREF de Windows/FiveWin (0x00BBGGRR de nRGB()) a RGB Hex (0xRRGGBB)
function Rxls_WinRgbToHex( nColorRef )
   local nR, nG, nB
   if ! HB_ISNUMERIC( nColorRef ) .or. nColorRef < 0
      return -1
   endif
   nR := hb_bitAnd( nColorRef, 255 )
   nG := hb_bitAnd( hb_bitShift( nColorRef, -8 ), 255 )
   nB := hb_bitAnd( hb_bitShift( nColorRef, -16 ), 255 )
return hb_bitShift( nR, 16 ) + hb_bitShift( nG, 8 ) + nB

// Acepta entero 0xRRGGBB o cadena "#2E5B88" / "2E5B88", devuelve entero >= 0 o -1
function Rxls_ParseColor( uColor )
   local cHex
   if uColor == nil
      return -1
   endif
   if HB_ISNUMERIC( uColor )
      return If( uColor < 0, -1, hb_bitAnd( Int( uColor ), 0xFFFFFF ) )
   endif
   if HB_ISCHAR( uColor )
      cHex := AllTrim( uColor )
      if Left( cHex, 1 ) == "#"
         cHex := SubStr( cHex, 2 )
      elseif Upper( Left( cHex, 2 ) ) == "0X"
         cHex := SubStr( cHex, 3 )
      endif
      if Len( cHex ) == 6
         return hb_HexToNum( cHex )
      endif
   endif
return -1

// Convierte índice de columna base 1 a letra Excel (1 -> "A", 27 -> "AA")
function Rxls_ColToLetter( nCol )
   local cOut := ""
   local nRem
   nCol := Int( If( HB_ISNUMERIC( nCol ), nCol, 1 ) )
   do while nCol > 0
      nRem := ( nCol - 1 ) % 26
      cOut := Chr( 65 + nRem ) + cOut
      nCol := Int( ( nCol - 1 ) / 26 )
   enddo
return If( Empty( cOut ), "A", cOut )

// Celda Excel A1 desde fila/col base 1: Rxls_CellRef( 2, 3 ) -> "C2"
function Rxls_CellRef( nRow, nCol, lAbs )
   local cCol := Rxls_ColToLetter( nCol )
   local cRow := LTrim( Str( Int( nRow ) ) )
   if ! Empty( lAbs )
      return "$" + cCol + "$" + cRow
   endif
return cCol + cRow

static function Rxls_CheckFileWritable( cFile )
   local hFile
   if Empty( cFile )
      return .f.
   endif
   if File( cFile )
      hFile := FOpen( cFile, 18 ) // FO_READWRITE + FO_EXCLUSIVE
      if hFile == -1
         return .f.
      endif
      FClose( hFile )
   endif
return .t.

static function Rxls_ResolveFmtId( uFmt )
   if HB_ISOBJECT( uFmt )
      if __ObjHasData( uFmt, "nId" )
         return uFmt:nId
      elseif __ObjHasData( uFmt, "hFormat" )
         return uFmt:hFormat
      endif
   elseif HB_ISNUMERIC( uFmt )
      return Int( uFmt )
   endif
return -1

static function Rxls_ParseIsoDate( cIso )
   local cTrim := AllTrim( If( HB_ISCHAR( cIso ), cIso, "" ) )
   local cYmd
   if Len( cTrim ) >= 10 .and. SubStr( cTrim, 5, 1 ) == "-" .and. SubStr( cTrim, 8, 1 ) == "-"
      cYmd := Left( cTrim, 4 ) + SubStr( cTrim, 6, 2 ) + SubStr( cTrim, 9, 2 )
      return hb_SToD( cYmd )
   endif
return hb_SToD( "" )

//============================================================================//
// 1. CLASE PRINCIPAL TRxls (Base 1: Fila 1, Columna 1 = A1)
//============================================================================//

CLASS TRxls

   DATA hWb              INIT nil
   DATA cFileName        INIT ""
   DATA nActiveSheet     INIT 0     // Índice interno 0-based de la hoja activa
   DATA aSheets          INIT {}
   DATA cLastError       INIT ""
   DATA cDateFormat      INIT "yyyy-mm-dd"
   DATA cDateTimeFormat  INIT "yyyy-mm-dd hh:mm:ss"
   DATA lConstantMemory  INIT .f.

   METHOD New( cFileName, cFirstSheet, lConstantMemory ) CONSTRUCTOR
   METHOD CreateFormat()
   METHOD CloneFormat( oFmt )

   METHOD AddSheet( cName, uTabColor )
   METHOD SelectSheet( uSheet )
   METHOD Sheet( uSheet )
   METHOD SheetCount()
   METHOD SetSheetName( cName, nSheet )
   METHOD SetTabColor( uColor, nSheet )

   METHOD SetProperties( cTitle, cAuthor, cSubject, cCompany, cComment )
   METHOD AddVbaProject( cVbaOrXlsmPath )

   // Escritura de celdas (filas y columnas BASE 1)
   METHOD Say( nRow, nCol, uValue, oFormat, cPicture, nSheet )
   METHOD WriteString( nRow, nCol, cText, oFormat, nSheet )
   METHOD WriteNumber( nRow, nCol, nValue, oFormat, cNumFormat, nSheet )
   METHOD WriteLogical( nRow, nCol, lValue, oFormat, nSheet )
   METHOD WriteDate( nRow, nCol, dDate, oFormat, cDateFormat, nSheet )
   METHOD WriteDateTime( nRow, nCol, tDateTime, oFormat, cDateTimeFormat, nSheet )
   METHOD WriteFormula( nRow, nCol, cFormula, oFormat, nSheet )
   METHOD WriteBlank( nRow, nCol, oFormat, nSheet )
   METHOD WriteUrl( nRow, nCol, cUrl, cText, oFormat, nSheet )
   METHOD AddNote( nRow, nCol, cNote, nSheet )
   METHOD SayImage( nRow, nCol, cImageFile, nScaleW, nScaleH, nSheet )
   METHOD MergeRange( nRow1, nCol1, nRow2, nCol2, cText, oFormat, nSheet )
   METHOD WriteRow( nRow, nStartCol, aValues, oFormat, nSheet )

   // Diseño de hoja, tablas, gráficos e impresión (BASE 1)
   METHOD SetColumnWidth( nCol1, nCol2, nWidth, nSheet )
   METHOD SetRowHeight( nRow, nHeight, nSheet )
   METHOD AutoFit( nSheet )
   METHOD FreezePanes( nFreezeRows, nFreezeCols, nSheet )
   METHOD AutoFilter( nRow1, nCol1, nRow2, nCol2, nSheet )
   METHOD AddTable( nRow1, nCol1, nRow2, nCol2, cName, aHeaders, lTotalRow, nSheet )
   METHOD AddChart( nRow, nCol, nChartType, cTitle, cValRange, cCatRange, cSeriesName, nWidthPx, nHeightPx, nSheet )
   METHOD SetupPage( lLandscape, nPaperSize, nFitPagesWide, nFitPagesTall, nSheet )
   METHOD Protect( cPassword, nSheet )
   METHOD SetGridlines( lVisible, nSheet )

   METHOD Save( cFileName, lOpen )
   METHOD Close()
   MESSAGE End METHOD Close

ENDCLASS

METHOD New( cFileName, cFirstSheet, lConstantMemory ) CLASS TRxls
   ::cFileName       := If( HB_ISCHAR( cFileName ), AllTrim( cFileName ), "" )
   ::lConstantMemory := ! Empty( lConstantMemory )
   ::aSheets         := {}

   if ! RXLS_C_LOAD()
      ::cLastError := "No se pudo cargar rxls32.dll / rxls64.dll"
      return Self
   endif

   ::hWb := RXLS_C_WB_CREATE( If( ::lConstantMemory, 1, 0 ) )
   if Empty( ::hWb )
      ::cLastError := RXLS_C_LAST_ERROR()
      return Self
   endif

   if ! Empty( cFirstSheet )
      ::AddSheet( cFirstSheet )
   endif
return Self

METHOD CreateFormat() CLASS TRxls
return TRxlsFormat():New( Self )

METHOD CloneFormat( oFmt ) CLASS TRxls
   local nSrc := Rxls_ResolveFmtId( oFmt )
   local nNew
   if Empty( ::hWb )
      return TRxlsFormat():New( Self )
   endif
   nNew := RXLS_C_FMT_CLONE( ::hWb, nSrc )
return TRxlsFormat():FromId( Self, nNew )

METHOD AddSheet( cName, uTabColor ) CLASS TRxls
   local nIdx, oSheet, nClr
   if Empty( ::hWb )
      return nil
   endif
   nIdx := RXLS_C_WB_ADD_SHEET( ::hWb, If( HB_ISCHAR( cName ), cName, "" ) )
   if nIdx < 0
      ::cLastError := RXLS_C_LAST_ERROR()
      return nil
   endif
   ::nActiveSheet := nIdx
   if uTabColor != nil
      nClr := Rxls_ParseColor( uTabColor )
      if nClr >= 0
         RXLS_C_WB_SET_TAB_COLOR( ::hWb, nIdx, nClr )
      endif
   endif
   oSheet := TRxlsSheet():New( Self, nIdx + 1, If( HB_ISCHAR( cName ), cName, "Sheet" + LTrim( Str( nIdx + 1 ) ) ) )
   AAdd( ::aSheets, oSheet )
return oSheet

static function Rxls_EnsureSheet0( oSelf, nSheet1 )
   local nIdx0
   if Empty( oSelf:hWb )
      return -1
   endif
   if Len( oSelf:aSheets ) == 0 .and. RXLS_C_WB_SHEET_COUNT( oSelf:hWb ) == 0
      oSelf:AddSheet( "Hoja1" )
   endif
   if HB_ISNUMERIC( nSheet1 ) .and. nSheet1 >= 1
      nIdx0 := Int( nSheet1 ) - 1
   else
      nIdx0 := oSelf:nActiveSheet
   endif
return nIdx0

METHOD SelectSheet( uSheet ) CLASS TRxls
   local i
   if HB_ISNUMERIC( uSheet ) .and. uSheet >= 1 .and. uSheet <= ::SheetCount()
      ::nActiveSheet := Int( uSheet ) - 1
   elseif HB_ISCHAR( uSheet )
      for i := 1 to Len( ::aSheets )
         if Upper( AllTrim( ::aSheets[ i ]:cName ) ) == Upper( AllTrim( uSheet ) )
            ::nActiveSheet := i - 1
            exit
         endif
      next
   endif
return Self

METHOD Sheet( uSheet ) CLASS TRxls
   ::SelectSheet( uSheet )
   if ::nActiveSheet + 1 <= Len( ::aSheets )
      return ::aSheets[ ::nActiveSheet + 1 ]
   endif
return nil

METHOD SheetCount() CLASS TRxls
   if Empty( ::hWb )
      return 0
   endif
return RXLS_C_WB_SHEET_COUNT( ::hWb )

METHOD SetSheetName( cName, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   if nIdx0 >= 0 .and. ! Empty( cName )
      if RXLS_C_WB_SET_SHEET_NAME( ::hWb, nIdx0, cName ) == RXLS_OK
         if nIdx0 + 1 <= Len( ::aSheets )
            ::aSheets[ nIdx0 + 1 ]:cName := cName
         endif
      else
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD SetTabColor( uColor, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nClr  := Rxls_ParseColor( uColor )
   if nIdx0 >= 0 .and. nClr >= 0
      RXLS_C_WB_SET_TAB_COLOR( ::hWb, nIdx0, nClr )
   endif
return Self

METHOD SetProperties( cTitle, cAuthor, cSubject, cCompany, cComment ) CLASS TRxls
   if ! Empty( ::hWb )
      RXLS_C_WB_SET_PROPERTIES( ::hWb, ;
         If( HB_ISCHAR( cTitle ), cTitle, "" ), ;
         If( HB_ISCHAR( cAuthor ), cAuthor, "" ), ;
         If( HB_ISCHAR( cSubject ), cSubject, "" ), ;
         If( HB_ISCHAR( cCompany ), cCompany, "" ), ;
         If( HB_ISCHAR( cComment ), cComment, "" ) )
   endif
return Self

METHOD AddVbaProject( cVbaOrXlsmPath ) CLASS TRxls
   if Empty( ::hWb ) .or. Empty( cVbaOrXlsmPath )
      return .f.
   endif
   if RXLS_C_WB_ADD_VBA_PROJECT( ::hWb, cVbaOrXlsmPath ) != RXLS_OK
      ::cLastError := RXLS_C_LAST_ERROR()
      return .f.
   endif
return .t.

METHOD WriteString( nRow, nCol, cText, oFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nFmt  := Rxls_ResolveFmtId( oFormat )
   if nIdx0 >= 0 .and. nRow >= 1 .and. nCol >= 1
      if RXLS_C_WS_WRITE_STRING( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, If( HB_ISCHAR( cText ), cText, hb_ValToStr( cText ) ), nFmt ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD WriteNumber( nRow, nCol, nValue, oFormat, cNumFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local oTmpFmt, nFmt
   if nIdx0 < 0 .or. nRow < 1 .or. nCol < 1
      return Self
   endif
   if ! Empty( cNumFormat )
      oTmpFmt := If( HB_ISOBJECT( oFormat ), ::CloneFormat( oFormat ), ::CreateFormat() )
      oTmpFmt:NumFormat( cNumFormat )
      nFmt := oTmpFmt:nId
   else
      nFmt := Rxls_ResolveFmtId( oFormat )
   endif
   if RXLS_C_WS_WRITE_NUMBER( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, nValue, nFmt ) != RXLS_OK
      ::cLastError := RXLS_C_LAST_ERROR()
   endif
return Self

METHOD WriteLogical( nRow, nCol, lValue, oFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nFmt  := Rxls_ResolveFmtId( oFormat )
   if nIdx0 >= 0 .and. nRow >= 1 .and. nCol >= 1
      if RXLS_C_WS_WRITE_BOOLEAN( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, If( ! Empty( lValue ), 1, 0 ), nFmt ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD WriteDate( nRow, nCol, dDate, oFormat, cDateFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local oTmpFmt, nFmt, cFmt
   if nIdx0 < 0 .or. nRow < 1 .or. nCol < 1
      return Self
   endif
   if Empty( dDate )
      return ::WriteBlank( nRow, nCol, oFormat, nSheet )
   endif
   cFmt := If( ! Empty( cDateFormat ), cDateFormat, If( HB_ISOBJECT( oFormat ), "", ::cDateFormat ) )
   if ! Empty( cFmt )
      oTmpFmt := If( HB_ISOBJECT( oFormat ), ::CloneFormat( oFormat ), ::CreateFormat() )
      oTmpFmt:NumFormat( cFmt )
      nFmt := oTmpFmt:nId
   else
      nFmt := Rxls_ResolveFmtId( oFormat )
   endif
   if RXLS_C_WS_WRITE_DATE( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, Year( dDate ), Month( dDate ), Day( dDate ), nFmt ) != RXLS_OK
      ::cLastError := RXLS_C_LAST_ERROR()
   endif
return Self

METHOD WriteDateTime( nRow, nCol, tDateTime, oFormat, cDateTimeFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local oTmpFmt, nFmt, cFmt, nSecFloat, nSec, nMilli
   if nIdx0 < 0 .or. nRow < 1 .or. nCol < 1
      return Self
   endif
   if Empty( tDateTime )
      return ::WriteBlank( nRow, nCol, oFormat, nSheet )
   endif
   cFmt := If( ! Empty( cDateTimeFormat ), cDateTimeFormat, If( HB_ISOBJECT( oFormat ), "", ::cDateTimeFormat ) )
   if ! Empty( cFmt )
      oTmpFmt := If( HB_ISOBJECT( oFormat ), ::CloneFormat( oFormat ), ::CreateFormat() )
      oTmpFmt:NumFormat( cFmt )
      nFmt := oTmpFmt:nId
   else
      nFmt := Rxls_ResolveFmtId( oFormat )
   endif
   nSecFloat := hb_Sec( tDateTime )
   nSec      := Int( nSecFloat )
   nMilli    := Int( Round( ( nSecFloat - nSec ) * 1000.0, 0 ) )
   if RXLS_C_WS_WRITE_DATETIME( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, ;
         Year( tDateTime ), Month( tDateTime ), Day( tDateTime ), ;
         hb_Hour( tDateTime ), hb_Minute( tDateTime ), nSec, nMilli, nFmt ) != RXLS_OK
      ::cLastError := RXLS_C_LAST_ERROR()
   endif
return Self

METHOD WriteFormula( nRow, nCol, cFormula, oFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nFmt  := Rxls_ResolveFmtId( oFormat )
   if nIdx0 >= 0 .and. nRow >= 1 .and. nCol >= 1 .and. ! Empty( cFormula )
      if RXLS_C_WS_WRITE_FORMULA( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, cFormula, nFmt ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD WriteBlank( nRow, nCol, oFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nFmt  := Rxls_ResolveFmtId( oFormat )
   if nIdx0 >= 0 .and. nRow >= 1 .and. nCol >= 1 .and. nFmt >= 0
      RXLS_C_WS_WRITE_BLANK( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, nFmt )
   endif
return Self

METHOD Say( nRow, nCol, uValue, oFormat, cPicture, nSheet ) CLASS TRxls
   local cType := ValType( uValue )
   do case
   case cType == "U"
      ::WriteBlank( nRow, nCol, oFormat, nSheet )
   case cType == "C" .or. cType == "M"
      if Left( LTrim( uValue ), 1 ) == "=" .and. Len( LTrim( uValue ) ) > 1
         ::WriteFormula( nRow, nCol, LTrim( uValue ), oFormat, nSheet )
      else
         ::WriteString( nRow, nCol, uValue, oFormat, nSheet )
      endif
   case cType == "N"
      ::WriteNumber( nRow, nCol, uValue, oFormat, cPicture, nSheet )
   case cType == "D"
      ::WriteDate( nRow, nCol, uValue, oFormat, cPicture, nSheet )
   case cType == "T"
      ::WriteDateTime( nRow, nCol, uValue, oFormat, cPicture, nSheet )
   case cType == "L"
      ::WriteLogical( nRow, nCol, uValue, oFormat, nSheet )
   otherwise
      ::WriteString( nRow, nCol, hb_ValToStr( uValue ), oFormat, nSheet )
   endcase
return Self

METHOD WriteRow( nRow, nStartCol, aValues, oFormat, nSheet ) CLASS TRxls
   local i, nCol
   nCol := If( HB_ISNUMERIC( nStartCol ) .and. nStartCol >= 1, Int( nStartCol ), 1 )
   if HB_ISARRAY( aValues )
      for i := 1 to Len( aValues )
         ::Say( nRow, nCol + i - 1, aValues[ i ], oFormat, nil, nSheet )
      next
   endif
return Self

METHOD WriteUrl( nRow, nCol, cUrl, cText, oFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nFmt  := Rxls_ResolveFmtId( oFormat )
   if nIdx0 >= 0 .and. nRow >= 1 .and. nCol >= 1 .and. ! Empty( cUrl )
      if RXLS_C_WS_WRITE_URL( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, cUrl, If( HB_ISCHAR( cText ), cText, "" ), nFmt ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD AddNote( nRow, nCol, cNote, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   if nIdx0 >= 0 .and. nRow >= 1 .and. nCol >= 1 .and. ! Empty( cNote )
      if RXLS_C_WS_INSERT_NOTE( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, cNote ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD SayImage( nRow, nCol, cImageFile, nScaleW, nScaleH, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nSw   := If( HB_ISNUMERIC( nScaleW ) .and. nScaleW > 0, nScaleW, 1.0 )
   local nSh   := If( HB_ISNUMERIC( nScaleH ) .and. nScaleH > 0, nScaleH, 1.0 )
   if nIdx0 >= 0 .and. nRow >= 1 .and. nCol >= 1 .and. ! Empty( cImageFile )
      if RXLS_C_WS_INSERT_IMAGE( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, cImageFile, nSw, nSh ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD MergeRange( nRow1, nCol1, nRow2, nCol2, cText, oFormat, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nFmt  := Rxls_ResolveFmtId( oFormat )
   if nIdx0 >= 0 .and. nRow1 >= 1 .and. nCol1 >= 1 .and. nRow2 >= nRow1 .and. nCol2 >= nCol1
      if RXLS_C_WS_MERGE_RANGE( ::hWb, nIdx0, Int( nRow1 ) - 1, Int( nCol1 ) - 1, Int( nRow2 ) - 1, Int( nCol2 ) - 1, If( HB_ISCHAR( cText ), cText, "" ), nFmt ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD SetColumnWidth( nCol1, nCol2, nWidth, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nC2   := If( HB_ISNUMERIC( nCol2 ) .and. nCol2 >= 1, Int( nCol2 ), Int( nCol1 ) )
   if nIdx0 >= 0 .and. nCol1 >= 1 .and. HB_ISNUMERIC( nWidth )
      RXLS_C_WS_SET_COLUMN_WIDTH( ::hWb, nIdx0, Int( nCol1 ) - 1, nC2 - 1, nWidth )
   endif
return Self

METHOD SetRowHeight( nRow, nHeight, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   if nIdx0 >= 0 .and. nRow >= 1 .and. HB_ISNUMERIC( nHeight )
      RXLS_C_WS_SET_ROW_HEIGHT( ::hWb, nIdx0, Int( nRow ) - 1, nHeight )
   endif
return Self

METHOD AutoFit( nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   if nIdx0 >= 0
      RXLS_C_WS_AUTOFIT( ::hWb, nIdx0 )
   endif
return Self

// FreezePanes: nFreezeRows = nº de filas superiores a inmovilizar (ej. 1 = fija fila 1 de cabeceras)
METHOD FreezePanes( nFreezeRows, nFreezeCols, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nR    := If( HB_ISNUMERIC( nFreezeRows ) .and. nFreezeRows >= 0, Int( nFreezeRows ), 1 )
   local nC    := If( HB_ISNUMERIC( nFreezeCols ) .and. nFreezeCols >= 0, Int( nFreezeCols ), 0 )
   if nIdx0 >= 0
      RXLS_C_WS_FREEZE_PANES( ::hWb, nIdx0, nR, nC )
   endif
return Self

METHOD AutoFilter( nRow1, nCol1, nRow2, nCol2, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   if nIdx0 >= 0 .and. nRow1 >= 1 .and. nCol1 >= 1 .and. nRow2 >= nRow1 .and. nCol2 >= nCol1
      RXLS_C_WS_AUTOFILTER( ::hWb, nIdx0, Int( nRow1 ) - 1, Int( nCol1 ) - 1, Int( nRow2 ) - 1, Int( nCol2 ) - 1 )
   endif
return Self

METHOD AddTable( nRow1, nCol1, nRow2, nCol2, cName, aHeaders, lTotalRow, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local cHdr  := "", i
   if HB_ISARRAY( aHeaders )
      for i := 1 to Len( aHeaders )
         cHdr += If( i > 1, "|", "" ) + AllTrim( hb_ValToStr( aHeaders[ i ] ) )
      next
   elseif HB_ISCHAR( aHeaders )
      cHdr := aHeaders
   endif
   if nIdx0 >= 0 .and. nRow1 >= 1 .and. nCol1 >= 1 .and. nRow2 >= nRow1 .and. nCol2 >= nCol1
      if RXLS_C_WS_ADD_TABLE( ::hWb, nIdx0, Int( nRow1 ) - 1, Int( nCol1 ) - 1, Int( nRow2 ) - 1, Int( nCol2 ) - 1, ;
            If( HB_ISCHAR( cName ), cName, "" ), cHdr, If( ! Empty( lTotalRow ), 1, 0 ) ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD AddChart( nRow, nCol, nChartType, cTitle, cValRange, cCatRange, cSeriesName, nWidthPx, nHeightPx, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   local nType := If( HB_ISNUMERIC( nChartType ), Int( nChartType ), RXLS_CHART_COLUMN )
   local nW    := If( HB_ISNUMERIC( nWidthPx ) .and. nWidthPx > 0, Int( nWidthPx ), 480 )
   local nH    := If( HB_ISNUMERIC( nHeightPx ) .and. nHeightPx > 0, Int( nHeightPx ), 300 )
   if nIdx0 >= 0 .and. nRow >= 1 .and. nCol >= 1 .and. ! Empty( cValRange )
      if RXLS_C_WS_ADD_CHART( ::hWb, nIdx0, Int( nRow ) - 1, Int( nCol ) - 1, nType, ;
            If( HB_ISCHAR( cTitle ), cTitle, "" ), ;
            If( HB_ISCHAR( cCatRange ), cCatRange, "" ), ;
            cValRange, ;
            If( HB_ISCHAR( cSeriesName ), cSeriesName, "" ), ;
            nW, nH ) != RXLS_OK
         ::cLastError := RXLS_C_LAST_ERROR()
      endif
   endif
return Self

METHOD SetupPage( lLandscape, nPaperSize, nFitPagesWide, nFitPagesTall, nSheet ) CLASS TRxls
   local nIdx0  := Rxls_EnsureSheet0( Self, nSheet )
   local nPaper := If( HB_ISNUMERIC( nPaperSize ), Int( nPaperSize ), RXLS_PAPER_A4 )
   local nFitW  := If( HB_ISNUMERIC( nFitPagesWide ), Int( nFitPagesWide ), 0 )
   local nFitH  := If( HB_ISNUMERIC( nFitPagesTall ), Int( nFitPagesTall ), 0 )
   if nIdx0 >= 0
      RXLS_C_WS_SETUP_PAGE( ::hWb, nIdx0, If( ! Empty( lLandscape ), 1, 0 ), nPaper, nFitW, nFitH )
   endif
return Self

METHOD Protect( cPassword, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   if nIdx0 >= 0
      RXLS_C_WS_PROTECT( ::hWb, nIdx0, If( HB_ISCHAR( cPassword ), cPassword, "" ) )
   endif
return Self

METHOD SetGridlines( lVisible, nSheet ) CLASS TRxls
   local nIdx0 := Rxls_EnsureSheet0( Self, nSheet )
   if nIdx0 >= 0
      RXLS_C_WS_SET_GRIDLINES( ::hWb, nIdx0, If( lVisible == nil .or. ! Empty( lVisible ), 1, 0 ) )
   endif
return Self

METHOD Save( cFileName, lOpen ) CLASS TRxls
   local cTarget := If( ! Empty( cFileName ), AllTrim( cFileName ), ::cFileName )
   if Empty( ::hWb )
      ::cLastError := "Workbook no inicializado"
      return .f.
   endif
   if Empty( cTarget )
      ::cLastError := "Nombre de archivo Excel vacío"
      return .f.
   endif
   if ! Rxls_CheckFileWritable( cTarget )
      ::cLastError := "El archivo está abierto o bloqueado por otra aplicación: " + cTarget
      return .f.
   endif
   if RXLS_C_WB_SAVE( ::hWb, cTarget ) != RXLS_OK
      ::cLastError := RXLS_C_LAST_ERROR()
      return .f.
   endif
   ::cFileName := cTarget
   if ! Empty( lOpen ) .and. File( cTarget )
      RXLS_C_SHELL_OPEN( cTarget )
   endif
return .t.

METHOD Close() CLASS TRxls
   if ! Empty( ::hWb )
      RXLS_C_WB_CLOSE( ::hWb )
      ::hWb := nil
   endif
return nil

//============================================================================//
// TRxlsSheet - Envoltura cómoda por pestaña (BASE 1)
//============================================================================//

CLASS TRxlsSheet

   DATA oBook
   DATA nIndex   // 1-based
   DATA cName

   METHOD New( oBook, nIndex, cName ) CONSTRUCTOR
   METHOD SetName( cName )             INLINE ::oBook:SetSheetName( cName, ::nIndex ), Self
   METHOD SetTabColor( uColor )        INLINE ::oBook:SetTabColor( uColor, ::nIndex ), Self
   METHOD Say( r, c, uVal, oFmt, cPic ) INLINE ::oBook:Say( r, c, uVal, oFmt, cPic, ::nIndex ), Self
   METHOD WriteString( r, c, cTxt, oFmt ) INLINE ::oBook:WriteString( r, c, cTxt, oFmt, ::nIndex ), Self
   METHOD WriteNumber( r, c, nVal, oFmt, cFmt ) INLINE ::oBook:WriteNumber( r, c, nVal, oFmt, cFmt, ::nIndex ), Self
   METHOD WriteDate( r, c, dVal, oFmt, cFmt ) INLINE ::oBook:WriteDate( r, c, dVal, oFmt, cFmt, ::nIndex ), Self
   METHOD WriteDateTime( r, c, tVal, oFmt, cFmt ) INLINE ::oBook:WriteDateTime( r, c, tVal, oFmt, cFmt, ::nIndex ), Self
   METHOD WriteLogical( r, c, lVal, oFmt ) INLINE ::oBook:WriteLogical( r, c, lVal, oFmt, ::nIndex ), Self
   METHOD WriteFormula( r, c, cFml, oFmt ) INLINE ::oBook:WriteFormula( r, c, cFml, oFmt, ::nIndex ), Self
   METHOD WriteUrl( r, c, cUrl, cTxt, oFmt ) INLINE ::oBook:WriteUrl( r, c, cUrl, cTxt, oFmt, ::nIndex ), Self
   METHOD WriteRow( r, c, aVals, oFmt ) INLINE ::oBook:WriteRow( r, c, aVals, oFmt, ::nIndex ), Self
   METHOD AddNote( r, c, cNote )       INLINE ::oBook:AddNote( r, c, cNote, ::nIndex ), Self
   METHOD SayImage( r, c, cImg, nW, nH ) INLINE ::oBook:SayImage( r, c, cImg, nW, nH, ::nIndex ), Self
   METHOD MergeRange( r1, c1, r2, c2, cTxt, oFmt ) INLINE ::oBook:MergeRange( r1, c1, r2, c2, cTxt, oFmt, ::nIndex ), Self
   METHOD SetColumnWidth( c1, c2, nW ) INLINE ::oBook:SetColumnWidth( c1, c2, nW, ::nIndex ), Self
   METHOD SetRowHeight( r, nH )        INLINE ::oBook:SetRowHeight( r, nH, ::nIndex ), Self
   METHOD AutoFit()                    INLINE ::oBook:AutoFit( ::nIndex ), Self
   METHOD FreezePanes( nRows, nCols )  INLINE ::oBook:FreezePanes( nRows, nCols, ::nIndex ), Self
   METHOD AutoFilter( r1, c1, r2, c2 ) INLINE ::oBook:AutoFilter( r1, c1, r2, c2, ::nIndex ), Self
   METHOD AddTable( r1, c1, r2, c2, cName, aHdr, lTot ) INLINE ::oBook:AddTable( r1, c1, r2, c2, cName, aHdr, lTot, ::nIndex ), Self
   METHOD AddChart( r, c, nT, cTit, cVal, cCat, cSer, nW, nH ) INLINE ::oBook:AddChart( r, c, nT, cTit, cVal, cCat, cSer, nW, nH, ::nIndex ), Self
   METHOD SetupPage( lLand, nPap, nW, nH ) INLINE ::oBook:SetupPage( lLand, nPap, nW, nH, ::nIndex ), Self
   METHOD Protect( cPw )               INLINE ::oBook:Protect( cPw, ::nIndex ), Self
   METHOD SetGridlines( lVis )         INLINE ::oBook:SetGridlines( lVis, ::nIndex ), Self

ENDCLASS

METHOD New( oBook, nIndex, cName ) CLASS TRxlsSheet
   ::oBook  := oBook
   ::nIndex := nIndex
   ::cName  := cName
return Self

//============================================================================//
// TRxlsFormat - Constructor fluido (encadenable) de estilos Excel
//============================================================================//

CLASS TRxlsFormat

   DATA oBook
   DATA nId      INIT -1

   METHOD New( oBook ) CONSTRUCTOR
   METHOD FromId( oBook, nId ) CONSTRUCTOR
   METHOD Font( cName, nSize, lBold, lItalic, nUnderline )
   METHOD Bold()                       INLINE ::Font( nil, 0, .t., nil, nil )
   METHOD Italic()                     INLINE ::Font( nil, 0, nil, .t., nil )
   METHOD Underline( nStyle )          INLINE ::Font( nil, 0, nil, nil, If( HB_ISNUMERIC( nStyle ), nStyle, RXLS_UNDERLINE_SINGLE ) )
   METHOD Color( uTextColor, uBgColor )
   METHOD TextColor( uTextColor )      INLINE ::Color( uTextColor, nil )
   METHOD BgColor( uBgColor )          INLINE ::Color( nil, uBgColor )
   METHOD Align( nHAlign, nVAlign, lWrap, nRotation )
   METHOD Center()                     INLINE ::Align( RXLS_ALIGN_CENTER, RXLS_VALIGN_CENTER )
   METHOD Right()                      INLINE ::Align( RXLS_ALIGN_RIGHT, nil )
   METHOD Wrap()                       INLINE ::Align( nil, nil, .t., 0 )
   METHOD Border( nStyle, uBorderColor )
   METHOD Borders( nLeft, nRight, nTop, nBottom, uBorderColor )
   METHOD NumFormat( cFormat )

ENDCLASS

METHOD New( oBook ) CLASS TRxlsFormat
   ::oBook := oBook
   if HB_ISOBJECT( oBook ) .and. ! Empty( oBook:hWb )
      ::nId := RXLS_C_FMT_CREATE( oBook:hWb )
   endif
return Self

METHOD FromId( oBook, nId ) CLASS TRxlsFormat
   ::oBook := oBook
   ::nId   := nId
return Self

METHOD Font( cName, nSize, lBold, lItalic, nUnderline ) CLASS TRxlsFormat
   if ::nId >= 0 .and. ! Empty( ::oBook:hWb )
      RXLS_C_FMT_SET_FONT( ::oBook:hWb, ::nId, ;
         If( HB_ISCHAR( cName ), cName, "" ), ;
         If( HB_ISNUMERIC( nSize ), nSize, 0.0 ), ;
         If( ! Empty( lBold ), 1, 0 ), ;
         If( ! Empty( lItalic ), 1, 0 ), ;
         If( HB_ISNUMERIC( nUnderline ), Int( nUnderline ), 0 ) )
   endif
return Self

METHOD Color( uTextColor, uBgColor ) CLASS TRxlsFormat
   local nFg := Rxls_ParseColor( uTextColor )
   local nBg := Rxls_ParseColor( uBgColor )
   if ::nId >= 0 .and. ! Empty( ::oBook:hWb )
      RXLS_C_FMT_SET_COLORS( ::oBook:hWb, ::nId, nFg, nBg )
   endif
return Self

METHOD Align( nHAlign, nVAlign, lWrap, nRotation ) CLASS TRxlsFormat
   local nH   := If( HB_ISNUMERIC( nHAlign ), Int( nHAlign ), -1 )
   local nV   := If( HB_ISNUMERIC( nVAlign ), Int( nVAlign ), -1 )
   local nW   := If( ! Empty( lWrap ), 1, 0 )
   local nRot := If( HB_ISNUMERIC( nRotation ), Int( nRotation ), 0 )
   if ::nId >= 0 .and. ! Empty( ::oBook:hWb )
      RXLS_C_FMT_SET_ALIGN( ::oBook:hWb, ::nId, nH, nV, nW, nRot )
   endif
return Self

METHOD Border( nStyle, uBorderColor ) CLASS TRxlsFormat
   local nB := If( HB_ISNUMERIC( nStyle ), Int( nStyle ), RXLS_BORDER_THIN )
return ::Borders( nB, nB, nB, nB, uBorderColor )

METHOD Borders( nLeft, nRight, nTop, nBottom, uBorderColor ) CLASS TRxlsFormat
   local nL   := If( HB_ISNUMERIC( nLeft ), Int( nLeft ), -1 )
   local nR   := If( HB_ISNUMERIC( nRight ), Int( nRight ), -1 )
   local nT   := If( HB_ISNUMERIC( nTop ), Int( nTop ), -1 )
   local nB   := If( HB_ISNUMERIC( nBottom ), Int( nBottom ), -1 )
   local nClr := Rxls_ParseColor( uBorderColor )
   if ::nId >= 0 .and. ! Empty( ::oBook:hWb )
      RXLS_C_FMT_SET_BORDER( ::oBook:hWb, ::nId, nL, nR, nT, nB, nClr )
   endif
return Self

METHOD NumFormat( cFormat ) CLASS TRxlsFormat
   if ::nId >= 0 .and. ! Empty( ::oBook:hWb ) .and. HB_ISCHAR( cFormat )
      RXLS_C_FMT_SET_NUM_FORMAT( ::oBook:hWb, ::nId, cFormat )
   endif
return Self

//============================================================================//
// 2. CLASE LECTORA UNIVERSAL TRxlsReader (.xls, .xlsx, .xlsm, .xlsb, .ods)
//    Numeración de filas, columnas y hojas en BASE 1
//============================================================================//

CLASS TRxlsReader

   DATA hRd          INIT nil
   DATA cFileName    INIT ""
   DATA cLastError   INIT ""
   DATA nRows        INIT 0
   DATA nCols        INIT 0

   METHOD New( cFileName ) CONSTRUCTOR
   METHOD Open( cFileName )
   METHOD IsOpen()               INLINE ! Empty( ::hRd )
   METHOD SheetCount()
   METHOD SheetName( nSheet )
   METHOD SheetNames()
   METHOD SelectSheet( uSheet )
   METHOD RefreshDimensions()
   METHOD RowCount()             INLINE ::nRows
   METHOD ColCount()             INLINE ::nCols
   METHOD CellType( nRow, nCol )
   METHOD GetString( nRow, nCol )
   METHOD GetNumber( nRow, nCol )
   METHOD GetLogical( nRow, nCol )
   METHOD GetDate( nRow, nCol )
   METHOD GetValue( nRow, nCol )
   METHOD ToArray( lTyped )
   METHOD Close()
   MESSAGE End METHOD Close

ENDCLASS

METHOD New( cFileName ) CLASS TRxlsReader
   if ! Empty( cFileName )
      ::Open( cFileName )
   endif
return Self

METHOD Open( cFileName ) CLASS TRxlsReader
   ::Close()
   ::cFileName := AllTrim( If( HB_ISCHAR( cFileName ), cFileName, "" ) )
   if Empty( ::cFileName )
      ::cLastError := "Ruta de hoja de cálculo vacía"
      return .f.
   endif
   if ! RXLS_C_LOAD()
      ::cLastError := "No se pudo cargar rxls32.dll / rxls64.dll"
      return .f.
   endif
   ::hRd := RXLS_C_RD_OPEN( ::cFileName )
   if Empty( ::hRd )
      ::cLastError := RXLS_C_LAST_ERROR()
      return .f.
   endif
   ::RefreshDimensions()
return .t.

METHOD RefreshDimensions() CLASS TRxlsReader
   local nR := 0, nC := 0
   if ! Empty( ::hRd )
      RXLS_C_RD_DIMENSIONS( ::hRd, @nR, @nC )
   endif
   ::nRows := nR
   ::nCols := nC
return nil

METHOD SheetCount() CLASS TRxlsReader
   if Empty( ::hRd )
      return 0
   endif
return RXLS_C_RD_SHEET_COUNT( ::hRd )

METHOD SheetName( nSheet ) CLASS TRxlsReader
   if Empty( ::hRd ) .or. nSheet < 1
      return ""
   endif
return RXLS_C_RD_SHEET_NAME( ::hRd, Int( nSheet ) - 1 )

METHOD SheetNames() CLASS TRxlsReader
   local aList := {}, i, nTotal := ::SheetCount()
   for i := 1 to nTotal
      AAdd( aList, ::SheetName( i ) )
   next
return aList

METHOD SelectSheet( uSheet ) CLASS TRxlsReader
   local nRet := -1
   if Empty( ::hRd )
      return .f.
   endif
   if HB_ISNUMERIC( uSheet ) .and. uSheet >= 1
      nRet := RXLS_C_RD_SELECT_SHEET( ::hRd, Int( uSheet ) - 1 )
   elseif HB_ISCHAR( uSheet ) .and. ! Empty( uSheet )
      nRet := RXLS_C_RD_SELECT_SHEET_BY_NAME( ::hRd, uSheet )
   endif
   if nRet != RXLS_OK
      ::cLastError := RXLS_C_LAST_ERROR()
      return .f.
   endif
   ::RefreshDimensions()
return .t.

METHOD CellType( nRow, nCol ) CLASS TRxlsReader
   if Empty( ::hRd ) .or. nRow < 1 .or. nCol < 1
      return RXLS_CELL_EMPTY
   endif
return RXLS_C_RD_CELL_TYPE( ::hRd, Int( nRow ) - 1, Int( nCol ) - 1 )

METHOD GetString( nRow, nCol ) CLASS TRxlsReader
   if Empty( ::hRd ) .or. nRow < 1 .or. nCol < 1
      return ""
   endif
return RXLS_C_RD_CELL_STRING( ::hRd, Int( nRow ) - 1, Int( nCol ) - 1 )

METHOD GetNumber( nRow, nCol ) CLASS TRxlsReader
   if Empty( ::hRd ) .or. nRow < 1 .or. nCol < 1
      return 0.0
   endif
return RXLS_C_RD_CELL_NUMBER( ::hRd, Int( nRow ) - 1, Int( nCol ) - 1 )

METHOD GetLogical( nRow, nCol ) CLASS TRxlsReader
   if Empty( ::hRd ) .or. nRow < 1 .or. nCol < 1
      return .f.
   endif
return RXLS_C_RD_CELL_BOOL( ::hRd, Int( nRow ) - 1, Int( nCol ) - 1 ) != 0

METHOD GetDate( nRow, nCol ) CLASS TRxlsReader
return Rxls_ParseIsoDate( ::GetString( nRow, nCol ) )

METHOD GetValue( nRow, nCol ) CLASS TRxlsReader
   local nType := ::CellType( nRow, nCol )
   local cIso
   do case
   case nType == RXLS_CELL_EMPTY
      return nil
   case nType == RXLS_CELL_STRING
      return ::GetString( nRow, nCol )
   case nType == RXLS_CELL_NUMBER
      return ::GetNumber( nRow, nCol )
   case nType == RXLS_CELL_BOOL
      return ::GetLogical( nRow, nCol )
   case nType == RXLS_CELL_DATETIME
      cIso := ::GetString( nRow, nCol )
      if Len( cIso ) == 10
         return Rxls_ParseIsoDate( cIso )
      endif
      return cIso
   otherwise
      return ::GetString( nRow, nCol )
   endcase
return nil

METHOD ToArray( lTyped ) CLASS TRxlsReader
   local aGrid := {}, aRow, r, c
   local lUseTypes := ( lTyped == nil .or. ! Empty( lTyped ) )
   if Empty( ::hRd ) .or. ::nRows <= 0 .or. ::nCols <= 0
      return aGrid
   endif
   for r := 1 to ::nRows
      aRow := Array( ::nCols )
      for c := 1 to ::nCols
         aRow[ c ] := If( lUseTypes, ::GetValue( r, c ), ::GetString( r, c ) )
      next
      AAdd( aGrid, aRow )
   next
return aGrid

METHOD Close() CLASS TRxlsReader
   if ! Empty( ::hRd )
      RXLS_C_RD_CLOSE( ::hRd )
      ::hRd := nil
   endif
   ::nRows := 0
   ::nCols := 0
return nil

//============================================================================//
// 3. FUNCIONES DIRECTAS DE ALTO NIVEL (DBF, SQLite, Array y TXBrowse)
//============================================================================//

// Importa cualquier .xls / .xlsx / .xlsm / .xlsb / .ods directamente a .dbf (+ .fpt si hay memos)
// Devuelve número de registros importados (>= 0), o código negativo en caso de error.
function Rxls_XlsToDbf( cXlsFile, cDbfFile, nSheet, lHasHeader )
   local nSheet0 := If( HB_ISNUMERIC( nSheet ) .and. nSheet >= 1, Int( nSheet ) - 1, 0 )
   local nHdr    := If( lHasHeader == nil .or. ! Empty( lHasHeader ), 1, 0 )
   if ! RXLS_C_LOAD()
      return RXLS_ERR_INTERNAL
   endif
return RXLS_C_IMPORT_TO_DBF( cXlsFile, nSheet0, cDbfFile, nHdr )

// Exporta un archivo .dbf (+ .fpt/.dbt) directamente desde disco en Rust a .xlsx formateado
function Rxls_DbfToXlsx( cDbfFile, cXlsxFile, cSheetName, lSkipDeleted, lOpen )
   local nSkip := If( lSkipDeleted == nil .or. ! Empty( lSkipDeleted ), 1, 0 )
   local nRet
   if ! RXLS_C_LOAD()
      return RXLS_ERR_INTERNAL
   endif
   if ! Rxls_CheckFileWritable( cXlsxFile )
      return RXLS_ERR_IO
   endif
   nRet := RXLS_C_EXPORT_DBF_TO_XLSX( cDbfFile, cXlsxFile, If( HB_ISCHAR( cSheetName ), cSheetName, "" ), nSkip )
   if nRet >= 0 .and. ! Empty( lOpen ) .and. File( cXlsxFile )
      RXLS_C_SHELL_OPEN( cXlsxFile )
   endif
return nRet

// Exporta el área DBF ABIERTA en Harbour (respetando índice CDX activo, SET FILTER, OrdScope)
function Rxls_AliasToXlsx( cAlias, cXlsxFile, cSheetName, lOpen )
   local nOldArea := Select()
   local aStruct, nFields, oXls, oHdrFmt, nRow, i, nRecNo
   if ! Empty( cAlias )
      dbSelectArea( cAlias )
   endif
   if Empty( Alias() )
      dbSelectArea( nOldArea )
      return -1
   endif

   aStruct := dbStruct()
   nFields := Len( aStruct )
   nRecNo  := RecNo()

   oXls := TRxls():New( cXlsxFile, If( ! Empty( cSheetName ), cSheetName, Alias() ) )
   if Empty( oXls:hWb )
      dbSelectArea( nOldArea )
      return -1
   endif

   oHdrFmt := oXls:CreateFormat():Font( "Calibri", 11, .t. ):Color( 0xFFFFFF, 0x1F4E78 ):Center():Border( RXLS_BORDER_THIN )

   for i := 1 to nFields
      oXls:WriteString( 1, i, aStruct[ i ][ 1 ], oHdrFmt )
   next

   nRow := 2
   dbGoTop()
   do while ! Eof()
      for i := 1 to nFields
         if aStruct[ i ][ 2 ] == "C" .or. aStruct[ i ][ 2 ] == "M"
            oXls:WriteString( nRow, i, RTrim( FieldGet( i ) ) )
         elseif aStruct[ i ][ 2 ] == "N" .and. aStruct[ i ][ 4 ] > 0
            oXls:WriteNumber( nRow, i, FieldGet( i ), nil, "#,##0." + Replicate( "0", aStruct[ i ][ 4 ] ) )
         else
            oXls:Say( nRow, i, FieldGet( i ) )
         endif
      next
      nRow++
      dbSkip()
   enddo

   if nRecNo > 0 .and. nRecNo <= LastRec()
      dbGoTo( nRecNo )
   endif

   oXls:FreezePanes( 1, 0 )
   if nRow > 2 .and. nFields > 0
      oXls:AutoFilter( 1, 1, nRow - 1, nFields )
   endif
   oXls:AutoFit()

   if ! oXls:Save( cXlsxFile, lOpen )
      oXls:Close()
      dbSelectArea( nOldArea )
      return -1
   endif
   oXls:Close()
   dbSelectArea( nOldArea )
return nRow - 2

// Importa cualquier .xls / .xlsx / .xlsm / .xlsb / .ods directamente a SQLite (.db / .sqlite)
function Rxls_XlsToSqlite( cXlsFile, cDbFile, cTableName, nSheet, lHasHeader, lDropExisting )
   local nSheet0 := If( HB_ISNUMERIC( nSheet ) .and. nSheet >= 1, Int( nSheet ) - 1, 0 )
   local nHdr    := If( lHasHeader == nil .or. ! Empty( lHasHeader ), 1, 0 )
   local nDrop   := If( lDropExisting == nil .or. ! Empty( lDropExisting ), 1, 0 )
   if ! RXLS_C_LOAD()
      return RXLS_ERR_INTERNAL
   endif
return RXLS_C_IMPORT_TO_SQLITE( cXlsFile, nSheet0, cDbFile, If( Empty( cTableName ), "imported_sheet", cTableName ), nHdr, nDrop )

// Exporta una tabla o consulta SELECT de SQLite directamente a .xlsx formateado
function Rxls_SqliteToXlsx( cDbFile, cSqlOrTable, cXlsxFile, cSheetName, lOpen )
   local nRet
   if ! RXLS_C_LOAD()
      return RXLS_ERR_INTERNAL
   endif
   if ! Rxls_CheckFileWritable( cXlsxFile )
      return RXLS_ERR_IO
   endif
   nRet := RXLS_C_EXPORT_SQLITE_TO_XLSX( cDbFile, cSqlOrTable, cXlsxFile, If( HB_ISCHAR( cSheetName ), cSheetName, "" ) )
   if nRet >= 0 .and. ! Empty( lOpen ) .and. File( cXlsxFile )
      RXLS_C_SHELL_OPEN( cXlsxFile )
   endif
return nRet

// Lee una hoja Excel (.xls / .xlsx / .xlsm / .xlsb / .ods) en un Array 2D nativo de Harbour
function Rxls_XlsToArray( cXlsFile, uSheet, lTyped )
   local oRd := TRxlsReader():New( cXlsFile )
   local aData := {}
   if ! oRd:IsOpen()
      return aData
   endif
   if uSheet != nil
      oRd:SelectSheet( uSheet )
   endif
   aData := oRd:ToArray( lTyped )
   oRd:Close()
return aData

// Exporta un Array 2D de Harbour a .xlsx
function Rxls_ArrayToXlsx( aData, cXlsxFile, aHeaders, cSheetName, lOpen )
   local oXls, oHdrFmt, nStartRow := 1, r, nCols := 0
   if ! HB_ISARRAY( aData ) .or. Empty( cXlsxFile )
      return .f.
   endif
   oXls := TRxls():New( cXlsxFile, If( ! Empty( cSheetName ), cSheetName, "Datos" ) )
   if Empty( oXls:hWb )
      return .f.
   endif
   if HB_ISARRAY( aHeaders ) .and. Len( aHeaders ) > 0
      oHdrFmt := oXls:CreateFormat():Font( "Calibri", 11, .t. ):Color( 0xFFFFFF, 0x1F4E78 ):Center():Border( RXLS_BORDER_THIN )
      oXls:WriteRow( 1, 1, aHeaders, oHdrFmt )
      nCols := Len( aHeaders )
      nStartRow := 2
   endif
   for r := 1 to Len( aData )
      if HB_ISARRAY( aData[ r ] )
         nCols := Max( nCols, Len( aData[ r ] ) )
         oXls:WriteRow( nStartRow + r - 1, 1, aData[ r ] )
      else
         nCols := Max( nCols, 1 )
         oXls:Say( nStartRow + r - 1, 1, aData[ r ] )
      endif
   next
   if nStartRow == 2
      oXls:FreezePanes( 1, 0 )
      if Len( aData ) > 0 .and. nCols > 0
         oXls:AutoFilter( 1, 1, Len( aData ) + 1, nCols )
      endif
   endif
   oXls:AutoFit()
   r := oXls:Save( cXlsxFile, lOpen )
   oXls:Close()
return r

// Exporta un TXBrowse de FiveWin directamente a .xlsx respetando columnas visibles, cabeceras y valores
function Rxls_XBrowseToXlsx( oBrw, cXlsxFile, cSheetName, lOpen )
   local oXls, oHdrFmt, aCols := {}, oCol, i, nCols, nRow, uBookMark, uVal, lOk
   if ! HB_ISOBJECT( oBrw ) .or. Empty( cXlsxFile )
      return .f.
   endif

   if __ObjHasData( oBrw, "aCols" ) .and. HB_ISARRAY( oBrw:aCols )
      for i := 1 to Len( oBrw:aCols )
         oCol := oBrw:aCols[ i ]
         if ! __ObjHasData( oCol, "lHide" ) .or. ! oCol:lHide
            AAdd( aCols, oCol )
         endif
      next
   endif
   nCols := Len( aCols )
   if nCols == 0
      return .f.
   endif

   oXls := TRxls():New( cXlsxFile, If( ! Empty( cSheetName ), cSheetName, "XBrowse" ) )
   if Empty( oXls:hWb )
      return .f.
   endif

   oHdrFmt := oXls:CreateFormat():Font( "Calibri", 11, .t. ):Color( 0xFFFFFF, 0x1F4E78 ):Center():Border( RXLS_BORDER_THIN )
   for i := 1 to nCols
      oCol := aCols[ i ]
      oXls:WriteString( 1, i, If( __ObjHasData( oCol, "cHeader" ) .and. HB_ISCHAR( oCol:cHeader ), StrTran( oCol:cHeader, Chr( 13 ) + Chr( 10 ), " " ), "Col" + LTrim( Str( i ) ) ), oHdrFmt )
   next

   uBookMark := If( __ObjHasData( oBrw, "bBookMark" ) .and. HB_ISBLOCK( oBrw:bBookMark ), Eval( oBrw:bBookMark ), nil )
   if __ObjHasMethod( oBrw, "GoTop" )
      oBrw:GoTop()
   endif

   nRow := 2
   if __ObjHasData( oBrw, "nLen" ) .and. HB_ISNUMERIC( oBrw:nLen ) .and. oBrw:nLen > 0
      do while nRow - 1 <= oBrw:nLen
         for i := 1 to nCols
            oCol := aCols[ i ]
            if __ObjHasMethod( oCol, "Value" )
               uVal := oCol:Value()
            elseif __ObjHasData( oCol, "bEditValue" ) .and. HB_ISBLOCK( oCol:bEditValue )
               uVal := Eval( oCol:bEditValue )
            else
               uVal := nil
            endif
            oXls:Say( nRow, i, uVal )
         next
         nRow++
         if ! __ObjHasData( oBrw, "bSkip" ) .or. ! HB_ISBLOCK( oBrw:bSkip ) .or. Eval( oBrw:bSkip, 1 ) != 1
            exit
         endif
      enddo
   endif

   if uBookMark != nil .and. __ObjHasData( oBrw, "bBookMark" ) .and. HB_ISBLOCK( oBrw:bBookMark )
      Eval( oBrw:bBookMark, uBookMark )
   endif

   oXls:FreezePanes( 1, 0 )
   if nRow > 2
      oXls:AutoFilter( 1, 1, nRow - 1, nCols )
   endif
   oXls:AutoFit()
   lOk := oXls:Save( cXlsxFile, lOpen )
   oXls:Close()
return lOk

//============================================================================//
// 4. ALIAS DE CLASES Y FUNCIONES TRsXlsx / RsXlsx_*
//============================================================================//

CLASS TRsXlsx FROM TRxls
ENDCLASS

CLASS TRsXlsxSheet FROM TRxlsSheet
ENDCLASS

CLASS TRsXlsxFormat FROM TRxlsFormat
ENDCLASS

CLASS TRsXlsxReader FROM TRxlsReader
ENDCLASS

function RsXlsx_Version()
return Rxls_Version()

function RsXlsx_LastError()
return Rxls_LastError()

function RsXlsx_XlsToDbf( cXlsFile, cDbfFile, nSheet, lHasHeader )
return Rxls_XlsToDbf( cXlsFile, cDbfFile, nSheet, lHasHeader )

function RsXlsx_DbfToXlsx( cDbfFile, cXlsxFile, cSheetName, lSkipDeleted, lOpen )
return Rxls_DbfToXlsx( cDbfFile, cXlsxFile, cSheetName, lSkipDeleted, lOpen )

function RsXlsx_AliasToXlsx( cAlias, cXlsxFile, cSheetName, lOpen )
return Rxls_AliasToXlsx( cAlias, cXlsxFile, cSheetName, lOpen )

function RsXlsx_XlsToSqlite( cXlsFile, cDbFile, cTableName, nSheet, lHasHeader, lDropExisting )
return Rxls_XlsToSqlite( cXlsFile, cDbFile, cTableName, nSheet, lHasHeader, lDropExisting )

function RsXlsx_SqliteToXlsx( cDbFile, cSqlOrTable, cXlsxFile, cSheetName, lOpen )
return Rxls_SqliteToXlsx( cDbFile, cSqlOrTable, cXlsxFile, cSheetName, lOpen )

function RsXlsx_XlsToArray( cXlsFile, uSheet, lTyped )
return Rxls_XlsToArray( cXlsFile, uSheet, lTyped )

function RsXlsx_ArrayToXlsx( aData, cXlsxFile, aHeaders, cSheetName, lOpen )
return Rxls_ArrayToXlsx( aData, cXlsxFile, aHeaders, cSheetName, lOpen )

function RsXlsx_XBrowseToXlsx( oBrw, cXlsxFile, cSheetName, lOpen )
return Rxls_XBrowseToXlsx( oBrw, cXlsxFile, cSheetName, lOpen )

//============================================================================//
// PUENTE C DINÁMICO (LoadLibrary + GetProcAddress)
// Compatible con BCC32, BCC64, MSVC32, MSVC64, MinGW, Harbour y xHarbour.
// No requiere enlazar ninguna .lib estática ni FiveWin.ch.
//============================================================================//

#pragma BEGINDUMP

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <stdint.h>
#include "hbapi.h"

typedef const char* (__stdcall *PFN_rxls_version)(void);
typedef int32_t     (__stdcall *PFN_rxls_last_error)(char*, uint32_t);

typedef void*   (__stdcall *PFN_wb_create)(int32_t);
typedef void    (__stdcall *PFN_wb_close)(void*);
typedef int32_t (__stdcall *PFN_wb_save)(void*, const char*);
typedef int32_t (__stdcall *PFN_wb_set_properties)(void*, const char*, const char*, const char*, const char*, const char*);
typedef int32_t (__stdcall *PFN_wb_add_vba)(void*, const char*);
typedef int32_t (__stdcall *PFN_wb_add_sheet)(void*, const char*);
typedef int32_t (__stdcall *PFN_wb_sheet_count)(void*);
typedef int32_t (__stdcall *PFN_wb_set_sheet_name)(void*, int32_t, const char*);
typedef int32_t (__stdcall *PFN_wb_set_tab_color)(void*, int32_t, uint32_t);

typedef int32_t (__stdcall *PFN_fmt_create)(void*);
typedef int32_t (__stdcall *PFN_fmt_clone)(void*, int32_t);
typedef int32_t (__stdcall *PFN_fmt_set_font)(void*, int32_t, const char*, double, int32_t, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_fmt_set_colors)(void*, int32_t, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_fmt_set_align)(void*, int32_t, int32_t, int32_t, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_fmt_set_border)(void*, int32_t, int32_t, int32_t, int32_t, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_fmt_set_num_fmt)(void*, int32_t, const char*);

typedef int32_t (__stdcall *PFN_ws_write_str)(void*, int32_t, uint32_t, uint32_t, const char*, int32_t);
typedef int32_t (__stdcall *PFN_ws_write_num)(void*, int32_t, uint32_t, uint32_t, double, int32_t);
typedef int32_t (__stdcall *PFN_ws_write_bool)(void*, int32_t, uint32_t, uint32_t, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_ws_write_date)(void*, int32_t, uint32_t, uint32_t, int32_t, int32_t, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_ws_write_dt)(void*, int32_t, uint32_t, uint32_t, int32_t, int32_t, int32_t, int32_t, int32_t, int32_t, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_ws_write_blank)(void*, int32_t, uint32_t, uint32_t, int32_t);
typedef int32_t (__stdcall *PFN_ws_write_url)(void*, int32_t, uint32_t, uint32_t, const char*, const char*, int32_t);
typedef int32_t (__stdcall *PFN_ws_insert_note)(void*, int32_t, uint32_t, uint32_t, const char*);
typedef int32_t (__stdcall *PFN_ws_insert_img)(void*, int32_t, uint32_t, uint32_t, const char*, double, double);
typedef int32_t (__stdcall *PFN_ws_merge_range)(void*, int32_t, uint32_t, uint32_t, uint32_t, uint32_t, const char*, int32_t);
typedef int32_t (__stdcall *PFN_ws_set_col_w)(void*, int32_t, uint32_t, uint32_t, double);
typedef int32_t (__stdcall *PFN_ws_set_row_h)(void*, int32_t, uint32_t, double);
typedef int32_t (__stdcall *PFN_ws_autofit)(void*, int32_t);
typedef int32_t (__stdcall *PFN_ws_freeze)(void*, int32_t, uint32_t, uint32_t);
typedef int32_t (__stdcall *PFN_ws_autofilter)(void*, int32_t, uint32_t, uint32_t, uint32_t, uint32_t);
typedef int32_t (__stdcall *PFN_ws_add_table)(void*, int32_t, uint32_t, uint32_t, uint32_t, uint32_t, const char*, const char*, int32_t);
typedef int32_t (__stdcall *PFN_ws_add_chart)(void*, int32_t, uint32_t, uint32_t, int32_t, const char*, const char*, const char*, const char*, uint32_t, uint32_t);
typedef int32_t (__stdcall *PFN_ws_setup_page)(void*, int32_t, int32_t, int32_t, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_ws_protect)(void*, int32_t, const char*);
typedef int32_t (__stdcall *PFN_ws_gridlines)(void*, int32_t, int32_t);

typedef void*   (__stdcall *PFN_rd_open)(const char*);
typedef void    (__stdcall *PFN_rd_close)(void*);
typedef int32_t (__stdcall *PFN_rd_sheet_count)(void*);
typedef int32_t (__stdcall *PFN_rd_sheet_name)(void*, int32_t, char*, uint32_t);
typedef int32_t (__stdcall *PFN_rd_sel_sheet)(void*, int32_t);
typedef int32_t (__stdcall *PFN_rd_sel_name)(void*, const char*);
typedef int32_t (__stdcall *PFN_rd_dims)(void*, uint32_t*, uint32_t*);
typedef int32_t (__stdcall *PFN_rd_cell_type)(void*, uint32_t, uint32_t);
typedef int32_t (__stdcall *PFN_rd_cell_str)(void*, uint32_t, uint32_t, char*, uint32_t);
typedef double  (__stdcall *PFN_rd_cell_num)(void*, uint32_t, uint32_t);
typedef int32_t (__stdcall *PFN_rd_cell_bool)(void*, uint32_t, uint32_t);

typedef int32_t (__stdcall *PFN_imp_sqlite)(const char*, int32_t, const char*, const char*, int32_t, int32_t);
typedef int32_t (__stdcall *PFN_exp_sqlite)(const char*, const char*, const char*, const char*);
typedef int32_t (__stdcall *PFN_imp_dbf)(const char*, int32_t, const char*, int32_t);
typedef int32_t (__stdcall *PFN_exp_dbf)(const char*, const char*, const char*, int32_t);

static HMODULE s_hDll = NULL;
static char    s_szCustomDll[ MAX_PATH ] = { 0 };

static PFN_rxls_version       p_version = NULL;
static PFN_rxls_last_error    p_last_error = NULL;
static PFN_wb_create          p_wb_create = NULL;
static PFN_wb_close           p_wb_close = NULL;
static PFN_wb_save            p_wb_save = NULL;
static PFN_wb_set_properties  p_wb_set_props = NULL;
static PFN_wb_add_vba         p_wb_add_vba = NULL;
static PFN_wb_add_sheet       p_wb_add_sheet = NULL;
static PFN_wb_sheet_count     p_wb_sheet_count = NULL;
static PFN_wb_set_sheet_name  p_wb_set_sheet_name = NULL;
static PFN_wb_set_tab_color   p_wb_set_tab_color = NULL;
static PFN_fmt_create         p_fmt_create = NULL;
static PFN_fmt_clone          p_fmt_clone = NULL;
static PFN_fmt_set_font       p_fmt_set_font = NULL;
static PFN_fmt_set_colors     p_fmt_set_colors = NULL;
static PFN_fmt_set_align      p_fmt_set_align = NULL;
static PFN_fmt_set_border     p_fmt_set_border = NULL;
static PFN_fmt_set_num_fmt    p_fmt_set_num_fmt = NULL;
static PFN_ws_write_str       p_ws_write_str = NULL;
static PFN_ws_write_num       p_ws_write_num = NULL;
static PFN_ws_write_bool      p_ws_write_bool = NULL;
static PFN_ws_write_date      p_ws_write_date = NULL;
static PFN_ws_write_dt        p_ws_write_dt = NULL;
static PFN_ws_write_str       p_ws_write_formula = NULL;
static PFN_ws_write_blank     p_ws_write_blank = NULL;
static PFN_ws_write_url       p_ws_write_url = NULL;
static PFN_ws_insert_note     p_ws_insert_note = NULL;
static PFN_ws_insert_img      p_ws_insert_img = NULL;
static PFN_ws_merge_range     p_ws_merge_range = NULL;
static PFN_ws_set_col_w       p_ws_set_col_w = NULL;
static PFN_ws_set_row_h       p_ws_set_row_h = NULL;
static PFN_ws_autofit         p_ws_autofit = NULL;
static PFN_ws_freeze          p_ws_freeze = NULL;
static PFN_ws_autofilter      p_ws_autofilter = NULL;
static PFN_ws_add_table       p_ws_add_table = NULL;
static PFN_ws_add_chart       p_ws_add_chart = NULL;
static PFN_ws_setup_page      p_ws_setup_page = NULL;
static PFN_ws_protect         p_ws_protect = NULL;
static PFN_ws_gridlines       p_ws_gridlines = NULL;
static PFN_rd_open            p_rd_open = NULL;
static PFN_rd_close           p_rd_close = NULL;
static PFN_rd_sheet_count     p_rd_sheet_count = NULL;
static PFN_rd_sheet_name      p_rd_sheet_name = NULL;
static PFN_rd_sel_sheet       p_rd_sel_sheet = NULL;
static PFN_rd_sel_name        p_rd_sel_name = NULL;
static PFN_rd_dims            p_rd_dims = NULL;
static PFN_rd_cell_type       p_rd_cell_type = NULL;
static PFN_rd_cell_str        p_rd_cell_str = NULL;
static PFN_rd_cell_num        p_rd_cell_num = NULL;
static PFN_rd_cell_bool       p_rd_cell_bool = NULL;
static PFN_imp_sqlite         p_imp_sqlite = NULL;
static PFN_exp_sqlite         p_exp_sqlite = NULL;
static PFN_imp_dbf            p_imp_dbf = NULL;
static PFN_exp_dbf            p_exp_dbf = NULL;

#define RESOLVE_SYM( var, type, name ) \
   var = ( type ) ( void* ) GetProcAddress( s_hDll, name ); \
   if( !( var ) ) { FreeLibrary( s_hDll ); s_hDll = NULL; return 0; }

static int rxls_ensure_loaded( void )
{
   int i;
#if defined( _WIN64 )
   const char* candidates[] = { "rxls64.dll", "rxls64_standalone.dll", "rxls.dll", NULL };
#else
   const char* candidates[] = { "rxls32.dll", "rxls32_standalone.dll", "rxls.dll", NULL };
#endif

   if( s_hDll != NULL )
      return 1;

   if( s_szCustomDll[ 0 ] != '\0' )
      s_hDll = LoadLibraryA( s_szCustomDll );

   for( i = 0; s_hDll == NULL && candidates[ i ] != NULL; ++i )
      s_hDll = LoadLibraryA( candidates[ i ] );

   if( s_hDll == NULL )
      return 0;

   RESOLVE_SYM( p_version,           PFN_rxls_version,      "rxls_version" );
   RESOLVE_SYM( p_last_error,        PFN_rxls_last_error,   "rxls_last_error" );
   RESOLVE_SYM( p_wb_create,         PFN_wb_create,         "rxls_wb_create" );
   RESOLVE_SYM( p_wb_close,          PFN_wb_close,          "rxls_wb_close" );
   RESOLVE_SYM( p_wb_save,           PFN_wb_save,           "rxls_wb_save" );
   RESOLVE_SYM( p_wb_set_props,      PFN_wb_set_properties, "rxls_wb_set_properties" );
   RESOLVE_SYM( p_wb_add_vba,        PFN_wb_add_vba,        "rxls_wb_add_vba_project" );
   RESOLVE_SYM( p_wb_add_sheet,      PFN_wb_add_sheet,      "rxls_wb_add_sheet" );
   RESOLVE_SYM( p_wb_sheet_count,    PFN_wb_sheet_count,    "rxls_wb_sheet_count" );
   RESOLVE_SYM( p_wb_set_sheet_name, PFN_wb_set_sheet_name, "rxls_wb_set_sheet_name" );
   RESOLVE_SYM( p_wb_set_tab_color,  PFN_wb_set_tab_color,  "rxls_wb_set_tab_color" );
   RESOLVE_SYM( p_fmt_create,        PFN_fmt_create,        "rxls_fmt_create" );
   RESOLVE_SYM( p_fmt_clone,         PFN_fmt_clone,         "rxls_fmt_clone" );
   RESOLVE_SYM( p_fmt_set_font,      PFN_fmt_set_font,      "rxls_fmt_set_font" );
   RESOLVE_SYM( p_fmt_set_colors,    PFN_fmt_set_colors,    "rxls_fmt_set_colors" );
   RESOLVE_SYM( p_fmt_set_align,     PFN_fmt_set_align,     "rxls_fmt_set_align" );
   RESOLVE_SYM( p_fmt_set_border,    PFN_fmt_set_border,    "rxls_fmt_set_border" );
   RESOLVE_SYM( p_fmt_set_num_fmt,   PFN_fmt_set_num_fmt,   "rxls_fmt_set_num_format" );
   RESOLVE_SYM( p_ws_write_str,      PFN_ws_write_str,      "rxls_ws_write_string" );
   RESOLVE_SYM( p_ws_write_num,      PFN_ws_write_num,      "rxls_ws_write_number" );
   RESOLVE_SYM( p_ws_write_bool,     PFN_ws_write_bool,     "rxls_ws_write_boolean" );
   RESOLVE_SYM( p_ws_write_date,     PFN_ws_write_date,     "rxls_ws_write_date" );
   RESOLVE_SYM( p_ws_write_dt,       PFN_ws_write_dt,       "rxls_ws_write_datetime" );
   RESOLVE_SYM( p_ws_write_formula,  PFN_ws_write_str,      "rxls_ws_write_formula" );
   RESOLVE_SYM( p_ws_write_blank,    PFN_ws_write_blank,    "rxls_ws_write_blank" );
   RESOLVE_SYM( p_ws_write_url,      PFN_ws_write_url,      "rxls_ws_write_url" );
   RESOLVE_SYM( p_ws_insert_note,    PFN_ws_insert_note,    "rxls_ws_insert_note" );
   RESOLVE_SYM( p_ws_insert_img,     PFN_ws_insert_img,     "rxls_ws_insert_image" );
   RESOLVE_SYM( p_ws_merge_range,    PFN_ws_merge_range,    "rxls_ws_merge_range" );
   RESOLVE_SYM( p_ws_set_col_w,      PFN_ws_set_col_w,      "rxls_ws_set_column_width" );
   RESOLVE_SYM( p_ws_set_row_h,      PFN_ws_set_row_h,      "rxls_ws_set_row_height" );
   RESOLVE_SYM( p_ws_autofit,        PFN_ws_autofit,        "rxls_ws_autofit" );
   RESOLVE_SYM( p_ws_freeze,         PFN_ws_freeze,         "rxls_ws_freeze_panes" );
   RESOLVE_SYM( p_ws_autofilter,     PFN_ws_autofilter,     "rxls_ws_autofilter" );
   RESOLVE_SYM( p_ws_add_table,      PFN_ws_add_table,      "rxls_ws_add_table" );
   RESOLVE_SYM( p_ws_add_chart,      PFN_ws_add_chart,      "rxls_ws_add_chart" );
   RESOLVE_SYM( p_ws_setup_page,     PFN_ws_setup_page,     "rxls_ws_setup_page" );
   RESOLVE_SYM( p_ws_protect,        PFN_ws_protect,        "rxls_ws_protect" );
   RESOLVE_SYM( p_ws_gridlines,      PFN_ws_gridlines,      "rxls_ws_set_gridlines" );
   RESOLVE_SYM( p_rd_open,           PFN_rd_open,           "rxls_rd_open" );
   RESOLVE_SYM( p_rd_close,          PFN_rd_close,          "rxls_rd_close" );
   RESOLVE_SYM( p_rd_sheet_count,    PFN_rd_sheet_count,    "rxls_rd_sheet_count" );
   RESOLVE_SYM( p_rd_sheet_name,     PFN_rd_sheet_name,     "rxls_rd_sheet_name" );
   RESOLVE_SYM( p_rd_sel_sheet,      PFN_rd_sel_sheet,      "rxls_rd_select_sheet" );
   RESOLVE_SYM( p_rd_sel_name,       PFN_rd_sel_name,       "rxls_rd_select_sheet_by_name" );
   RESOLVE_SYM( p_rd_dims,           PFN_rd_dims,           "rxls_rd_dimensions" );
   RESOLVE_SYM( p_rd_cell_type,      PFN_rd_cell_type,      "rxls_rd_cell_type" );
   RESOLVE_SYM( p_rd_cell_str,       PFN_rd_cell_str,       "rxls_rd_cell_string" );
   RESOLVE_SYM( p_rd_cell_num,       PFN_rd_cell_num,       "rxls_rd_cell_number" );
   RESOLVE_SYM( p_rd_cell_bool,      PFN_rd_cell_bool,      "rxls_rd_cell_bool" );
   RESOLVE_SYM( p_imp_sqlite,        PFN_imp_sqlite,        "rxls_import_to_sqlite" );
   RESOLVE_SYM( p_exp_sqlite,        PFN_exp_sqlite,        "rxls_export_sqlite_to_xlsx" );
   RESOLVE_SYM( p_imp_dbf,           PFN_imp_dbf,           "rxls_import_to_dbf" );
   RESOLVE_SYM( p_exp_dbf,           PFN_exp_dbf,           "rxls_export_dbf_to_xlsx" );

   return 1;
}

HB_FUNC_STATIC( RXLS_C_SET_DLL_PATH )
{
   const char* szPath = hb_parc( 1 );
   if( szPath )
   {
      strncpy( s_szCustomDll, szPath, MAX_PATH - 1 );
      s_szCustomDll[ MAX_PATH - 1 ] = '\0';
   }
   hb_retl( rxls_ensure_loaded() != 0 );
}

HB_FUNC_STATIC( RXLS_C_LOAD )
{
   hb_retl( rxls_ensure_loaded() != 0 );
}

HB_FUNC_STATIC( RXLS_C_SHELL_OPEN )
{
   const char* szFile = hb_parc( 1 );
   if( szFile && szFile[ 0 ] )
   {
      typedef HINSTANCE (__stdcall *PFN_ShellExecA)(HWND, LPCSTR, LPCSTR, LPCSTR, LPCSTR, INT);
      HMODULE hShell = LoadLibraryA( "shell32.dll" );
      if( hShell )
      {
         PFN_ShellExecA pShellExec = ( PFN_ShellExecA ) ( void* ) GetProcAddress( hShell, "ShellExecuteA" );
         if( pShellExec )
            pShellExec( NULL, "open", szFile, NULL, NULL, SW_SHOWNORMAL );
         FreeLibrary( hShell );
      }
   }
}

HB_FUNC_STATIC( RXLS_C_VERSION )
{
   hb_retc( rxls_ensure_loaded() ? p_version() : "" );
}

HB_FUNC_STATIC( RXLS_C_LAST_ERROR )
{
   char szBuf[ 1024 ];
   if( !rxls_ensure_loaded() )
   {
      hb_retc( "DLL rxls32/64.dll no encontrada" );
      return;
   }
   szBuf[ 0 ] = '\0';
   p_last_error( szBuf, sizeof( szBuf ) );
   hb_retc( szBuf );
}

HB_FUNC_STATIC( RXLS_C_WB_CREATE )
{
   hb_retptr( rxls_ensure_loaded() ? p_wb_create( hb_parni( 1 ) ) : NULL );
}

HB_FUNC_STATIC( RXLS_C_WB_CLOSE )
{
   if( rxls_ensure_loaded() && hb_parptr( 1 ) )
      p_wb_close( hb_parptr( 1 ) );
}

HB_FUNC_STATIC( RXLS_C_WB_SAVE )
{
   hb_retni( rxls_ensure_loaded() ? p_wb_save( hb_parptr( 1 ), hb_parc( 2 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WB_SET_PROPERTIES )
{
   hb_retni( rxls_ensure_loaded() ? p_wb_set_props( hb_parptr( 1 ), hb_parc( 2 ), hb_parc( 3 ), hb_parc( 4 ), hb_parc( 5 ), hb_parc( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WB_ADD_VBA_PROJECT )
{
   hb_retni( rxls_ensure_loaded() ? p_wb_add_vba( hb_parptr( 1 ), hb_parc( 2 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WB_ADD_SHEET )
{
   hb_retni( rxls_ensure_loaded() ? p_wb_add_sheet( hb_parptr( 1 ), hb_parc( 2 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WB_SHEET_COUNT )
{
   hb_retni( rxls_ensure_loaded() ? p_wb_sheet_count( hb_parptr( 1 ) ) : 0 );
}

HB_FUNC_STATIC( RXLS_C_WB_SET_SHEET_NAME )
{
   hb_retni( rxls_ensure_loaded() ? p_wb_set_sheet_name( hb_parptr( 1 ), hb_parni( 2 ), hb_parc( 3 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WB_SET_TAB_COLOR )
{
   hb_retni( rxls_ensure_loaded() ? p_wb_set_tab_color( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_FMT_CREATE )
{
   hb_retni( rxls_ensure_loaded() ? p_fmt_create( hb_parptr( 1 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_FMT_CLONE )
{
   hb_retni( rxls_ensure_loaded() ? p_fmt_clone( hb_parptr( 1 ), hb_parni( 2 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_FMT_SET_FONT )
{
   hb_retni( rxls_ensure_loaded() ? p_fmt_set_font( hb_parptr( 1 ), hb_parni( 2 ), hb_parc( 3 ), hb_parnd( 4 ), hb_parni( 5 ), hb_parni( 6 ), hb_parni( 7 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_FMT_SET_COLORS )
{
   hb_retni( rxls_ensure_loaded() ? p_fmt_set_colors( hb_parptr( 1 ), hb_parni( 2 ), hb_parni( 3 ), hb_parni( 4 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_FMT_SET_ALIGN )
{
   hb_retni( rxls_ensure_loaded() ? p_fmt_set_align( hb_parptr( 1 ), hb_parni( 2 ), hb_parni( 3 ), hb_parni( 4 ), hb_parni( 5 ), hb_parni( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_FMT_SET_BORDER )
{
   hb_retni( rxls_ensure_loaded() ? p_fmt_set_border( hb_parptr( 1 ), hb_parni( 2 ), hb_parni( 3 ), hb_parni( 4 ), hb_parni( 5 ), hb_parni( 6 ), hb_parni( 7 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_FMT_SET_NUM_FORMAT )
{
   hb_retni( rxls_ensure_loaded() ? p_fmt_set_num_fmt( hb_parptr( 1 ), hb_parni( 2 ), hb_parc( 3 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_WRITE_STRING )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_write_str( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parc( 5 ), hb_parni( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_WRITE_NUMBER )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_write_num( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parnd( 5 ), hb_parni( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_WRITE_BOOLEAN )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_write_bool( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parni( 5 ), hb_parni( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_WRITE_DATE )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_write_date( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parni( 5 ), hb_parni( 6 ), hb_parni( 7 ), hb_parni( 8 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_WRITE_DATETIME )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_write_dt( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parni( 5 ), hb_parni( 6 ), hb_parni( 7 ), hb_parni( 8 ), hb_parni( 9 ), hb_parni( 10 ), hb_parni( 11 ), hb_parni( 12 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_WRITE_FORMULA )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_write_formula( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parc( 5 ), hb_parni( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_WRITE_BLANK )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_write_blank( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parni( 5 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_WRITE_URL )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_write_url( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parc( 5 ), hb_parc( 6 ), hb_parni( 7 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_INSERT_NOTE )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_insert_note( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parc( 5 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_INSERT_IMAGE )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_insert_img( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parc( 5 ), hb_parnd( 6 ), hb_parnd( 7 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_MERGE_RANGE )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_merge_range( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), ( uint32_t ) hb_parnl( 5 ), ( uint32_t ) hb_parnl( 6 ), hb_parc( 7 ), hb_parni( 8 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_SET_COLUMN_WIDTH )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_set_col_w( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parnd( 5 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_SET_ROW_HEIGHT )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_set_row_h( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), hb_parnd( 4 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_AUTOFIT )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_autofit( hb_parptr( 1 ), hb_parni( 2 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_FREEZE_PANES )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_freeze( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_AUTOFILTER )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_autofilter( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), ( uint32_t ) hb_parnl( 5 ), ( uint32_t ) hb_parnl( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_ADD_TABLE )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_add_table( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), ( uint32_t ) hb_parnl( 5 ), ( uint32_t ) hb_parnl( 6 ), hb_parc( 7 ), hb_parc( 8 ), hb_parni( 9 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_ADD_CHART )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_add_chart( hb_parptr( 1 ), hb_parni( 2 ), ( uint32_t ) hb_parnl( 3 ), ( uint32_t ) hb_parnl( 4 ), hb_parni( 5 ), hb_parc( 6 ), hb_parc( 7 ), hb_parc( 8 ), hb_parc( 9 ), ( uint32_t ) hb_parnl( 10 ), ( uint32_t ) hb_parnl( 11 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_SETUP_PAGE )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_setup_page( hb_parptr( 1 ), hb_parni( 2 ), hb_parni( 3 ), hb_parni( 4 ), hb_parni( 5 ), hb_parni( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_PROTECT )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_protect( hb_parptr( 1 ), hb_parni( 2 ), hb_parc( 3 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_WS_SET_GRIDLINES )
{
   hb_retni( rxls_ensure_loaded() ? p_ws_gridlines( hb_parptr( 1 ), hb_parni( 2 ), hb_parni( 3 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_RD_OPEN )
{
   hb_retptr( rxls_ensure_loaded() ? p_rd_open( hb_parc( 1 ) ) : NULL );
}

HB_FUNC_STATIC( RXLS_C_RD_CLOSE )
{
   if( rxls_ensure_loaded() && hb_parptr( 1 ) )
      p_rd_close( hb_parptr( 1 ) );
}

HB_FUNC_STATIC( RXLS_C_RD_SHEET_COUNT )
{
   hb_retni( rxls_ensure_loaded() ? p_rd_sheet_count( hb_parptr( 1 ) ) : 0 );
}

HB_FUNC_STATIC( RXLS_C_RD_SHEET_NAME )
{
   char szName[ 256 ];
   if( !rxls_ensure_loaded() )
   {
      hb_retc( "" );
      return;
   }
   szName[ 0 ] = '\0';
   if( p_rd_sheet_name( hb_parptr( 1 ), hb_parni( 2 ), szName, sizeof( szName ) ) < 0 )
      hb_retc( "" );
   else
      hb_retc( szName );
}

HB_FUNC_STATIC( RXLS_C_RD_SELECT_SHEET )
{
   hb_retni( rxls_ensure_loaded() ? p_rd_sel_sheet( hb_parptr( 1 ), hb_parni( 2 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_RD_SELECT_SHEET_BY_NAME )
{
   hb_retni( rxls_ensure_loaded() ? p_rd_sel_name( hb_parptr( 1 ), hb_parc( 2 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_RD_DIMENSIONS )
{
   uint32_t r = 0, c = 0;
   int32_t rc = -99;
   if( rxls_ensure_loaded() )
      rc = p_rd_dims( hb_parptr( 1 ), &r, &c );
   hb_stornl( ( long ) r, 2 );
   hb_stornl( ( long ) c, 3 );
   hb_retni( rc );
}

HB_FUNC_STATIC( RXLS_C_RD_CELL_TYPE )
{
   hb_retni( rxls_ensure_loaded() ? p_rd_cell_type( hb_parptr( 1 ), ( uint32_t ) hb_parnl( 2 ), ( uint32_t ) hb_parnl( 3 ) ) : 0 );
}

HB_FUNC_STATIC( RXLS_C_RD_CELL_STRING )
{
   void* rd;
   uint32_t r, c;
   int32_t need;
   char szSmall[ 1024 ];

   if( !rxls_ensure_loaded() )
   {
      hb_retc( "" );
      return;
   }
   rd = hb_parptr( 1 );
   r  = ( uint32_t ) hb_parnl( 2 );
   c  = ( uint32_t ) hb_parnl( 3 );
   need = p_rd_cell_str( rd, r, c, NULL, 0 );
   if( need <= 0 )
   {
      hb_retc( "" );
      return;
   }
   if( need < ( int32_t ) sizeof( szSmall ) )
   {
      p_rd_cell_str( rd, r, c, szSmall, sizeof( szSmall ) );
      hb_retclen( szSmall, need );
   }
   else
   {
      char* pBig = ( char* ) hb_xgrab( ( HB_SIZE ) need + 1 );
      p_rd_cell_str( rd, r, c, pBig, ( uint32_t ) ( need + 1 ) );
      hb_retclen( pBig, need );
      hb_xfree( pBig );
   }
}

HB_FUNC_STATIC( RXLS_C_RD_CELL_NUMBER )
{
   hb_retnd( rxls_ensure_loaded() ? p_rd_cell_num( hb_parptr( 1 ), ( uint32_t ) hb_parnl( 2 ), ( uint32_t ) hb_parnl( 3 ) ) : 0.0 );
}

HB_FUNC_STATIC( RXLS_C_RD_CELL_BOOL )
{
   hb_retni( rxls_ensure_loaded() ? p_rd_cell_bool( hb_parptr( 1 ), ( uint32_t ) hb_parnl( 2 ), ( uint32_t ) hb_parnl( 3 ) ) : 0 );
}

HB_FUNC_STATIC( RXLS_C_IMPORT_TO_SQLITE )
{
   hb_retni( rxls_ensure_loaded() ? p_imp_sqlite( hb_parc( 1 ), hb_parni( 2 ), hb_parc( 3 ), hb_parc( 4 ), hb_parni( 5 ), hb_parni( 6 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_EXPORT_SQLITE_TO_XLSX )
{
   hb_retni( rxls_ensure_loaded() ? p_exp_sqlite( hb_parc( 1 ), hb_parc( 2 ), hb_parc( 3 ), hb_parc( 4 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_IMPORT_TO_DBF )
{
   hb_retni( rxls_ensure_loaded() ? p_imp_dbf( hb_parc( 1 ), hb_parni( 2 ), hb_parc( 3 ), hb_parni( 4 ) ) : -99 );
}

HB_FUNC_STATIC( RXLS_C_EXPORT_DBF_TO_XLSX )
{
   hb_retni( rxls_ensure_loaded() ? p_exp_dbf( hb_parc( 1 ), hb_parc( 2 ), hb_parc( 3 ), hb_parni( 4 ) ) : -99 );
}

#pragma ENDDUMP
