/*
 * rxls.ch - Header & xBase commands for Rxls (Harbour / FiveWin 32 & 64 bits)
 * License: MIT
 */

#ifndef _RXLS_CH
#define _RXLS_CH

/* Status codes */
#define RXLS_OK                         0
#define RXLS_ERR_INVALID_ARG           -1
#define RXLS_ERR_IO                    -2
#define RXLS_ERR_XLSX                  -3
#define RXLS_ERR_READER                -4
#define RXLS_ERR_SQLITE                -5
#define RXLS_ERR_OUT_OF_RANGE          -6
#define RXLS_ERR_INTERNAL             -99

/* Reader cell types */
#define RXLS_CELL_EMPTY                 0
#define RXLS_CELL_STRING                1
#define RXLS_CELL_NUMBER                2
#define RXLS_CELL_BOOL                  3
#define RXLS_CELL_DATETIME              4
#define RXLS_CELL_ERROR                 5

/* Horizontal alignment */
#define RXLS_ALIGN_GENERAL              0
#define RXLS_ALIGN_LEFT                 1
#define RXLS_ALIGN_CENTER               2
#define RXLS_ALIGN_RIGHT                3
#define RXLS_ALIGN_FILL                 4
#define RXLS_ALIGN_JUSTIFY              5

/* Vertical alignment */
#define RXLS_VALIGN_TOP                 1
#define RXLS_VALIGN_CENTER              2
#define RXLS_VALIGN_BOTTOM              3
#define RXLS_VALIGN_JUSTIFY             4

/* Border styles */
#define RXLS_BORDER_NONE                0
#define RXLS_BORDER_THIN                1
#define RXLS_BORDER_MEDIUM              2
#define RXLS_BORDER_DASHED              3
#define RXLS_BORDER_DOTTED              4
#define RXLS_BORDER_THICK               5
#define RXLS_BORDER_DOUBLE              6
#define RXLS_BORDER_HAIR                7

/* Underline styles */
#define RXLS_UNDERLINE_NONE             0
#define RXLS_UNDERLINE_SINGLE           1
#define RXLS_UNDERLINE_DOUBLE           2
#define RXLS_UNDERLINE_SINGLE_ACC       3
#define RXLS_UNDERLINE_DOUBLE_ACC       4

/* Chart types */
#define RXLS_CHART_COLUMN               0
#define RXLS_CHART_BAR                  1
#define RXLS_CHART_LINE                 2
#define RXLS_CHART_PIE                  3
#define RXLS_CHART_AREA                 4
#define RXLS_CHART_DOUGHNUT             5
#define RXLS_CHART_SCATTER              6

/* Standard Excel paper sizes */
#define RXLS_PAPER_LETTER               1
#define RXLS_PAPER_LEGAL                5
#define RXLS_PAPER_A3                   8
#define RXLS_PAPER_A4                   9
#define RXLS_PAPER_A5                  11

/* Hex RGB helper: RXLS_RGB( 46, 91, 136 ) -> 0x2E5B88 */
#translate RXLS_RGB( <r>, <g>, <b> ) => ( hb_bitShift( hb_bitAnd( <r>, 255 ), 16 ) + hb_bitShift( hb_bitAnd( <g>, 255 ), 8 ) + hb_bitAnd( <b>, 255 ) )

/* xBase commands (1-based rows & columns) */
#xcommand DEFINE RXLS <oXls> [FILE <cFile>] [SHEET <cSheet>] [<lConst: CONSTANT_MEMORY>] => ;
          <oXls> := TRsXlsx():New( <cFile>, <cSheet>, <.lConst.> )

#xcommand DEFINE RSXLSX <oXls> [FILE <cFile>] [SHEET <cSheet>] [<lConst: CONSTANT_MEMORY>] => ;
          <oXls> := TRsXlsx():New( <cFile>, <cSheet>, <.lConst.> )

#xcommand DEFINE RXLS FORMAT <oFmt> OF <oXls> => ;
          <oFmt> := <oXls>:CreateFormat()

#xcommand DEFINE RSXLSX FORMAT <oFmt> OF <oXls> => ;
          <oFmt> := <oXls>:CreateFormat()

#xcommand @ <nRow>, <nCol> RXLS SAY <uVal> OF <oTarget> [FORMAT <oFmt>] [PICTURE <cPic>] => ;
          <oTarget>:Say( <nRow>, <nCol>, <uVal>, <oFmt>, <cPic> )

#xcommand @ <nRow>, <nCol> RSXLSX SAY <uVal> OF <oTarget> [FORMAT <oFmt>] [PICTURE <cPic>] => ;
          <oTarget>:Say( <nRow>, <nCol>, <uVal>, <oFmt>, <cPic> )

#endif /* _RXLS_CH */
