#ifndef RXLS_H
#define RXLS_H

#include <stdint.h>

#ifdef _WIN32
  #define RXLS_CALL __stdcall
#else
  #define RXLS_CALL
#endif

#ifdef __cplusplus
extern "C" {
#endif

/* Status codes */
#define RXLS_OK                0
#define RXLS_ERR_INVALID_ARG  -1
#define RXLS_ERR_IO           -2
#define RXLS_ERR_XLSX         -3
#define RXLS_ERR_READER       -4
#define RXLS_ERR_SQLITE       -5
#define RXLS_ERR_OUT_OF_RANGE -6
#define RXLS_ERR_INTERNAL    -99

/* Reader cell types */
#define RXLS_CELL_EMPTY        0
#define RXLS_CELL_STRING       1
#define RXLS_CELL_NUMBER       2
#define RXLS_CELL_BOOL         3
#define RXLS_CELL_DATETIME     4
#define RXLS_CELL_ERROR        5

/* Version & Error */
const char* RXLS_CALL rxls_version(void);
int32_t     RXLS_CALL rxls_last_error(char* out_buf, uint32_t buf_len);

/* Workbook & Worksheets (Writer) */
void*   RXLS_CALL rxls_wb_create(int32_t constant_memory);
void    RXLS_CALL rxls_wb_close(void* wb);
int32_t RXLS_CALL rxls_wb_save(void* wb, const char* path);
int32_t RXLS_CALL rxls_wb_set_properties(void* wb, const char* title, const char* author, const char* subject, const char* company, const char* comment);
int32_t RXLS_CALL rxls_wb_add_vba_project(void* wb, const char* path);
int32_t RXLS_CALL rxls_wb_add_sheet(void* wb, const char* name);
int32_t RXLS_CALL rxls_wb_sheet_count(void* wb);
int32_t RXLS_CALL rxls_wb_set_sheet_name(void* wb, int32_t sheet_idx, const char* name);
int32_t RXLS_CALL rxls_wb_set_tab_color(void* wb, int32_t sheet_idx, uint32_t rgb_hex);

/* Formats */
int32_t RXLS_CALL rxls_fmt_create(void* wb);
int32_t RXLS_CALL rxls_fmt_clone(void* wb, int32_t src_fmt_id);
int32_t RXLS_CALL rxls_fmt_set_font(void* wb, int32_t fmt_id, const char* font_name, double font_size, int32_t bold, int32_t italic, int32_t underline);
int32_t RXLS_CALL rxls_fmt_set_colors(void* wb, int32_t fmt_id, int32_t fg_rgb, int32_t bg_rgb);
int32_t RXLS_CALL rxls_fmt_set_align(void* wb, int32_t fmt_id, int32_t h_align, int32_t v_align, int32_t wrap_text, int32_t rotation);
int32_t RXLS_CALL rxls_fmt_set_border(void* wb, int32_t fmt_id, int32_t left, int32_t right, int32_t top, int32_t bottom, int32_t border_rgb);
int32_t RXLS_CALL rxls_fmt_set_num_format(void* wb, int32_t fmt_id, const char* num_fmt);

/* Worksheet Cell & Layout Operations (0-based row, col at C FFI level) */
int32_t RXLS_CALL rxls_ws_write_string(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, const char* text, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_write_number(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, double value, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_write_boolean(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, int32_t value, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_write_date(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, int32_t year, int32_t month, int32_t day, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_write_datetime(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, int32_t year, int32_t month, int32_t day, int32_t hour, int32_t min, int32_t sec, int32_t milli, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_write_formula(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, const char* formula, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_write_blank(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_write_url(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, const char* url, const char* text, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_insert_note(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, const char* text);
int32_t RXLS_CALL rxls_ws_insert_image(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col, const char* image_path, double scale_w, double scale_h);
int32_t RXLS_CALL rxls_ws_merge_range(void* wb, int32_t sheet_idx, uint32_t r1, uint32_t c1, uint32_t r2, uint32_t c2, const char* text, int32_t fmt_id);
int32_t RXLS_CALL rxls_ws_set_column_width(void* wb, int32_t sheet_idx, uint32_t c1, uint32_t c2, double width);
int32_t RXLS_CALL rxls_ws_set_row_height(void* wb, int32_t sheet_idx, uint32_t row, double height);
int32_t RXLS_CALL rxls_ws_autofit(void* wb, int32_t sheet_idx);
int32_t RXLS_CALL rxls_ws_freeze_panes(void* wb, int32_t sheet_idx, uint32_t row, uint32_t col);
int32_t RXLS_CALL rxls_ws_autofilter(void* wb, int32_t sheet_idx, uint32_t r1, uint32_t c1, uint32_t r2, uint32_t c2);
int32_t RXLS_CALL rxls_ws_add_table(void* wb, int32_t sheet_idx, uint32_t r1, uint32_t c1, uint32_t r2, uint32_t c2, const char* name, const char* headers_sep, int32_t total_row);
int32_t RXLS_CALL rxls_ws_add_chart(void* wb, int32_t sheet_idx, uint32_t insert_row, uint32_t insert_col, int32_t chart_type, const char* title, const char* cats_range, const char* vals_range, const char* series_name, uint32_t width_px, uint32_t height_px);
int32_t RXLS_CALL rxls_ws_setup_page(void* wb, int32_t sheet_idx, int32_t landscape, int32_t paper_size, int32_t fit_w, int32_t fit_h);
int32_t RXLS_CALL rxls_ws_protect(void* wb, int32_t sheet_idx, const char* password);
int32_t RXLS_CALL rxls_ws_set_gridlines(void* wb, int32_t sheet_idx, int32_t visible);

/* Universal Reader (.xls, .xlsx, .xlsm, .xlsb, .ods) */
void*   RXLS_CALL rxls_rd_open(const char* path);
void    RXLS_CALL rxls_rd_close(void* rd);
int32_t RXLS_CALL rxls_rd_sheet_count(void* rd);
int32_t RXLS_CALL rxls_rd_sheet_name(void* rd, int32_t sheet_idx, char* out_buf, uint32_t buf_len);
int32_t RXLS_CALL rxls_rd_select_sheet(void* rd, int32_t sheet_idx);
int32_t RXLS_CALL rxls_rd_select_sheet_by_name(void* rd, const char* name);
int32_t RXLS_CALL rxls_rd_dimensions(void* rd, uint32_t* out_rows, uint32_t* out_cols);
int32_t RXLS_CALL rxls_rd_cell_type(void* rd, uint32_t row, uint32_t col);
int32_t RXLS_CALL rxls_rd_cell_string(void* rd, uint32_t row, uint32_t col, char* out_buf, uint32_t buf_len);
double  RXLS_CALL rxls_rd_cell_number(void* rd, uint32_t row, uint32_t col);
int32_t RXLS_CALL rxls_rd_cell_bool(void* rd, uint32_t row, uint32_t col);

/* Direct Native Bridges: Excel <-> SQLite & Excel <-> DBF */
int32_t RXLS_CALL rxls_import_to_sqlite(const char* xls_path, int32_t sheet_idx, const char* db_path, const char* table_name, int32_t has_header, int32_t drop_existing);
int32_t RXLS_CALL rxls_export_sqlite_to_xlsx(const char* db_path, const char* sql_or_table, const char* xlsx_path, const char* sheet_name);
int32_t RXLS_CALL rxls_import_to_dbf(const char* xls_path, int32_t sheet_idx, const char* dbf_path, int32_t has_header);
int32_t RXLS_CALL rxls_export_dbf_to_xlsx(const char* dbf_path, const char* xlsx_path, const char* sheet_name, int32_t skip_deleted);

#ifdef __cplusplus
}
#endif

#endif /* RXLS_H */
