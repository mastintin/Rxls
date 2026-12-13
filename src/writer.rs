use std::fs::File;
use std::io::Read;
use std::path::Path;
use std::sync::atomic::{AtomicU64, Ordering};

use flate2::read::DeflateDecoder;
use rust_xlsxwriter::{
    Chart, ChartType, Color, DocProperties, ExcelDateTime, Format, FormatAlign, FormatBorder,
    FormatUnderline, Formula, Image, Note, Table, TableColumn, Url, Workbook, Worksheet,
};

use crate::error::{RxlsError, RXLS_ERR_INVALID_ARG, RXLS_ERR_IO, RXLS_ERR_OUT_OF_RANGE};

static TEMP_COUNTER: AtomicU64 = AtomicU64::new(1);

pub struct WriterSession {
    pub workbook: Workbook,
    pub formats: Vec<Format>,
    pub constant_memory: bool,
}

impl WriterSession {
    pub fn new(constant_memory: bool) -> Self {
        Self {
            workbook: Workbook::new(),
            formats: Vec::new(),
            constant_memory,
        }
    }

    pub fn sheet_count(&mut self) -> i32 {
        self.workbook.worksheets().len() as i32
    }

    pub fn add_sheet(&mut self, name: Option<&str>) -> Result<i32, RxlsError> {
        let idx = self.workbook.worksheets().len() as i32;
        let ws = if self.constant_memory {
            self.workbook.add_worksheet_with_constant_memory()?
        } else {
            self.workbook.add_worksheet()
        };
        if let Some(sheet_name) = name {
            let trimmed = sheet_name.trim();
            if !trimmed.is_empty() {
                ws.set_name(trimmed)?;
            }
        }
        Ok(idx)
    }

    fn ensure_sheet_mut(&mut self, sheet_idx: i32) -> Result<&mut Worksheet, RxlsError> {
        if sheet_idx < 0 {
            return Err(RxlsError::new(
                RXLS_ERR_OUT_OF_RANGE,
                format!("Invalid negative sheet index: {sheet_idx}"),
            ));
        }
        if self.workbook.worksheets().is_empty() && sheet_idx == 0 {
            self.add_sheet(None)?;
        }
        let idx = sheet_idx as usize;
        if idx >= self.workbook.worksheets().len() {
            return Err(RxlsError::new(
                RXLS_ERR_OUT_OF_RANGE,
                format!("Sheet index {sheet_idx} out of range"),
            ));
        }
        Ok(self.workbook.worksheet_from_index(idx)?)
    }

    pub fn get_format_cloned(&self, fmt_id: i32) -> Result<Option<Format>, RxlsError> {
        if fmt_id < 0 {
            return Ok(None);
        }
        let idx = fmt_id as usize;
        let fmt = self.formats.get(idx).ok_or_else(|| {
            RxlsError::new(
                RXLS_ERR_OUT_OF_RANGE,
                format!("Format handle {fmt_id} out of range"),
            )
        })?;
        Ok(Some(fmt.clone()))
    }

    pub fn get_format_mut(&mut self, fmt_id: i32) -> Result<&mut Format, RxlsError> {
        if fmt_id < 0 {
            return Err(RxlsError::new(
                RXLS_ERR_OUT_OF_RANGE,
                format!("Invalid format handle: {fmt_id}"),
            ));
        }
        let idx = fmt_id as usize;
        self.formats.get_mut(idx).ok_or_else(|| {
            RxlsError::new(
                RXLS_ERR_OUT_OF_RANGE,
                format!("Format handle {fmt_id} out of range"),
            )
        })
    }

    pub fn create_format(&mut self) -> i32 {
        let id = self.formats.len() as i32;
        self.formats.push(Format::new());
        id
    }

    pub fn clone_format(&mut self, src_fmt_id: i32) -> Result<i32, RxlsError> {
        let cloned = self
            .get_format_cloned(src_fmt_id)?
            .unwrap_or_else(Format::new);
        let id = self.formats.len() as i32;
        self.formats.push(cloned);
        Ok(id)
    }

    pub fn set_properties(
        &mut self,
        title: Option<&str>,
        author: Option<&str>,
        subject: Option<&str>,
        company: Option<&str>,
        comment: Option<&str>,
    ) {
        let mut props = DocProperties::new();
        if let Some(t) = title.filter(|s| !s.is_empty()) {
            props = props.set_title(t);
        }
        if let Some(a) = author.filter(|s| !s.is_empty()) {
            props = props.set_author(a);
        }
        if let Some(s) = subject.filter(|s| !s.is_empty()) {
            props = props.set_subject(s);
        }
        if let Some(c) = company.filter(|s| !s.is_empty()) {
            props = props.set_company(c);
        }
        if let Some(cm) = comment.filter(|s| !s.is_empty()) {
            props = props.set_comment(cm);
        }
        self.workbook.set_properties(&props);
    }

    pub fn add_vba_project(&mut self, path: &Path) -> Result<(), RxlsError> {
        if !path.exists() {
            return Err(RxlsError::new(
                RXLS_ERR_IO,
                format!("VBA project / XLSM file not found: {}", path.display()),
            ));
        }
        let ext = path
            .extension()
            .and_then(|e| e.to_str())
            .unwrap_or("")
            .to_ascii_lowercase();

        if ext == "xlsm" || is_zip_header(path) {
            let vba_bytes = extract_vba_from_zip(path)?;
            let seq = TEMP_COUNTER.fetch_add(1, Ordering::Relaxed);
            let tmp_path = std::env::temp_dir().join(format!(
                "rxls_vba_{}_{}.bin",
                std::process::id(),
                seq
            ));
            std::fs::write(&tmp_path, &vba_bytes)?;
            let res = self.workbook.add_vba_project(&tmp_path);
            let _ = std::fs::remove_file(&tmp_path);
            res?;
        } else {
            self.workbook.add_vba_project(path)?;
        }
        Ok(())
    }

    pub fn set_sheet_name(&mut self, sheet_idx: i32, name: &str) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.set_name(name)?;
        Ok(())
    }

    pub fn set_tab_color(&mut self, sheet_idx: i32, rgb_hex: u32) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.set_tab_color(Color::RGB(rgb_hex & 0x00FF_FFFF));
        Ok(())
    }

    pub fn write_string(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        text: &str,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        let fmt = self.get_format_cloned(fmt_id)?;
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        if let Some(f) = fmt {
            ws.write_string_with_format(row, col, text, &f)?;
        } else {
            ws.write_string(row, col, text)?;
        }
        Ok(())
    }

    pub fn write_number(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        val: f64,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        let fmt = self.get_format_cloned(fmt_id)?;
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        if let Some(f) = fmt {
            ws.write_number_with_format(row, col, val, &f)?;
        } else {
            ws.write_number(row, col, val)?;
        }
        Ok(())
    }

    pub fn write_boolean(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        val: bool,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        let fmt = self.get_format_cloned(fmt_id)?;
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        if let Some(f) = fmt {
            ws.write_boolean_with_format(row, col, val, &f)?;
        } else {
            ws.write_boolean(row, col, val)?;
        }
        Ok(())
    }

    pub fn write_date(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        year: i32,
        month: i32,
        day: i32,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        if !(1900..=9999).contains(&year) || !(1..=12).contains(&month) || !(1..=31).contains(&day)
        {
            return self.write_blank(sheet_idx, row, col, fmt_id);
        }
        let dt = ExcelDateTime::from_ymd(year as u16, month as u8, day as u8)?;
        let fmt = self
            .get_format_cloned(fmt_id)?
            .unwrap_or_else(|| Format::new().set_num_format("yyyy-mm-dd"));
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.write_datetime_with_format(row, col, &dt, &fmt)?;
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    pub fn write_datetime(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        year: i32,
        month: i32,
        day: i32,
        hour: i32,
        min: i32,
        sec: i32,
        milli: i32,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        if !(1900..=9999).contains(&year) || !(1..=12).contains(&month) || !(1..=31).contains(&day)
        {
            return self.write_blank(sheet_idx, row, col, fmt_id);
        }
        let dt = ExcelDateTime::from_ymd(year as u16, month as u8, day as u8)?.and_hms_milli(
            hour.clamp(0, 23) as u16,
            min.clamp(0, 59) as u8,
            sec.clamp(0, 59) as u8,
            milli.clamp(0, 999) as u16,
        )?;
        let fmt = self
            .get_format_cloned(fmt_id)?
            .unwrap_or_else(|| Format::new().set_num_format("yyyy-mm-dd hh:mm:ss"));
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.write_datetime_with_format(row, col, &dt, &fmt)?;
        Ok(())
    }

    pub fn write_formula(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        formula: &str,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        let fmt = self.get_format_cloned(fmt_id)?;
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        let fml = Formula::new(formula);
        if let Some(f) = fmt {
            ws.write_formula_with_format(row, col, fml, &f)?;
        } else {
            ws.write_formula(row, col, fml)?;
        }
        Ok(())
    }

    pub fn write_blank(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        if let Some(f) = self.get_format_cloned(fmt_id)? {
            let ws = self.ensure_sheet_mut(sheet_idx)?;
            ws.write_blank(row, col, &f)?;
        }
        Ok(())
    }

    pub fn write_url(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        url_str: &str,
        display_text: Option<&str>,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        let fmt = self.get_format_cloned(fmt_id)?;
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        let mut url = Url::new(url_str);
        if let Some(txt) = display_text.filter(|s| !s.is_empty()) {
            url = url.set_text(txt);
        }
        if let Some(f) = fmt {
            ws.write_url_with_format(row, col, &url, &f)?;
        } else {
            ws.write_url(row, col, &url)?;
        }
        Ok(())
    }

    pub fn insert_note(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        text: &str,
    ) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        let note = Note::new(text);
        ws.insert_note(row, col, &note)?;
        Ok(())
    }

    pub fn insert_image(
        &mut self,
        sheet_idx: i32,
        row: u32,
        col: u16,
        image_path: &Path,
        scale_w: f64,
        scale_h: f64,
    ) -> Result<(), RxlsError> {
        let mut img = Image::new(image_path)?;
        if scale_w > 0.0 && (scale_w - 1.0).abs() > f64::EPSILON {
            img = img.set_scale_width(scale_w);
        }
        if scale_h > 0.0 && (scale_h - 1.0).abs() > f64::EPSILON {
            img = img.set_scale_height(scale_h);
        }
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.insert_image(row, col, &img)?;
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    pub fn merge_range(
        &mut self,
        sheet_idx: i32,
        r1: u32,
        c1: u16,
        r2: u32,
        c2: u16,
        text: &str,
        fmt_id: i32,
    ) -> Result<(), RxlsError> {
        let fmt = self.get_format_cloned(fmt_id)?.unwrap_or_default();
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.merge_range(r1, c1, r2, c2, text, &fmt)?;
        Ok(())
    }

    pub fn set_column_width(
        &mut self,
        sheet_idx: i32,
        c1: u16,
        c2: u16,
        width: f64,
    ) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        if c1 == c2 {
            ws.set_column_width(c1, width)?;
        } else {
            ws.set_column_range_width(c1.min(c2), c1.max(c2), width)?;
        }
        Ok(())
    }

    pub fn set_row_height(&mut self, sheet_idx: i32, row: u32, height: f64) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.set_row_height(row, height)?;
        Ok(())
    }

    pub fn autofit(&mut self, sheet_idx: i32) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.autofit();
        Ok(())
    }

    pub fn freeze_panes(&mut self, sheet_idx: i32, row: u32, col: u16) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.set_freeze_panes(row, col)?;
        Ok(())
    }

    pub fn autofilter(
        &mut self,
        sheet_idx: i32,
        r1: u32,
        c1: u16,
        r2: u32,
        c2: u16,
    ) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.autofilter(r1, c1, r2, c2)?;
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    pub fn add_table(
        &mut self,
        sheet_idx: i32,
        r1: u32,
        c1: u16,
        r2: u32,
        c2: u16,
        name: Option<&str>,
        headers_sep: Option<&str>,
        total_row: bool,
    ) -> Result<(), RxlsError> {
        let mut table = Table::new().set_total_row(total_row);
        if let Some(n) = name.filter(|s| !s.trim().is_empty()) {
            table = table.set_name(n.trim());
        }
        if let Some(hdrs) = headers_sep.filter(|s| !s.is_empty()) {
            let sep = if hdrs.contains('|') { '|' } else { '\t' };
            let cols: Vec<TableColumn> = hdrs
                .split(sep)
                .map(|h| TableColumn::new().set_header(h.trim()))
                .collect();
            if !cols.is_empty() {
                table = table.set_columns(&cols);
            }
        }
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.add_table(r1, c1, r2, c2, &table)?;
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    pub fn add_chart(
        &mut self,
        sheet_idx: i32,
        insert_row: u32,
        insert_col: u16,
        chart_type: i32,
        title: Option<&str>,
        cats_range: Option<&str>,
        vals_range: &str,
        series_name: Option<&str>,
        width_px: u32,
        height_px: u32,
    ) -> Result<(), RxlsError> {
        if vals_range.trim().is_empty() {
            return Err(RxlsError::new(
                RXLS_ERR_INVALID_ARG,
                "Chart values range cannot be empty",
            ));
        }
        let ct = match chart_type {
            1 => ChartType::Bar,
            2 => ChartType::Line,
            3 => ChartType::Pie,
            4 => ChartType::Area,
            5 => ChartType::Doughnut,
            6 => ChartType::Scatter,
            _ => ChartType::Column,
        };
        let mut chart = Chart::new(ct);
        if let Some(t) = title.filter(|s| !s.is_empty()) {
            chart.title().set_name(t);
        }
        let series = chart.add_series();
        series.set_values(vals_range);
        if let Some(cats) = cats_range.filter(|s| !s.is_empty()) {
            series.set_categories(cats);
        }
        if let Some(sn) = series_name.filter(|s| !s.is_empty()) {
            series.set_name(sn);
        }
        if width_px > 0 {
            chart.set_width(width_px);
        }
        if height_px > 0 {
            chart.set_height(height_px);
        }
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.insert_chart(insert_row, insert_col, &chart)?;
        Ok(())
    }

    pub fn setup_page(
        &mut self,
        sheet_idx: i32,
        landscape: bool,
        paper_size: i32,
        fit_w: i32,
        fit_h: i32,
    ) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        if landscape {
            ws.set_landscape();
        } else {
            ws.set_portrait();
        }
        if paper_size > 0 {
            ws.set_paper_size(paper_size as u8);
        }
        if fit_w >= 0 && fit_h >= 0 && (fit_w > 0 || fit_h > 0) {
            ws.set_print_fit_to_pages(fit_w as u16, fit_h as u16);
        }
        Ok(())
    }

    pub fn protect_sheet(&mut self, sheet_idx: i32, password: Option<&str>) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        match password.filter(|s| !s.is_empty()) {
            Some(pw) => {
                ws.protect_with_password(pw);
            }
            None => {
                ws.protect();
            }
        }
        Ok(())
    }

    pub fn set_gridlines(&mut self, sheet_idx: i32, visible: bool) -> Result<(), RxlsError> {
        let ws = self.ensure_sheet_mut(sheet_idx)?;
        ws.set_screen_gridlines(visible);
        Ok(())
    }

    pub fn save(&mut self, path: &Path) -> Result<(), RxlsError> {
        if self.workbook.worksheets().is_empty() {
            self.add_sheet(None)?;
        }
        self.workbook.save(path)?;
        Ok(())
    }
}

pub fn apply_font(
    fmt: &mut Format,
    font_name: Option<&str>,
    font_size: f64,
    bold: i32,
    italic: i32,
    underline: i32,
) {
    let mut updated = fmt.clone();
    if let Some(name) = font_name.filter(|s| !s.trim().is_empty()) {
        updated = updated.set_font_name(name.trim());
    }
    if font_size > 0.0 {
        updated = updated.set_font_size(font_size);
    }
    if bold > 0 {
        updated = updated.set_bold();
    }
    if italic > 0 {
        updated = updated.set_italic();
    }
    if underline > 0 {
        let ul = match underline {
            2 => FormatUnderline::Double,
            3 => FormatUnderline::SingleAccounting,
            4 => FormatUnderline::DoubleAccounting,
            _ => FormatUnderline::Single,
        };
        updated = updated.set_underline(ul);
    }
    *fmt = updated;
}

pub fn apply_colors(fmt: &mut Format, fg_rgb: i32, bg_rgb: i32) {
    let mut updated = fmt.clone();
    if fg_rgb >= 0 {
        updated = updated.set_font_color(Color::RGB((fg_rgb as u32) & 0x00FF_FFFF));
    }
    if bg_rgb >= 0 {
        updated = updated.set_background_color(Color::RGB((bg_rgb as u32) & 0x00FF_FFFF));
    }
    *fmt = updated;
}

pub fn apply_align(fmt: &mut Format, h_align: i32, v_align: i32, wrap_text: i32, rotation: i32) {
    let mut updated = fmt.clone();
    if let Some(ha) = map_horizontal_align(h_align) {
        updated = updated.set_align(ha);
    }
    if let Some(va) = map_vertical_align(v_align) {
        updated = updated.set_align(va);
    }
    if wrap_text > 0 {
        updated = updated.set_text_wrap();
    }
    if (-90..=90).contains(&rotation) && rotation != 0 {
        updated = updated.set_rotation(rotation as i16);
    }
    *fmt = updated;
}

pub fn apply_borders(
    fmt: &mut Format,
    left: i32,
    right: i32,
    top: i32,
    bottom: i32,
    border_rgb: i32,
) {
    let mut updated = fmt.clone();
    if let Some(b) = map_border(left) {
        updated = updated.set_border_left(b);
    }
    if let Some(b) = map_border(right) {
        updated = updated.set_border_right(b);
    }
    if let Some(b) = map_border(top) {
        updated = updated.set_border_top(b);
    }
    if let Some(b) = map_border(bottom) {
        updated = updated.set_border_bottom(b);
    }
    if border_rgb >= 0 {
        let clr = Color::RGB((border_rgb as u32) & 0x00FF_FFFF);
        if left > 0 {
            updated = updated.set_border_left_color(clr);
        }
        if right > 0 {
            updated = updated.set_border_right_color(clr);
        }
        if top > 0 {
            updated = updated.set_border_top_color(clr);
        }
        if bottom > 0 {
            updated = updated.set_border_bottom_color(clr);
        }
    }
    *fmt = updated;
}

pub fn apply_num_format(fmt: &mut Format, num_fmt: &str) {
    if !num_fmt.is_empty() {
        *fmt = fmt.clone().set_num_format(num_fmt);
    }
}

fn map_horizontal_align(code: i32) -> Option<FormatAlign> {
    match code {
        0 => Some(FormatAlign::General),
        1 => Some(FormatAlign::Left),
        2 | 6 => Some(FormatAlign::Center),
        3 => Some(FormatAlign::Right),
        4 => Some(FormatAlign::Fill),
        5 | 7 => Some(FormatAlign::Justify),
        _ => None,
    }
}

fn map_vertical_align(code: i32) -> Option<FormatAlign> {
    match code {
        1 | 8 => Some(FormatAlign::Top),
        2 | 10 => Some(FormatAlign::VerticalCenter),
        3 | 9 => Some(FormatAlign::Bottom),
        4 | 11 | 12 => Some(FormatAlign::VerticalJustify),
        _ => None,
    }
}

fn map_border(code: i32) -> Option<FormatBorder> {
    match code {
        0 => Some(FormatBorder::None),
        1 => Some(FormatBorder::Thin),
        2 | 8 | 10 | 12 => Some(FormatBorder::Medium),
        3 | 9 | 11 | 13 => Some(FormatBorder::Dashed),
        4 => Some(FormatBorder::Dotted),
        5 => Some(FormatBorder::Thick),
        6 => Some(FormatBorder::Double),
        7 => Some(FormatBorder::Hair),
        _ => None, // negative = leave unchanged
    }
}

fn is_zip_header(path: &Path) -> bool {
    if let Ok(mut f) = File::open(path) {
        let mut magic = [0u8; 4];
        if f.read_exact(&mut magic).is_ok() {
            return magic == [b'P', b'K', 0x03, 0x04];
        }
    }
    false
}

/// Minimal self-contained ZIP local-entry scanner to extract `xl/vbaProject.bin`
/// directly from an `.xlsm` template without external `zip` crate version coupling.
fn extract_vba_from_zip(path: &Path) -> Result<Vec<u8>, RxlsError> {
    let data = std::fs::read(path)?;
    // Locate End of Central Directory (EOCD: 0x06054b50)
    let min_eocd = 22usize;
    if data.len() < min_eocd {
        return Err(RxlsError::new(RXLS_ERR_IO, "Invalid XLSM/ZIP archive"));
    }
    let search_start = data.len().saturating_sub(65_557);
    let mut eocd_pos = None;
    for i in (search_start..=data.len() - min_eocd).rev() {
        if data[i..i + 4] == [0x50, 0x4B, 0x05, 0x06] {
            eocd_pos = Some(i);
            break;
        }
    }
    let eocd = eocd_pos.ok_or_else(|| {
        RxlsError::new(RXLS_ERR_IO, "Could not locate ZIP central directory in XLSM")
    })?;
    let total_entries = u16::from_le_bytes([data[eocd + 10], data[eocd + 11]]) as usize;
    let cd_offset = u32::from_le_bytes([
        data[eocd + 16],
        data[eocd + 17],
        data[eocd + 18],
        data[eocd + 19],
    ]) as usize;

    let mut pos = cd_offset;
    for _ in 0..total_entries {
        if pos + 46 > data.len() || data[pos..pos + 4] != [0x50, 0x4B, 0x01, 0x02] {
            break;
        }
        let method = u16::from_le_bytes([data[pos + 10], data[pos + 11]]);
        let comp_size = u32::from_le_bytes([
            data[pos + 20],
            data[pos + 21],
            data[pos + 22],
            data[pos + 23],
        ]) as usize;
        let name_len = u16::from_le_bytes([data[pos + 28], data[pos + 29]]) as usize;
        let extra_len = u16::from_le_bytes([data[pos + 30], data[pos + 31]]) as usize;
        let comment_len = u16::from_le_bytes([data[pos + 32], data[pos + 33]]) as usize;
        let local_off = u32::from_le_bytes([
            data[pos + 42],
            data[pos + 43],
            data[pos + 44],
            data[pos + 45],
        ]) as usize;

        if pos + 46 + name_len > data.len() {
            break;
        }
        let entry_name = String::from_utf8_lossy(&data[pos + 46..pos + 46 + name_len]);
        if entry_name.eq_ignore_ascii_case("xl/vbaProject.bin")
            || entry_name.ends_with("/vbaProject.bin")
        {
            if local_off + 30 > data.len() || data[local_off..local_off + 4] != [0x50, 0x4B, 0x03, 0x04] {
                return Err(RxlsError::new(RXLS_ERR_IO, "Corrupt local ZIP header for vbaProject.bin"));
            }
            let l_name = u16::from_le_bytes([data[local_off + 26], data[local_off + 27]]) as usize;
            let l_extra = u16::from_le_bytes([data[local_off + 28], data[local_off + 29]]) as usize;
            let payload_start = local_off + 30 + l_name + l_extra;
            let payload_end = payload_start.saturating_add(comp_size);
            if payload_end > data.len() {
                return Err(RxlsError::new(RXLS_ERR_IO, "Truncated vbaProject.bin payload"));
            }
            let payload = &data[payload_start..payload_end];
            return match method {
                0 => Ok(payload.to_vec()),
                8 => {
                    let mut decoder = DeflateDecoder::new(payload);
                    let mut out = Vec::new();
                    decoder.read_to_end(&mut out)?;
                    Ok(out)
                }
                _ => Err(RxlsError::new(
                    RXLS_ERR_IO,
                    format!("Unsupported ZIP compression method {method} in XLSM"),
                )),
            };
        }

        pos += 46 + name_len + extra_len + comment_len;
    }

    Err(RxlsError::new(
        RXLS_ERR_IO,
        "No xl/vbaProject.bin found inside the provided XLSM file",
    ))
}
