//! 목록 · 비교표를 엑셀(.xlsx)로 내보낸다. 표 내용은 화면이 만들어 넘긴다.

use rust_xlsxwriter::{Color, Format, FormatAlign, FormatBorder, Workbook, XlsxError};
use serde::Deserialize;
use std::path::Path;

#[derive(Deserialize, Debug)]
pub struct Sheet {
    pub name: String,
    pub columns: Vec<String>,
    #[serde(default)]
    pub widths: Vec<f64>,
    pub rows: Vec<Vec<String>>,
}

pub fn write_xlsx(sheets: &[Sheet], path: &Path) -> Result<(), XlsxError> {
    const FONT: &str = "맑은 고딕";
    let head = Format::new()
        .set_font_name(FONT)
        .set_bold()
        .set_font_color(Color::White)
        .set_background_color(Color::RGB(0x1F3A5F))
        .set_align(FormatAlign::Center)
        .set_align(FormatAlign::VerticalCenter)
        .set_text_wrap();
    let base = Format::new()
        .set_font_name(FONT)
        .set_font_size(10)
        .set_align(FormatAlign::VerticalCenter)
        .set_text_wrap()
        .set_border_bottom(FormatBorder::Thin)
        .set_border_bottom_color(Color::RGB(0xE3E8EF));

    let mut workbook = Workbook::new();
    for sheet in sheets {
        let ws = workbook.add_worksheet();
        // 시트 이름에 못 쓰는 글자는 바꾸고 31자로 자른다.
        let name: String = sheet.name.chars().map(|c| if "[]:*?/\\".contains(c) { '_' } else { c }).take(31).collect();
        ws.set_name(if name.trim().is_empty() { "시트" } else { &name })?;
        ws.set_row_height(0, 28)?;
        for (c, column) in sheet.columns.iter().enumerate() {
            ws.write_with_format(0, c as u16, column, &head)?;
            ws.set_column_width(c as u16, *sheet.widths.get(c).unwrap_or(&14.0))?;
        }
        for (r, row) in sheet.rows.iter().enumerate() {
            for (c, value) in row.iter().enumerate() {
                // 숫자는 숫자로 넣어 엑셀에서 바로 계산 · 그래프에 쓸 수 있게 한다.
                match value.trim().parse::<f64>() {
                    Ok(number) if number.is_finite() && !value.trim().is_empty() => {
                        ws.write_number_with_format(r as u32 + 1, c as u16, number, &base)?
                    }
                    _ => ws.write_with_format(r as u32 + 1, c as u16, value, &base)?,
                };
            }
        }
        ws.set_freeze_panes(1, 1)?;
        if !sheet.rows.is_empty() && !sheet.columns.is_empty() {
            ws.autofilter(0, 0, sheet.rows.len() as u32, (sheet.columns.len() - 1) as u16)?;
        }
    }
    workbook.save(path)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::store::temp_dir;

    #[test]
    fn writes_a_workbook() {
        let dir = temp_dir("xlsx");
        let sheets: Vec<Sheet> = serde_json::from_str(
            r#"[{"name":"해석 목록 [12/07]","columns":["날짜","케이스","토크 [N·m]"],"rows":[["2026-12-07","정격","12.5"],["2026-12-07","과부하","n/a"]]},
                {"name":"","columns":[],"rows":[]}]"#,
        )
        .unwrap();
        let path = dir.join("out.xlsx");
        write_xlsx(&sheets, &path).unwrap();
        assert!(std::fs::metadata(&path).unwrap().len() > 1000);
    }
}
