use rust_xlsxwriter::{Format, workbook::Workbook};
use umya_spreadsheet::{new_file_empty_worksheet, writer};

fn main() {
    // umya-spreadsheet
    let mut book_umya = new_file_empty_worksheet();
    let sheet_umya = book_umya.new_sheet("sheet1").unwrap();

    sheet_umya
        .get_cell_mut((1, 1))
        .set_value_string("Merry Christmas!")
        .get_style_mut()
        .get_font_mut()
        .set_bold(true)
        .set_name("Arial")
        .set_size(18.0);
    sheet_umya.get_row_dimension_mut(&1).set_height(24.0);

    writer::xlsx::write(&book_umya, "greet(umya-spreadsheet).xlsx").unwrap();

    // rust-xlsxwriter
    let mut book_rxw = Workbook::new();
    let sheet_rxw = book_rxw.add_worksheet();
    sheet_rxw
        .write_string_with_format(
            0,
            0,
            "Merry Christmas!",
            &Format::new()
                .set_bold()
                .set_font_name("Arial")
                .set_font_size(18),
        )
        .unwrap();
    sheet_rxw.set_row_height(0, 24).unwrap();
    book_rxw.save("greet(rust-xlsxwriter).xlsx").unwrap();
}
