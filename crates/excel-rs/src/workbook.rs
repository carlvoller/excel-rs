use super::format::XlsxFormatter;
use crate::error::{ExcelError, Result};
use std::io::{Seek, Write};
use zip::ZipWriter;

use super::sheet::Sheet;

/// A WorkBook represents one excel file.
pub struct WorkBook<W: Write + Seek> {
    formatter: XlsxFormatter<W>,
    sheet_names: Vec<String>,
    use_zip64: bool,
}

impl<W: Write + Seek> WorkBook<W> {
    /// Create a new WorkBook. `writer` is the destination to write the excel file to
    pub fn new(writer: W) -> Self {
        let zip_writer = ZipWriter::new(writer);

        WorkBook {
            formatter: XlsxFormatter::new(zip_writer),
            sheet_names: Vec::new(),
            use_zip64: true,
        }
    }

    /// Set whether worksheets created after this call use ZIP64 extensions.
    /// Defaults to `true`.
    ///
    /// ZIP64 lets a worksheet's XML exceed the 4 GiB limit of a standard zip
    /// entry. Some readers, such as LibreOffice, cannot open xlsx files whose
    /// entries use ZIP64 headers. Pass `false` for files that must open there.
    /// Without ZIP64, a worksheet over 4 GiB returns an error instead of
    /// producing a corrupt file.
    pub fn use_zip64(&mut self, enable: bool) -> &mut Self {
        self.use_zip64 = enable;
        self
    }

    /// Creates a new Sheet with the given name.
    pub fn new_worksheet<'a>(&'a mut self, name: String) -> Result<Sheet<'a, W>> {
        if self.sheet_names.len() == crate::MAX_SHEETS {
            return Err(ExcelError::TooManySheets);
        }

        if self.sheet_names.contains(&name) {
            return Err(ExcelError::SheetAlreadyExists);
        }

        let id = self.sheet_names.len() as u16 + 1;
        self.sheet_names.push(name.clone());
        Sheet::new(name, id, &mut self.formatter.zip_writer, self.use_zip64)
    }

    /// Finish writing to the excel file. This closes the file and wraps up any remaining operations.
    pub fn finish(self) -> Result<W> {
        self.formatter.finish(self.sheet_names)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::sheet::CellType;
    use std::io::{Cursor, Read};

    const ZIP64_EXTRA_FIELD_ID: u16 = 0x0001;

    struct LocalHeader {
        name: String,
        version_needed: u16,
        extra_field_ids: Vec<u16>,
    }

    /// `None` leaves the workbook's default in place.
    fn build_workbook(use_zip64: Option<bool>) -> Vec<u8> {
        let mut wb = WorkBook::new(Cursor::new(Vec::new()));
        if let Some(enable) = use_zip64 {
            wb.use_zip64(enable);
        }

        let mut sheet = wb.new_worksheet("Sheet 1".to_string()).unwrap();
        sheet
            .write_row([b"Name".as_ref(), b"Revenue"].into_iter(), None)
            .unwrap();
        sheet
            .write_row(
                [b"Alice".as_ref(), b"42000"].into_iter(),
                Some(&[CellType::String, CellType::Number]),
            )
            .unwrap();
        sheet.close().unwrap();

        wb.finish().unwrap().into_inner()
    }

    fn u16_at(bytes: &[u8], at: usize) -> u16 {
        u16::from_le_bytes([bytes[at], bytes[at + 1]])
    }

    fn local_headers(bytes: &[u8]) -> Vec<LocalHeader> {
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        (0..archive.len())
            .map(|i| {
                let entry = archive.by_index_raw(i).unwrap();
                let at = entry.header_start() as usize;
                assert_eq!(&bytes[at..at + 4], b"PK\x03\x04");

                let name_len = u16_at(bytes, at + 26) as usize;
                let extra_len = u16_at(bytes, at + 28) as usize;
                let extra_start = at + 30 + name_len;
                let extra = &bytes[extra_start..extra_start + extra_len];

                let mut extra_field_ids = Vec::new();
                let mut pos = 0;
                while pos + 4 <= extra.len() {
                    extra_field_ids.push(u16_at(extra, pos));
                    pos += 4 + u16_at(extra, pos + 2) as usize;
                }

                LocalHeader {
                    name: entry.name().to_string(),
                    version_needed: u16_at(bytes, at + 4),
                    extra_field_ids,
                }
            })
            .collect()
    }

    fn worksheet_header(bytes: &[u8]) -> LocalHeader {
        local_headers(bytes)
            .into_iter()
            .find(|h| h.name == "xl/worksheets/sheet1.xml")
            .unwrap()
    }

    #[test]
    fn worksheets_use_zip64_by_default() {
        let sheet = worksheet_header(&build_workbook(None));
        assert_eq!(sheet.version_needed, 45);
        assert!(sheet.extra_field_ids.contains(&ZIP64_EXTRA_FIELD_ID));
    }

    #[test]
    fn use_zip64_false_writes_no_zip64_headers() {
        let bytes = build_workbook(Some(false));

        for header in local_headers(&bytes) {
            assert!(
                header.version_needed < 45,
                "{} needs zip version {}",
                header.name,
                header.version_needed
            );
            assert!(
                !header.extra_field_ids.contains(&ZIP64_EXTRA_FIELD_ID),
                "{} has a ZIP64 extra field",
                header.name
            );
        }
    }

    #[test]
    fn worksheet_round_trips_with_and_without_zip64() {
        for use_zip64 in [None, Some(false), Some(true)] {
            let bytes = build_workbook(use_zip64);
            let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();

            let mut xml = String::new();
            archive
                .by_name("xl/worksheets/sheet1.xml")
                .unwrap()
                .read_to_string(&mut xml)
                .unwrap();

            assert!(xml.contains("<c t=\"str\"><v>Alice</v></c><c t=\"n\"><v>42000</v></c>"));
            assert!(xml.ends_with("</sheetData></worksheet>"));
        }
    }
}
