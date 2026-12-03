

use std::fs::File;
use std::io::Read;
use std::path::Path;

use crate::escher::{self, Blip};
use crate::xls_styles::XlsStyles;

pub(crate) struct XlsSheetBinary {

    pub(crate) col_infos: Vec<(u16, u16, u16)>,

pub(crate) col_styles: Vec<(u16, u16, u16)>,

    pub(crate) row_styles: Vec<(u16, u16)>,

pub(crate) cell_styles: Vec<(u16, u16, u16)>,

pub(crate) row_heights: Vec<(u16, u16, bool)>,

pub(crate) drawing: Option<Vec<u8>>,
}

pub(crate) struct XlsBinary {

    pub(crate) blips: Vec<Blip>,

    pub(crate) sheets: Vec<XlsSheetBinary>,
    pub(crate) styles: XlsStyles,
}

pub(crate) fn read_xls_binary(source: &Path) -> Option<XlsBinary> {
    let mut container = cfb::CompoundFile::open(File::open(source).ok()?).ok()?;
    let mut stream = ["/Workbook", "/Book"]
        .into_iter()
        .find_map(|name| container.open_stream(name).ok())?;
    let mut data = Vec::new();
    stream.read_to_end(&mut data).ok()?;
    if data.is_empty() {
        return None;
    }
    Some(walk(&data))
}

struct Record {
    at: usize,
    id: u16,
    len: usize,
}

fn scan(data: &[u8]) -> Vec<Record> {
    let mut out = Vec::new();
    let mut pos = 0usize;
    while pos + 4 <= data.len() {
        let id = u16::from_le_bytes([data[pos], data[pos + 1]]);
        let len = u16::from_le_bytes([data[pos + 2], data[pos + 3]]) as usize;
        let at = pos;
        pos += 4 + len;

if pos > data.len() {
            break;
        }
        out.push(Record { at, id, len });
    }
    out
}

fn payload<'a>(data: &'a [u8], record: &Record) -> &'a [u8] {
    &data[record.at + 4..record.at + 4 + record.len]
}

fn payload_with_continues(data: &[u8], records: &[Record], index: usize) -> Vec<u8> {
    let mut out = payload(data, &records[index]).to_vec();
    for record in records.iter().skip(index + 1) {
        if record.id != 0x003C {
            break;
        }
        out.extend_from_slice(payload(data, record));
    }
    out
}

fn walk(data: &[u8]) -> XlsBinary {
    let records = scan(data);

let mut sheet_bofs: Vec<u32> = Vec::new();
    for record in &records {
        if record.id == 0x0085 && record.len >= 8 {
            let bytes = payload(data, record);
            sheet_bofs.push(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]));
        }
    }
    let mut sheets: Vec<XlsSheetBinary> = sheet_bofs
        .iter()
        .map(|_| XlsSheetBinary {
            col_infos: Vec::new(),
            col_styles: Vec::new(),
            row_styles: Vec::new(),
            cell_styles: Vec::new(),
            row_heights: Vec::new(),
            drawing: None,
        })
        .collect();

    let mut dgg: Vec<u8> = Vec::new();
    let mut styles = XlsStyles::default();
    let mut current: Option<usize> = None;
    let mut index = 0usize;
    while index < records.len() {
        let record = &records[index];
        if record.id == 0x0809 {

current = sheet_bofs.iter().position(|&bof| bof as usize == record.at);
            index += 1;
            continue;
        }
        match current {
            None => match record.id {
                0x00EB => dgg.extend_from_slice(&payload_with_continues(data, &records, index)),
                0x0031 => styles.push_font(payload(data, record)),
                0x041E => styles.push_format(payload(data, record)),
                0x00E0 => styles.push_xf(payload(data, record)),
                0x0092 => styles.set_palette(payload(data, record)),
                _ => {}
            },
            Some(sheet) => match record.id {
                0x00EC => {
                    let bytes = payload_with_continues(data, &records, index);
                    let drawing = sheets[sheet].drawing.get_or_insert_with(Vec::new);
                    drawing.extend_from_slice(&bytes);
                }
                0x007D if record.len >= 6 => {
                    let bytes = payload(data, record);
                    let first = u16::from_le_bytes([bytes[0], bytes[1]]);
                    let last = u16::from_le_bytes([bytes[2], bytes[3]]);
                    let width = u16::from_le_bytes([bytes[4], bytes[5]]);
                    sheets[sheet].col_infos.push((first, last, width));
                    if record.len >= 8 {
                        let ixfe = u16::from_le_bytes([bytes[6], bytes[7]]);
                        if ixfe != 0 && ixfe != 0x0F {
                            sheets[sheet].col_styles.push((first, last, ixfe));
                        }
                    }
                }
                0x0208 if record.len >= 14 => {
                    let bytes = payload(data, record);
                    let row = u16::from_le_bytes([bytes[0], bytes[1]]);
                    let twips = u16::from_le_bytes([bytes[6], bytes[7]]);
                    let grbit = u16::from_le_bytes([bytes[12], bytes[13]]);

                    if twips > 0 {
                        sheets[sheet]
                            .row_heights
                            .push((row, twips, grbit & 0x0040 != 0));
                    }

                    if record.len >= 16 && grbit & 0x0080 != 0 {
                        let ixfe = u16::from_le_bytes([bytes[14], bytes[15]]) & 0x0FFF;
                        if ixfe != 0x0F {
                            sheets[sheet].row_styles.push((row, ixfe));
                        }
                    }
                }

                0x0201 | 0x0203 | 0x027E | 0x00FD | 0x0204 | 0x0006 | 0x0205 | 0x00D6
                    if record.len >= 6 =>
                {
                    let bytes = payload(data, record);
                    let row = u16::from_le_bytes([bytes[0], bytes[1]]);
                    let col = u16::from_le_bytes([bytes[2], bytes[3]]);
                    let ixfe = u16::from_le_bytes([bytes[4], bytes[5]]);
                    sheets[sheet].cell_styles.push((row, col, ixfe));
                }

                0x00BE if record.len >= 8 => {
                    let bytes = payload(data, record);
                    let row = u16::from_le_bytes([bytes[0], bytes[1]]);
                    let first = u16::from_le_bytes([bytes[2], bytes[3]]);
                    for (offset, chunk) in bytes[4..record.len - 2].chunks_exact(2).enumerate() {
                        let ixfe = u16::from_le_bytes([chunk[0], chunk[1]]);
                        sheets[sheet]
                            .cell_styles
                            .push((row, first + offset as u16, ixfe));
                    }
                }

                0x00BD if record.len >= 12 => {
                    let bytes = payload(data, record);
                    let row = u16::from_le_bytes([bytes[0], bytes[1]]);
                    let first = u16::from_le_bytes([bytes[2], bytes[3]]);
                    for (offset, chunk) in bytes[4..record.len - 2].chunks_exact(6).enumerate() {
                        let ixfe = u16::from_le_bytes([chunk[0], chunk[1]]);
                        sheets[sheet]
                            .cell_styles
                            .push((row, first + offset as u16, ixfe));
                    }
                }
                _ => {}
            },
        }
        index += 1;
    }

    let blips = escher::parse_blips(&dgg);
    XlsBinary {
        blips,
        sheets,
        styles,
    }
}
