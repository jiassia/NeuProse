

use std::collections::HashMap;
use std::path::{Component, Path, PathBuf};

use ironcalc::base::Model;
use ironcalc::base::types::{Cell, CellType, FormulaValue};

use crate::SidecarError;
use crate::recalc::{
    blank_text_literals, pin_unparsable_formulas, references_an_external_workbook,
};
use crate::rels_normalize::load_model;

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExternalLinkStatus {
    pub index: usize,
    pub raw_target: String,

pub source: Option<String>,
    pub reachable: bool,
    pub sheet_names: Vec<String>,
}

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExternalLinkListStatus {
    pub index: usize,
    pub raw_target: String,

pub source: Option<String>,
    pub sheet_names: Vec<String>,
}

#[derive(serde::Serialize, Debug, Clone, Copy, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub enum ExternalLinkCellKind {
    Number,
    Text,
    Boolean,
    Error,
}

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExternalLinkCell {
    pub sheet: String,
    pub row: u32,
    pub column: u32,
    pub formatted: String,
    pub number: Option<f64>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub kind: Option<ExternalLinkCellKind>,
    pub formula: String,
}

#[derive(serde::Serialize)]
pub struct ExternalLinksListing {
    pub links: Vec<ExternalLinkListStatus>,
}

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExternalLinksReport {
    pub links: Vec<ExternalLinkStatus>,
    pub cells: Vec<ExternalLinkCell>,
}

struct LinkEntry {
    index: usize,
    raw_target: String,
    source: Option<PathBuf>,
    sheet_names: Vec<String>,
}

impl LinkEntry {
    fn status(&self) -> ExternalLinkStatus {
        ExternalLinkStatus {
            index: self.index,
            raw_target: self.raw_target.clone(),
            source: self.source_text(),
            reachable: self.reachable(),
            sheet_names: self.sheet_names.clone(),
        }
    }

fn read_status(&self) -> ExternalLinkListStatus {
        ExternalLinkListStatus {
            index: self.index,
            raw_target: self.raw_target.clone(),
            source: self.source_text(),
            sheet_names: self.sheet_names.clone(),
        }
    }

    fn source_text(&self) -> Option<String> {
        self.source
            .as_ref()
            .map(|path| path.to_string_lossy().into_owned())
    }

    fn reachable(&self) -> bool {
        self.source.as_ref().is_some_and(|path| path.is_file())
    }
}

#[derive(Debug, Clone, Copy)]
enum RefSpan {
    Cell(u32, u32),
    Range(u32, u32, u32, u32),
}

impl RefSpan {
    fn bounds(&self) -> (u32, u32, u32, u32) {
        match *self {
            RefSpan::Cell(row, column) => (row, column, row, column),
            RefSpan::Range(r1, c1, r2, c2) => (r1.min(r2), c1.min(c2), r1.max(r2), c1.max(c2)),
        }
    }
}

const MAX_INLINE_CELLS: u64 = 65_536;

fn parse_external_links(workbook: &Path) -> Result<Vec<LinkEntry>, SidecarError> {
    let mut links = Vec::new();
    let file = match std::fs::File::open(workbook) {
        Ok(file) => file,
        Err(_) => return Ok(links),
    };
    let mut archive = zip::ZipArchive::new(file)?;
    let (workbook_xml, rels_xml) = match (
        crate::xml_util::read_zip_string(&mut archive, "xl/workbook.xml"),
        crate::xml_util::read_zip_string(&mut archive, "xl/_rels/workbook.xml.rels"),
    ) {
        (Ok(xml), Ok(rels)) => (xml, rels),
        _ => return Ok(links),
    };
    let rel_targets = relationship_targets(&rels_xml);
    let doc = match roxmltree::Document::parse(&workbook_xml) {
        Ok(doc) => doc,
        Err(_) => return Ok(links),
    };
    let mut rids: Vec<(usize, String)> = Vec::new();
    for node in doc.descendants() {
        if node.tag_name().name() == "externalReference" {

            if let Some(r_id) = node.attributes().find(|a| a.name() == "id") {
                rids.push((rids.len() + 1, r_id.value().to_string()));
            }
        }
    }
    for (index, r_id) in rids {

        let part = match rel_targets.get(&r_id) {
            Some(target) => join_package_path("xl", target),
            None => continue,
        };
        let part_xml = match crate::xml_util::read_zip_string(&mut archive, &part) {
            Ok(xml) => xml,
            Err(_) => continue,
        };
        let sheet_names = external_sheet_names(&part_xml);
        let raw_target = external_link_path(&mut archive, &part).unwrap_or_default();
        let source = resolve_external_path(workbook, &raw_target);
        links.push(LinkEntry {
            index,
            raw_target,
            source,
            sheet_names,
        });
    }
    Ok(links)
}

fn relationship_targets(rels_xml: &str) -> HashMap<String, String> {
    let mut out = HashMap::new();
    if let Ok(doc) = roxmltree::Document::parse(rels_xml) {
        for node in doc.descendants() {
            if node.tag_name().name() == "Relationship"
                && let (Some(id), Some(target)) = (node.attribute("Id"), node.attribute("Target"))
            {
                out.insert(id.to_string(), target.to_string());
            }
        }
    }
    out
}

fn external_sheet_names(part_xml: &str) -> Vec<String> {
    let mut out = Vec::new();
    if let Ok(doc) = roxmltree::Document::parse(part_xml) {
        for node in doc.descendants() {
            if node.tag_name().name() == "sheetName"
                && let Some(val) = node.attribute("val")
            {
                out.push(val.to_string());
            }
        }
    }
    out
}

fn external_link_path(archive: &mut zip::ZipArchive<std::fs::File>, part: &str) -> Option<String> {
    let (directory, file_name) = part.rsplit_once('/')?;
    let rels = format!("{directory}/_rels/{file_name}.rels");
    let rels_xml = crate::xml_util::read_zip_string(archive, &rels).ok()?;
    let doc = roxmltree::Document::parse(&rels_xml).ok()?;
    for node in doc.descendants() {
        if node.tag_name().name() != "Relationship" {
            continue;
        }
        let kind = node.attribute("Type").unwrap_or_default();
        if kind.ends_with("/externalLinkPath") {
            return node.attribute("Target").map(str::to_string);
        }
    }
    None
}

fn resolve_external_path(workbook: &Path, raw: &str) -> Option<PathBuf> {
    let raw = raw.trim();
    if let Some(rest) = raw.strip_prefix("file://") {
        if let Some(path) = rest.strip_prefix('/') {

if starts_with_drive(path) {
                return Some(PathBuf::from(percent_decode(path)));
            }
            return Some(PathBuf::from(percent_decode(rest)));
        }

        let (host, path) = rest.split_once('/')?;
        return Some(PathBuf::from(format!(
            "\\\\{host}\\{}",
            percent_decode(path).replace('/', "\\")
        )));
    }
    if let Some(rest) = raw.strip_prefix("//") {
        return Some(PathBuf::from(format!(
            "\\\\{}",
            percent_decode(rest).replace('/', "\\")
        )));
    }

    if raw.contains("://") {
        return None;
    }
    if raw.starts_with('\\') || Path::new(raw).is_absolute() || starts_with_drive(raw) {
        return Some(Path::new(raw).to_path_buf());
    }
    let base = workbook.parent()?;
    Some(normalize_path(&base.join(raw)))
}

fn starts_with_drive(path: &str) -> bool {
    let bytes = path.as_bytes();
    bytes.first().is_some_and(u8::is_ascii_alphabetic) && bytes.get(1) == Some(&b':')
}

fn percent_decode(text: &str) -> String {
    let bytes = text.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut at = 0;
    while at < bytes.len() {
        if bytes[at] == b'%'
            && let Some(hex) = bytes.get(at + 1..at + 3)
            && let Ok(value) = u8::from_str_radix(&String::from_utf8_lossy(hex), 16)
        {
            out.push(value);
            at += 3;
            continue;
        }
        out.push(bytes[at]);
        at += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

fn normalize_path(path: &Path) -> PathBuf {
    let mut out = PathBuf::new();
    for component in path.components() {
        match component {
            Component::ParentDir => {
                out.pop();
            }
            Component::CurDir => {}
            other => out.push(other.as_os_str()),
        }
    }
    out
}

fn join_package_path(base: &str, target: &str) -> String {
    if let Some(stripped) = target.strip_prefix('/') {
        return stripped.to_string();
    }
    format!("{base}/{target}")
}

pub(crate) fn read_external_link_statuses(
    workbook: &Path,
) -> Result<Vec<ExternalLinkStatus>, SidecarError> {
    Ok(parse_external_links(workbook)?
        .iter()
        .map(LinkEntry::status)
        .collect())
}

pub(crate) fn list_external_link_statuses(
    workbook: &Path,
) -> Result<ExternalLinksListing, SidecarError> {
    Ok(ExternalLinksListing {
        links: parse_external_links(workbook)?
            .iter()
            .map(LinkEntry::read_status)
            .collect(),
    })
}

pub(crate) fn update_external_link_values(
    workbook: &Path,
) -> Result<ExternalLinksReport, SidecarError> {
    let links = parse_external_links(workbook)?;
    let statuses: Vec<ExternalLinkStatus> = links.iter().map(LinkEntry::status).collect();

let mut sources: Vec<Option<Model<'static>>> = Vec::with_capacity(links.len());
    for link in &links {
        sources.push(if link.reachable() {
            load_model(link.source.as_ref().unwrap()).ok()
        } else {
            None
        });
    }

    let mut model = load_model(workbook)?;

let mut pending: Vec<(u32, i32, i32, String, CachedValue)> = Vec::new();
    for (sheet, worksheet) in model.workbook.worksheets.iter().enumerate() {
        for (row, column, cell) in worksheet.sheet_data.cells() {
            let Cell::CellFormula { v, .. } = cell.as_ref() else {
                continue;
            };

let text = model
                .get_cell_formula(sheet as u32, row, column)
                .ok()
                .flatten();
            let Some(text) = text else { continue };
            if !references_an_external_workbook(&text) {
                continue;
            }
            pending.push((sheet as u32, row, column, text, CachedValue::of(v)));
        }
    }

pin_unparsable_formulas(&mut model);

    let mut rewritten: Vec<(u32, i32, i32)> = Vec::new();
    for (sheet, row, column, text, _) in &pending {

let applied = rewrite_formula(text, &statuses, &mut sources)
            .and_then(|literal| model.set_user_input(*sheet, *row, *column, literal).ok())
            .is_some();
        if applied {
            rewritten.push((*sheet, *row, *column));
        }
    }
    if !rewritten.is_empty() {
        model.evaluate();
    }

let mut cells: Vec<ExternalLinkCell> = Vec::new();
    for (sheet, row, column, text, cached) in &pending {
        let rewritten_now = rewritten.contains(&(*sheet, *row, *column));
        let (formatted, number, kind) = if rewritten_now {
            (
                model
                    .get_formatted_cell_value(*sheet, *row, *column)
                    .unwrap_or_default(),
                raw_number(&model, *sheet, *row, *column),
                Some(cell_kind(&model, *sheet, *row, *column)),
            )
        } else {
            (cached.formatted(), cached.number(), cached.kind())
        };
        cells.push(ExternalLinkCell {
            sheet: model.workbook.worksheets[*sheet as usize].name.clone(),
            row: (*row - 1) as u32,
            column: (*column - 1) as u32,
            formatted,
            number,
            kind,
            formula: text.clone(),
        });
    }
    cells.sort_by_key(|cell| (cell.sheet.clone(), cell.row, cell.column));
    Ok(ExternalLinksReport {
        links: statuses,
        cells,
    })
}

fn raw_number(model: &Model, sheet: u32, row: i32, column: i32) -> Option<f64> {
    use ironcalc::base::cell::CellValue;
    match model.get_cell_value_by_index(sheet, row, column) {
        Ok(CellValue::Number(value)) => Some(value),
        _ => None,
    }
}

#[derive(Debug, Clone)]
enum CachedValue {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(String),
    Missing,
}

impl CachedValue {
    fn of(value: &FormulaValue) -> CachedValue {
        match value {
            FormulaValue::Number(number) => CachedValue::Number(*number),
            FormulaValue::Text(text) => CachedValue::Text(text.clone()),
            FormulaValue::Boolean(flag) => CachedValue::Bool(*flag),

            FormulaValue::Error { ei, .. } => CachedValue::Error(ei.to_string()),
            _ => CachedValue::Missing,
        }
    }

    fn number(&self) -> Option<f64> {
        match self {
            CachedValue::Number(number) => Some(*number),
            _ => None,
        }
    }

fn kind(&self) -> Option<ExternalLinkCellKind> {
        match self {
            CachedValue::Number(_) => Some(ExternalLinkCellKind::Number),
            CachedValue::Text(_) => Some(ExternalLinkCellKind::Text),
            CachedValue::Bool(_) => Some(ExternalLinkCellKind::Boolean),
            CachedValue::Error(_) => Some(ExternalLinkCellKind::Error),
            CachedValue::Missing => None,
        }
    }

fn formatted(&self) -> String {
        match self {
            CachedValue::Number(number) => number.to_string(),
            CachedValue::Text(text) => text.clone(),
            CachedValue::Bool(true) => "TRUE".into(),
            CachedValue::Bool(false) => "FALSE".into(),
            CachedValue::Error(text) => text.clone(),
            CachedValue::Missing => String::new(),
        }
    }
}

fn cell_kind(model: &Model, sheet: u32, row: i32, column: i32) -> ExternalLinkCellKind {
    match model.get_cell_type(sheet, row, column) {
        Ok(CellType::Number) => ExternalLinkCellKind::Number,
        Ok(CellType::LogicalValue) => ExternalLinkCellKind::Boolean,
        Ok(CellType::ErrorValue) => ExternalLinkCellKind::Error,
        Ok(CellType::Text) => ExternalLinkCellKind::Text,

_ => ExternalLinkCellKind::Text,
    }
}

fn rewrite_formula(
    text: &str,
    links: &[ExternalLinkStatus],
    sources: &mut [Option<Model<'static>>],
) -> Option<String> {

let code = blank_text_literals(text);
    let bytes = code.as_bytes();
    let mut out = String::with_capacity(text.len());
    let mut copied = 0usize;
    let mut at = 0usize;
    let mut changed = false;
    while at < bytes.len() {
        if bytes[at] == b' ' {
            at += 1;
            continue;
        }
        let Some((start, after_bang, link_index, sheet_name)) = external_ref_start(&code, at)
        else {
            at += 1;
            continue;
        };
        let Some((end, span)) = parse_ref_span(&code, after_bang) else {

return None;
        };
        let Some(literal) = inline_literal(links, sources, link_index, &sheet_name, span) else {

            return None;
        };
        out.push_str(&text[copied..start]);
        out.push_str(&literal);
        copied = end;
        at = end;
        changed = true;
    }
    if !changed {
        return None;
    }
    out.push_str(&text[copied..]);

if references_an_external_workbook(&out) {
        return None;
    }
    Some(out)
}

fn external_ref_start(text: &str, from: usize) -> Option<(usize, usize, usize, String)> {
    let bytes = text.as_bytes();
    let mut at = from;
    while at < bytes.len() {
        let (quoted, bracket) = match bytes[at] {
            b'\'' if bytes.get(at + 1) == Some(&b'[') => (true, at + 1),
            b'[' => (false, at),
            _ => {
                at += 1;
                continue;
            }
        };
        let mut digits_end = bracket + 1;
        while bytes.get(digits_end).is_some_and(u8::is_ascii_digit) {
            digits_end += 1;
        }
        if digits_end == bracket + 1 || bytes.get(digits_end) != Some(&b']') {
            at += 1;
            continue;
        }
        let index: usize = text[bracket + 1..digits_end].parse().ok()?;
        if index == 0 {
            return None;
        }
        if quoted {

            let mut name_at = digits_end + 1;
            let mut name = String::new();
            loop {
                match bytes.get(name_at) {
                    Some(b'\'') if bytes.get(name_at + 1) == Some(&b'\'') => {
                        name.push('\'');
                        name_at += 2;
                    }
                    Some(b'\'') => break,
                    Some(_) => {
                        let mut len = 1;
                        while name_at + len < text.len() && !text.is_char_boundary(name_at + len) {
                            len += 1;
                        }
                        name.push_str(&text[name_at..name_at + len]);
                        name_at += len;
                    }
                    None => return None,
                }
            }
            if bytes.get(name_at + 1) != Some(&b'!') {
                return None;
            }
            return Some((at, name_at + 2, index, name));
        }

        let mut name_end = digits_end + 1;
        while bytes
            .get(name_end)
            .is_some_and(|b| b.is_ascii_alphanumeric() || *b == b'_' || *b >= 0x80)
        {
            name_end += 1;
        }
        if name_end == digits_end + 1 || bytes.get(name_end) != Some(&b'!') {
            at += 1;
            continue;
        }
        let name = text[digits_end + 1..name_end].to_string();
        return Some((at, name_end + 1, index, name));
    }
    None
}

fn parse_ref_span(text: &str, at: usize) -> Option<(usize, RefSpan)> {
    let bytes = text.as_bytes();
    let mut cursor = at;
    let read_letters = |cursor: &mut usize| -> Option<String> {
        let start = *cursor;
        while bytes
            .get(*cursor)
            .is_some_and(|b| b.is_ascii_alphabetic() || *b == b'$')
        {
            *cursor += 1;
        }
        if *cursor == start {
            return None;
        }
        Some(text[start..*cursor].replace('$', "").to_uppercase())
    };
    let read_digits = |cursor: &mut usize| -> Option<u32> {
        let start = *cursor;
        while bytes.get(*cursor).is_some_and(u8::is_ascii_digit) {
            *cursor += 1;
        }
        if *cursor == start {
            return None;
        }
        text[start..*cursor].parse().ok()
    };
    let column_of = |letters: &str| -> Option<u32> {
        if letters.is_empty() || letters.len() > 3 {
            return None;
        }
        let mut value = 0u32;
        for byte in letters.bytes() {
            if !byte.is_ascii_uppercase() {
                return None;
            }
            value = value * 26 + u32::from(byte - b'A') + 1;
        }
        Some(value - 1)
    };
    match read_letters(&mut cursor) {
        Some(letters) => match read_digits(&mut cursor) {
            Some(row) => {
                let column = column_of(&letters)?;
                if bytes.get(cursor) == Some(&b':') {
                    cursor += 1;
                    let second_letters = read_letters(&mut cursor)?;
                    let second_row = read_digits(&mut cursor)?;
                    let second_column = column_of(&second_letters)?;
                    Some((
                        cursor,
                        RefSpan::Range(row - 1, column, second_row - 1, second_column),
                    ))
                } else {
                    Some((cursor, RefSpan::Cell(row - 1, column)))
                }
            }
            None => {

                if bytes.get(cursor) != Some(&b':') {
                    return None;
                }
                cursor += 1;
                let second_letters = read_letters(&mut cursor)?;
                let first = column_of(&letters)?;
                let second = column_of(&second_letters)?;
                Some((
                    cursor,
                    RefSpan::Range(0, first.min(second), u32::MAX, first.max(second)),
                ))
            }
        },
        None => {

            let first_row = read_digits(&mut cursor)?;
            if bytes.get(cursor) != Some(&b':') {
                return None;
            }
            cursor += 1;
            let second_row = read_digits(&mut cursor)?;
            Some((
                cursor,
                RefSpan::Range(first_row - 1, 0, second_row - 1, u32::MAX),
            ))
        }
    }
}

fn inline_literal(
    links: &[ExternalLinkStatus],
    sources: &mut [Option<Model<'static>>],
    link_index: usize,
    sheet_name: &str,
    span: RefSpan,
) -> Option<String> {
    let link = links.get(link_index.checked_sub(1)?)?;
    if !link.reachable {
        return None;
    }
    let model = sources.get_mut(link_index - 1)?.as_mut()?;
    let sheet = source_sheet_index(model, sheet_name)?;
    let (row1, column1, mut row2, mut column2) = span.bounds();
    if row2 == u32::MAX || column2 == u32::MAX {

        let (max_row, max_column) = used_extent(model, sheet);
        if row2 == u32::MAX {
            row2 = max_row;
        }
        if column2 == u32::MAX {
            column2 = max_column;
        }
    }
    let (row1, column1, row2, column2) = (
        row1.min(row2),
        column1.min(column2),
        row1.max(row2),
        column1.max(column2),
    );
    let rows = row2 - row1 + 1;
    let columns = column2 - column1 + 1;
    if u64::from(rows) * u64::from(columns) > MAX_INLINE_CELLS {
        return None;
    }
    let mut literal = String::from("{");
    for row in row1..=row2 {
        if row > row1 {
            literal.push(';');
        }
        for column in column1..=column2 {
            if column > column1 {
                literal.push(',');
            }
            literal.push_str(&cell_literal(model, sheet, row, column)?);
        }
    }
    literal.push('}');
    if rows == 1 && columns == 1 {

        literal = literal[1..literal.len() - 1].to_string();
    }
    Some(literal)
}

fn source_sheet_index(model: &Model, sheet_name: &str) -> Option<u32> {
    let wanted = sheet_name.to_lowercase();
    model
        .workbook
        .worksheets
        .iter()
        .position(|worksheet| worksheet.name.to_lowercase() == wanted)
        .map(|index| index as u32)
}

fn used_extent(model: &Model, sheet: u32) -> (u32, u32) {
    let worksheet = &model.workbook.worksheets[sheet as usize];
    let mut max_row = 0u32;
    let mut max_column = 0u32;
    for (row, column, _cell) in worksheet.sheet_data.cells() {
        max_row = max_row.max((row - 1) as u32);
        max_column = max_column.max((column - 1) as u32);
    }
    (max_row, max_column)
}

fn cell_literal(model: &Model, sheet: u32, row: u32, column: u32) -> Option<String> {
    use ironcalc::base::cell::CellValue;
    let row_1 = row as i32 + 1;
    let column_1 = column as i32 + 1;
    match model.get_cell_type(sheet, row_1, column_1) {
        Ok(CellType::Number) => model
            .get_cell_value_by_index(sheet, row_1, column_1)
            .ok()
            .map(|value| match value {
                CellValue::Number(number) => number.to_string(),
                _ => "0".into(),
            }),
        Ok(CellType::LogicalValue) => model
            .get_formatted_cell_value(sheet, row_1, column_1)
            .ok()
            .map(|text| text.to_uppercase()),
        Ok(CellType::Text) => model
            .get_formatted_cell_value(sheet, row_1, column_1)
            .ok()
            .map(|text| format!("\"{}\"", text.replace('"', "\"\""))),
        Ok(CellType::ErrorValue) => None,
        _ => Some("0".into()),
    }
}

#[derive(serde::Serialize, Clone, Debug, PartialEq)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum UsageValue {
    Number { value: f64 },
    Text { value: String },
    Bool { value: bool },

    Error { value: String },
    Missing,
}

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExternalLinkUsageCell {
    pub sheet: String,
    pub row: u32,
    pub column: u32,
    pub value: UsageValue,
}

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ExternalLinkUsage {
    pub index: usize,
    pub cells: Vec<ExternalLinkUsageCell>,
}

fn decode_xml_entities(text: &str) -> String {
    if !text.contains('&') {
        return text.to_string();
    }
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(at) = rest.find('&') {
        out.push_str(&rest[..at]);
        let tail = &rest[at..];
        let (entity, skip): (Option<char>, usize) = if let Some(digits) = tail.strip_prefix("&#x") {
            match digits.find(';') {
                Some(end) => (
                    u32::from_str_radix(&digits[..end], 16).ok().and_then(char::from_u32),
                    end + 4,
                ),
                None => (None, 1),
            }
        } else if let Some(digits) = tail.strip_prefix("&#") {
            match digits.find(';') {
                Some(end) => (
                    digits[..end].parse::<u32>().ok().and_then(char::from_u32),
                    end + 3,
                ),
                None => (None, 1),
            }
        } else if tail.starts_with("&amp;") {
            (Some('&'), 5)
        } else if tail.starts_with("&lt;") {
            (Some('<'), 4)
        } else if tail.starts_with("&gt;") {
            (Some('>'), 4)
        } else if tail.starts_with("&quot;") {
            (Some('"'), 6)
        } else if tail.starts_with("&apos;") {
            (Some('\''), 6)
        } else {
            (None, 1)
        };
        match entity {
            Some(decoded) => out.push(decoded),

            None => out.push('&'),
        }
        rest = &rest[at + skip..];
    }
    out.push_str(rest);
    out
}

fn parse_cell_reference(reference: &str) -> Option<(u32, u32)> {
    let split = reference.find(|ch: char| ch.is_ascii_digit())?;
    let (letters, digits) = reference.split_at(split);
    if letters.is_empty() || letters.len() > 3 || digits.is_empty() {
        return None;
    }
    let mut column = 0u32;
    for ch in letters.chars() {
        let upper = ch.to_ascii_uppercase();
        if !upper.is_ascii_uppercase() {
            return None;
        }
        column = column * 26 + u32::from(upper as u8 - b'A') + 1;
    }
    let row = digits.parse::<u32>().ok()?;
    if row == 0 {
        return None;
    }
    Some((row - 1, column - 1))
}

fn link_indexes(body: &str) -> Vec<usize> {
    let chars: Vec<char> = body.chars().collect();
    let mut out = Vec::new();
    let mut at = 0;
    while at < chars.len() {
        if chars[at] != '[' {
            at += 1;
            continue;
        }
        let mut cursor = at + 1;
        while cursor < chars.len() && chars[cursor].is_ascii_digit() {
            cursor += 1;
        }
        if cursor == at + 1 || cursor >= chars.len() || chars[cursor] != ']' {
            at += 1;
            continue;
        }
        let index: usize = chars[at + 1..cursor].iter().collect::<String>().parse().unwrap_or(0);

let bare = cursor + 1 < chars.len() && is_sheet_name_char(chars[cursor + 1]);
        let mut quoted = false;
        if at > 0 && chars[at - 1] == '\'' {
            let mut scan = cursor + 1;
            while scan < chars.len() {
                if chars[scan] == '\'' {
                    if scan + 1 < chars.len() && chars[scan + 1] == '\'' {
                        scan += 2;
                        continue;
                    }
                    quoted = true;
                    break;
                }
                scan += 1;
            }
        }
        if (bare || quoted) && index > 0 && !out.contains(&index) {
            out.push(index);
        }
        at = cursor + 1;
    }
    out
}

fn is_sheet_name_char(ch: char) -> bool {
    !matches!(
        ch,
        ' ' | '!'
            | '('
            | ')'
            | ','
            | ';'
            | '"'
            | '\''
            | '^'
            | '&'
            | '*'
            | '<'
            | '>'
            | '='
            | '+'
            | '-'
            | '/'
            | '['
            | ']'
    ) && !ch.is_whitespace()
}

fn element_start(xml: &str, tag: &str, from: usize) -> Option<usize> {
    let mut at = from;
    while let Some(found) = xml[at..].find(&format!("<{tag}")) {
        let open = found + at;
        match xml.as_bytes().get(open + 1 + tag.len()) {
            Some(b' ') | Some(b'>') | Some(b'/') | Some(b'\t') | Some(b'\n') | Some(b'\r') => {
                return Some(open)
            }
            _ => at = open + 1,
        }
    }
    None
}

fn element_span(xml: &str, tag: &str, from: usize) -> Option<(usize, usize, usize)> {
    let open = element_start(xml, tag, from)?;
    let after_open = xml[open..].find('>')? + open + 1;

    if xml[open..after_open].ends_with("/>") {
        return Some((open, after_open, after_open));
    }
    let close = xml[after_open..].find(&format!("</{tag}>"))? + after_open;
    Some((open, after_open, close))
}

fn attribute_value(tag: &str, name: &str) -> Option<String> {
    let pattern = format!(r#" {name}=""#);
    let start = tag.find(&pattern)? + pattern.len();
    let end = tag[start..].find('"')? + start;
    Some(tag[start..end].to_string())
}

fn usage_value(cell_open: &str, body: &str) -> UsageValue {
    let raw = element_span(body, "v", 0).map(|(_open, inner, close)| body[inner..close].to_string());
    match attribute_value(cell_open, "t").as_deref() {
        Some("str") => UsageValue::Text {
            value: raw.map(|v| decode_xml_entities(&v)).unwrap_or_default(),
        },
        Some("e") => UsageValue::Error {
            value: raw.map(|v| decode_xml_entities(&v)).unwrap_or_default(),
        },
        Some("b") => UsageValue::Bool {
            value: raw.as_deref() == Some("1") || raw.as_deref() == Some("true"),
        },
        _ => match raw.as_deref() {
            Some(text) if text.is_empty() => UsageValue::Missing,
            Some(text) => match text.parse::<f64>() {
                Ok(value) => UsageValue::Number { value },
                Err(_) => UsageValue::Text {
                    value: decode_xml_entities(text),
                },
            },
            None => UsageValue::Missing,
        },
    }
}

pub(crate) fn read_external_link_usage(
    workbook: &Path,
) -> Result<Vec<ExternalLinkUsage>, SidecarError> {
    let mut usages: Vec<ExternalLinkUsage> = Vec::new();
    let file = match std::fs::File::open(workbook) {
        Ok(file) => file,
        Err(_) => return Ok(usages),
    };
    let mut archive = zip::ZipArchive::new(file)?;
    let (workbook_xml, rels_xml) = match (
        crate::xml_util::read_zip_string(&mut archive, "xl/workbook.xml"),
        crate::xml_util::read_zip_string(&mut archive, "xl/_rels/workbook.xml.rels"),
    ) {
        (Ok(xml), Ok(rels)) => (xml, rels),
        _ => return Ok(usages),
    };
    let rel_targets = relationship_targets(&rels_xml);

    let mut sheet_names: HashMap<String, String> = HashMap::new();
    if let Ok(doc) = roxmltree::Document::parse(&workbook_xml) {
        for node in doc.descendants() {
            if node.tag_name().name() != "sheet" {
                continue;
            }
            if let (Some(name), Some(rid)) = (node.attribute("name"), node.attribute("id")) {
                if let Some(target) = rel_targets.get(rid) {
                    sheet_names.insert(join_package_path("xl", target), name.to_string());
                }
            }
        }
    }
    let mut part_paths: Vec<String> = Vec::new();
    for index in 0..archive.len() {
        let Ok(file) = archive.by_index_raw(index) else {
            continue;
        };

let Ok(name) = file.name() else {
            continue;
        };
        let name = name.into_owned();
        if name.starts_with("xl/worksheets/sheet") && name.ends_with(".xml") {
            part_paths.push(name);
        }
    }
    part_paths.sort();
    for part in part_paths {
        let xml = match crate::xml_util::read_zip_string(&mut archive, &part) {
            Ok(xml) => xml,
            Err(_) => continue,
        };
        let sheet_name = sheet_names.get(&part).cloned().unwrap_or_else(|| part.clone());

        let mut shared_bodies: HashMap<String, String> = HashMap::new();
        let mut cursor = 0;
        while let Some((open, inner, close)) = element_span(&xml, "f", cursor) {
            let tag = &xml[open..inner];
            if tag.contains("t=\"shared\"") && inner < close {
                if let Some(si) = attribute_value(tag, "si") {
                    shared_bodies.insert(si, xml[inner..close].to_string());
                }
            }
            cursor = close + 4;
        }
        cursor = 0;
        while let Some((open, inner, close)) = element_span(&xml, "c", cursor) {
            cursor = close + 4;
            let cell_open = &xml[open..inner];
            let body = &xml[inner..close];
            let Some((_f_open, f_inner, f_close)) = element_span(body, "f", 0) else {
                continue;
            };
            let f_tag = &body[..f_inner];
            let formula = if f_tag.contains("t=\"shared\"") && f_inner == f_close {

                match attribute_value(f_tag, "si").and_then(|si| shared_bodies.get(&si)) {
                    Some(shared) => shared.clone(),
                    None => continue,
                }
            } else {
                body[f_inner..f_close].to_string()
            };
            let indexes = link_indexes(&decode_xml_entities(&formula));
            if indexes.is_empty() {
                continue;
            }
            let Some(reference) = attribute_value(cell_open, "r") else {
                continue;
            };
            let Some((row, column)) = parse_cell_reference(&reference) else {
                continue;
            };
            let value = usage_value(cell_open, body);
            for index in indexes {
                let entry = match usages.iter_mut().find(|usage| usage.index == index) {
                    Some(entry) => entry,
                    None => {
                        usages.push(ExternalLinkUsage {
                            index,
                            cells: Vec::new(),
                        });
                        usages.last_mut().unwrap()
                    }
                };
                entry.cells.push(ExternalLinkUsageCell {
                    sheet: sheet_name.clone(),
                    row,
                    column,
                    value: value.clone(),
                });
            }
        }
    }
    for usage in &mut usages {
        usage.cells.sort_by_key(|cell| (cell.sheet.clone(), cell.row, cell.column));
    }
    usages.sort_by_key(|usage| usage.index);
    Ok(usages)
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;
    use std::io::Write;

pub(crate) fn write_source_fixture(path: &Path) {
        let entries: [(&str, &str); 6] = [
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
            ),
            (
                "xl/styles.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#,
            ),
            (
                "xl/worksheets/sheet1.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B3"/><sheetData><row r="1"><c r="A1"><v>10</v></c><c r="B1" t="inlineStr"><is><t>Total</t></is></c></row><row r="2"><c r="A2"><v>20</v></c></row><row r="3"><c r="A3"><v>30</v></c></row></sheetData></worksheet>"#,
            ),
        ];
        let mut writer = zip::ZipWriter::new(std::fs::File::create(path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        for (name, content) in entries {
            writer.start_file(name, options).unwrap();
            writer.write_all(content.as_bytes()).unwrap();
        }
        writer.finish().unwrap();
    }

pub(crate) fn write_dependent_fixture(path: &Path, target: &str) {
        let entries: [(&str, &str); 8] = [
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><externalReferences><externalReference r:id="rId3"/></externalReferences></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>"#,
            ),
            (
                "xl/styles.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#,
            ),
            (
                "xl/externalLinks/externalLink1.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/><sheetName val="Missing Sheet"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>84</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>"#,
            ),
            (
                "xl/externalLinks/_rels/externalLink1.xml.rels",
                &format!(
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="{target}" TargetMode="External"/></Relationships>"#
                ),
            ),
            (
                "xl/worksheets/sheet1.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:C3"/><sheetData><row r="1"><c r="A1"><f>[1]Sheet1!A1*2</f><v>84</v></c><c r="B1"><f>MATCH(20,[1]Sheet1!A1:A3,0)</f><v>2</v></c><c r="C1" t="str"><f>[1]Sheet1!B1&amp;"!"</f><v>Total!</v></c></row><row r="2"><c r="A2"><f>SUM([1]Sheet1!A1:B3)</f><v>60</v></c></row><row r="3"><c r="A3"><f>'[1]Missing Sheet'!A1+1</f><v>9</v></c></row></sheetData></worksheet>"#,
            ),
        ];
        let mut writer = zip::ZipWriter::new(std::fs::File::create(path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        for (name, content) in entries {
            writer.start_file(name, options).unwrap();
            writer.write_all(content.as_bytes()).unwrap();
        }
        writer.finish().unwrap();
    }

pub(crate) fn write_two_link_dependent_fixture(path: &Path, target1: &str, target2: &str) {
        let entries: [(&str, &str); 10] = [
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/><Override PartName="/xl/externalLinks/externalLink2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><externalReferences><externalReference r:id="rId3"/><externalReference r:id="rId4"/></externalReferences></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink2.xml"/></Relationships>"#,
            ),
            (
                "xl/styles.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#,
            ),
            (
                "xl/externalLinks/externalLink1.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>10</v></cell></row></sheetDataSet></externalBook></externalLink>"#,
            ),
            (
                "xl/externalLinks/_rels/externalLink1.xml.rels",
                &format!(
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="{target1}" TargetMode="External"/></Relationships>"#
                ),
            ),
            (
                "xl/externalLinks/externalLink2.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>5</v></cell></row></sheetDataSet></externalBook></externalLink>"#,
            ),
            (
                "xl/externalLinks/_rels/externalLink2.xml.rels",
                &format!(
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="{target2}" TargetMode="External"/></Relationships>"#
                ),
            ),
            (
                "xl/worksheets/sheet1.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:C3"/><sheetData><row r="1"><c r="A1"><f>[1]Sheet1!A1+[2]Sheet1!A1</f><v>99</v></c><c r="B1" t="str"><f>[2]Sheet1!B1&amp;"!"</f><v>Total!</v></c><c r="C1" t="str"><f>[1]Sheet1!A1&amp;"[1]Sheet1!A2"</f><v>old</v></c></row><row r="2"><c r="A2"><f>[2]Sheet1!A1</f><v>5</v></c></row><row r="3"><c r="A3"><f>[1]Sheet1!A1+A2</f><v>15</v></c></row></sheetData></worksheet>"#,
            ),
        ];
        let mut writer = zip::ZipWriter::new(std::fs::File::create(path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        for (name, content) in entries {
            writer.start_file(name, options).unwrap();
            writer.write_all(content.as_bytes()).unwrap();
        }
        writer.finish().unwrap();
    }

    fn cell_of<'a>(report: &'a ExternalLinksReport, formula: &str) -> &'a ExternalLinkCell {
        report
            .cells
            .iter()
            .find(|cell| cell.formula.trim_start_matches('=') == formula)
            .unwrap()
    }

#[test]
    fn update_computes_live_values_from_a_reachable_source() {
        let dir = tempfile::tempdir().unwrap();
        write_source_fixture(&dir.path().join("source.xlsx"));
        let path = dir.path().join("book.xlsx");

        write_dependent_fixture(&path, "source.xlsx");
        let report = update_external_link_values(&path).unwrap();
        assert_eq!(report.links.len(), 1);
        assert!(report.links[0].reachable);
        assert!(
            report.links[0]
                .source
                .as_deref()
                .unwrap()
                .ends_with("source.xlsx")
        );
        assert_eq!(report.links[0].sheet_names, vec!["Sheet1", "Missing Sheet"]);

        let live = cell_of(&report, "[1]Sheet1!A1*2");
        assert_eq!((live.formatted.as_str(), live.number), ("20", Some(20.0)));
        let matched = cell_of(&report, "MATCH(20,[1]Sheet1!A1:A3,0)");
        assert_eq!(matched.formatted, "2");
        let text = cell_of(&report, "[1]Sheet1!B1&\"!\"");
        assert_eq!(text.formatted, "Total!");
        let summed = cell_of(&report, "SUM([1]Sheet1!A1:B3)");
        assert_eq!(summed.formatted, "60");

        let missing = cell_of(&report, "'[1]Missing Sheet'!A1+1");
        assert_eq!(missing.formatted, "9");
    }

#[test]
    fn a_missing_source_sheet_never_maps_to_another_sheet() {
        let mut model = Model::new_empty("source", "en", "UTC", "en").unwrap();
        model.add_sheet("Data").unwrap();
        assert_eq!(source_sheet_index(&model, "data"), Some(1));
        assert_eq!(source_sheet_index(&model, "Sheet1"), Some(0));
        assert_eq!(source_sheet_index(&model, "Archive"), None);
    }

#[test]
    fn update_keeps_cached_values_when_the_source_is_gone() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("book.xlsx");
        write_dependent_fixture(&path, "gone.xlsx");
        let report = update_external_link_values(&path).unwrap();
        assert!(!report.links[0].reachable);
        assert_eq!(cell_of(&report, "[1]Sheet1!A1*2").formatted, "84");
        assert_eq!(
            cell_of(&report, "MATCH(20,[1]Sheet1!A1:A3,0)").formatted,
            "2"
        );
        assert_eq!(cell_of(&report, "SUM([1]Sheet1!A1:B3)").formatted, "60");
    }

#[test]
    fn update_pins_the_cache_through_a_partial_rewrite() {
        let dir = tempfile::tempdir().unwrap();
        write_source_fixture(&dir.path().join("source.xlsx"));
        let path = dir.path().join("book.xlsx");
        let source = dir.path().join("source.xlsx");
        #[cfg(windows)]
        let target = format!(
            "file:///{}",
            source.display().to_string().replace('\\', "/")
        );
        #[cfg(not(windows))]
        let target = format!("file://{}", source.display());
        write_two_link_dependent_fixture(&path, &target, "gone.xlsx");
        let report = update_external_link_values(&path).unwrap();

        assert_eq!(report.links.len(), 2);
        assert!(
            report.links[0].reachable,
            "an absolute file URI resolves to the source: {:?}",
            report.links[0].source
        );
        assert!(!report.links[1].reachable);

assert_eq!(report.cells.len(), 5);
        assert_eq!(
            report
                .cells
                .iter()
                .filter(|cell| cell.formula == "=[1]Sheet1!A1+[2]Sheet1!A1")
                .count(),
            1
        );

let mixed = cell_of(&report, "[1]Sheet1!A1+[2]Sheet1!A1");
        assert_eq!((mixed.formatted.as_str(), mixed.number), ("99", Some(99.0)));

        let gone = cell_of(&report, "[2]Sheet1!A1");
        assert_eq!((gone.formatted.as_str(), gone.number), ("5", Some(5.0)));

let dependent = cell_of(&report, "[1]Sheet1!A1+A2");
        assert_eq!(
            (dependent.formatted.as_str(), dependent.number),
            ("15", Some(15.0))
        );

        let text = cell_of(&report, "[2]Sheet1!B1&\"!\"");
        assert_eq!((text.formatted.as_str(), text.number), ("Total!", None));

let literal = cell_of(&report, "[1]Sheet1!A1&\"[1]Sheet1!A2\"");
        assert_eq!(literal.formatted, "10[1]Sheet1!A2");
    }

fn write_kind_dependent_fixture(path: &Path, target: &str) {
        let entries: [(&str, &str); 7] = [
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><externalReferences><externalReference r:id="rId3"/></externalReferences></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>"#,
            ),
            (
                "xl/styles.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#,
            ),
            (
                "xl/externalLinks/externalLink1.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>"#,
            ),
            (
                "xl/externalLinks/_rels/externalLink1.xml.rels",
                &format!(
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="{target}" TargetMode="External"/></Relationships>"#
                ),
            ),
        ];
        let mut writer = zip::ZipWriter::new(std::fs::File::create(path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);

for (name, content) in entries {
            writer.start_file(name, options).unwrap();
            writer.write_all(content.as_bytes()).unwrap();
        }
        writer
            .start_file("xl/worksheets/sheet1.xml", options)
            .unwrap();
        writer
            .write_all(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D1"/><sheetData><row r="1"><c r="A1"><f>[1]Sheet1!A1*2</f><v>20</v></c><c r="B1" t="str"><f>[1]Sheet1!A1&amp;"!"</f><v>10!</v></c><c r="C1" t="b"><f>[1]Sheet1!A1&gt;5</f><v>1</v></c><c r="D1" t="e"><f>[1]Sheet1!A1/0</f><v>#DIV/0!</v></c></row></sheetData></worksheet>"#
                    .as_bytes(),
            )
            .unwrap();
        writer.finish().unwrap();
    }

#[test]
    fn read_lists_links_without_probing() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("book.xlsx");
        write_dependent_fixture(&path, "gone.xlsx");
        let links = list_external_link_statuses(&path).unwrap().links;
        assert_eq!(links.len(), 1);
        assert_eq!(links[0].index, 1);
        assert_eq!(links[0].raw_target, "gone.xlsx");
        assert!(links[0].source.as_deref().unwrap().ends_with("gone.xlsx"));
        assert_eq!(links[0].sheet_names, vec!["Sheet1", "Missing Sheet"]);
        let json = serde_json::to_value(&links).unwrap();
        assert!(
            json[0].get("reachable").is_none(),
            "the listing must not answer reachability: {json}"
        );

        write_dependent_fixture(&path, "file:///Users/me/source.xlsx");
        let links = list_external_link_statuses(&path).unwrap().links;
        assert_eq!(links[0].source.as_deref(), Some("/Users/me/source.xlsx"));
    }

#[test]
    fn update_reports_live_value_kinds() {
        let dir = tempfile::tempdir().unwrap();
        write_source_fixture(&dir.path().join("source.xlsx"));
        let path = dir.path().join("book.xlsx");
        write_kind_dependent_fixture(&path, "source.xlsx");
        let report = update_external_link_values(&path).unwrap();
        let number = cell_of(&report, "[1]Sheet1!A1*2");
        assert_eq!(number.kind, Some(ExternalLinkCellKind::Number));
        assert_eq!(number.formatted, "20");
        let text = cell_of(&report, "[1]Sheet1!A1&\"!\"");
        assert_eq!(text.kind, Some(ExternalLinkCellKind::Text));
        assert_eq!(text.formatted, "10!");
        let boolean = cell_of(&report, "[1]Sheet1!A1>5");
        assert_eq!(boolean.kind, Some(ExternalLinkCellKind::Boolean));
        let error = cell_of(&report, "[1]Sheet1!A1/0");
        assert_eq!(error.kind, Some(ExternalLinkCellKind::Error));
        assert_eq!(error.formatted, "#DIV/0!");
    }

#[test]
    fn uncached_cell_omits_kind() {
        let cell = ExternalLinkCell {
            sheet: "Sheet1".into(),
            row: 0,
            column: 0,
            formatted: String::new(),
            number: None,
            kind: None,
            formula: "[1]Sheet1!A1".into(),
        };
        let json = serde_json::to_value(&cell).unwrap();
        assert!(json.get("kind").is_none(), "{json}");
    }

#[test]
    fn update_reports_cached_value_kinds_when_the_source_is_gone() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("book.xlsx");
        write_kind_dependent_fixture(&path, "gone.xlsx");
        let report = update_external_link_values(&path).unwrap();
        assert!(!report.links[0].reachable);
        let number = cell_of(&report, "[1]Sheet1!A1*2");
        assert_eq!(number.kind, Some(ExternalLinkCellKind::Number));
        let text = cell_of(&report, "[1]Sheet1!A1&\"!\"");
        assert_eq!(text.kind, Some(ExternalLinkCellKind::Text));
        let boolean = cell_of(&report, "[1]Sheet1!A1>5");
        assert_eq!(boolean.kind, Some(ExternalLinkCellKind::Boolean));
        assert_eq!(boolean.formatted, "TRUE");
        let error = cell_of(&report, "[1]Sheet1!A1/0");
        assert_eq!(error.kind, Some(ExternalLinkCellKind::Error));
        assert_eq!(error.formatted, "#DIV/0!");
    }

#[test]
    fn resolves_stored_source_paths() {
        let workbook = Path::new("/tmp/dep/book.xlsx");
        assert_eq!(
            resolve_external_path(workbook, "file:///C:/data/source.xlsx").unwrap(),
            PathBuf::from("C:/data/source.xlsx")
        );

assert_eq!(
            resolve_external_path(workbook, "file:///Users/me/source.xlsx").unwrap(),
            PathBuf::from("/Users/me/source.xlsx")
        );
        assert_eq!(
            resolve_external_path(workbook, "source.xlsx").unwrap(),
            PathBuf::from("/tmp/dep/source.xlsx")
        );
        assert_eq!(
            resolve_external_path(workbook, "../data/source.xlsx").unwrap(),
            PathBuf::from("/tmp/data/source.xlsx")
        );
        assert_eq!(
            resolve_external_path(workbook, "\\\\server\\share\\s.xlsx").unwrap(),
            PathBuf::from("\\\\server\\share\\s.xlsx")
        );
        assert_eq!(
            resolve_external_path(workbook, "https://example.com/s.xlsx"),
            None
        );
    }

fn write_usage_fixture(path: &Path, sheet1: &str) {
        let entries = [
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
            ("xl/worksheets/sheet1.xml", sheet1),
        ];
        let mut writer = zip::ZipWriter::new(std::fs::File::create(path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        for (name, content) in entries {
            writer.start_file(name, options).unwrap();
            writer.write_all(content.as_bytes()).unwrap();
        }
        writer.finish().unwrap();
    }

#[test]
    fn usage_scan_reports_every_referencing_cell_with_its_cached_value() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("book.xlsx");
        write_dependent_fixture(&path, "gone.xlsx");
        let usages = read_external_link_usage(&path).unwrap();
        assert_eq!(usages.len(), 1);
        let usage = &usages[0];
        assert_eq!(usage.index, 1);
        assert!(usage.cells.iter().all(|cell| cell.sheet == "Sheet1"));
        let values: Vec<(String, UsageValue)> = usage
            .cells
            .iter()
            .map(|cell| (cell_reference(cell.row, cell.column), cell.value.clone()))
            .collect();
        assert_eq!(
            values,
            vec![
                ("A1".to_string(), UsageValue::Number { value: 84.0 }),
                ("B1".to_string(), UsageValue::Number { value: 2.0 }),
                ("C1".to_string(), UsageValue::Text { value: "Total!".to_string() }),
                ("A2".to_string(), UsageValue::Number { value: 60.0 }),
                ("A3".to_string(), UsageValue::Number { value: 9.0 }),
            ]
        );
    }

#[test]
    fn usage_scan_resolves_shared_instances_and_error_caches() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("book.xlsx");
        super::tests::write_usage_fixture(
            &path,
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f t="shared" si="0">[1]Sheet1!A1*2</f><v>84</v></c><c r="B1"><f t="shared" si="0"/><v>84</v></c><c r="C1" t="e"><f>[1]Sheet1!ZZZ9</f><v>#REF!</v></c></row></sheetData></worksheet>"#,
        );
        let usages = read_external_link_usage(&path).unwrap();
        assert_eq!(usages.len(), 1);
        let values: Vec<(String, UsageValue)> = usages[0]
            .cells
            .iter()
            .map(|cell| (cell_reference(cell.row, cell.column), cell.value.clone()))
            .collect();
        assert_eq!(
            values,
            vec![
                ("A1".to_string(), UsageValue::Number { value: 84.0 }),
                ("B1".to_string(), UsageValue::Number { value: 84.0 }),
                ("C1".to_string(), UsageValue::Error { value: "#REF!".to_string() }),
            ]
        );
    }

#[test]
    fn usage_reference_detection_matches_the_break_transform() {
        assert_eq!(link_indexes("\"see [1] notes\"+1"), Vec::<usize>::new());
        assert_eq!(link_indexes("[1]"), Vec::<usize>::new());
        assert_eq!(link_indexes("[0]Sheet1!A1"), Vec::<usize>::new());
        assert_eq!(link_indexes("'[1]My Sheet'!A1+1"), vec![1]);
        assert_eq!(link_indexes("'[1]It''s'!A1"), vec![1]);
        assert_eq!(link_indexes("SUM([2]Sheet1!A1:B3)"), vec![2]);
        assert_eq!(link_indexes("[1]Sheet1!A1+[2]Sheet1!B1"), vec![1, 2]);
    }

    fn cell_reference(row: u32, column: u32) -> String {
        let mut letters = String::new();
        let mut rest = column + 1;
        while rest > 0 {
            letters.insert(0, (b'A' + ((rest - 1) % 26) as u8) as char);
            rest = (rest - 1) / 26;
        }
        format!("{letters}{}", row + 1)
    }
}

