use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{BufReader, Read};
use std::path::Path;

use base64::Engine;
use quick_xml::events::Event;
use quick_xml::{Reader, Writer};
use roxmltree::{Document, Node};
use serde::Serialize;
use zip::ZipArchive;

use crate::SidecarError;
use crate::types::{ThreadInfo, ThreadReplyInfo};
use crate::xml_util::copy_entry_bounded;

mod charts;
mod colors;
mod drawing;
mod source_formats;
mod styles;
#[cfg(test)]
mod tests;

pub(crate) use charts::*;
pub(crate) use colors::*;
pub(crate) use drawing::*;
pub use source_formats::SourceFormats;
#[cfg(test)]
pub(crate) use source_formats::{reset_sheet_passes, sheet_passes};
pub(crate) use styles::*;

const MAX_MEDIA_BYTES: u64 = 20 * 1024 * 1024;

#[derive(Clone, Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_size: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strikethrough: bool,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub vert_align: Option<String>,
    pub wrap_text: bool,

#[serde(skip_serializing_if = "std::ops::Not::not")]
    pub shrink_to_fit: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill_color: Option<String>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub font_color_theme: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_color_tint: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill_color_theme: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill_color_tint: Option<f64>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_scheme: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub horizontal_alignment: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vertical_alignment: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub indent: Option<u32>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub text_rotation: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub number_format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub border_top: Option<BorderEdge>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub border_bottom: Option<BorderEdge>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub border_left: Option<BorderEdge>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub border_right: Option<BorderEdge>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub border_diagonal: Option<BorderEdge>,
    pub diagonal_up: bool,
    pub diagonal_down: bool,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub locked: Option<bool>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,

#[serde(skip)]
    pub border_inner_horizontal: Option<BorderEdge>,
    #[serde(skip)]
    pub border_inner_vertical: Option<BorderEdge>,
}

impl CellStyle {

pub fn styles_blank_cell(&self, default: &CellStyle) -> bool {
        self.fill_color.is_some()
            || self.border_top.is_some()
            || self.border_bottom.is_some()
            || self.border_left.is_some()
            || self.border_right.is_some()
            || self.border_diagonal.is_some()
            || self.number_format != default.number_format
            || self.font_family != default.font_family
            || self.font_size != default.font_size
            || self.bold != default.bold
            || self.italic != default.italic
            || self.underline != default.underline
            || self.strikethrough != default.strikethrough
            || self.vert_align != default.vert_align
            || self.font_color != default.font_color
            || self.horizontal_alignment != default.horizontal_alignment
            || self.vertical_alignment != default.vertical_alignment
            || self.indent != default.indent
            || self.text_rotation != default.text_rotation
            || self.wrap_text != default.wrap_text
            || self.shrink_to_fit != default.shrink_to_fit
            || self.locked != default.locked
            || self.hidden != default.hidden
    }
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct BorderEdge {
    pub style: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DrawingAnchor {
    pub from_row: usize,
    pub from_column: usize,
    pub from_row_offset: i64,
    pub from_column_offset: i64,
    pub to_row: usize,
    pub to_column: usize,
    pub to_row_offset: i64,
    pub to_column_offset: i64,

#[serde(skip_serializing_if = "std::ops::Not::not")]
    pub explicit_to: bool,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartSeries {
    pub name: String,

#[serde(skip_serializing_if = "Option::is_none")]
    pub name_ref: Option<String>,
    pub categories: Vec<String>,
    pub values: Vec<f64>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub blanks: Option<Vec<usize>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub number_format: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub category_format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub trendline: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub values_ref: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub categories_ref: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub point_colors: Option<Vec<PointColor>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub explosion_pct: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub point_explosions: Option<Vec<PointExplosion>>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_color: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub smooth: Option<bool>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub marker: Option<String>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub category_groups: Option<Vec<CategoryGroup>>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub plot: Option<String>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub data_labels: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub point_labels: Option<Vec<PointLabel>>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PointLabel {
    pub index: u32,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub show_val: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub offset_x: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub offset_y: Option<f64>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CategoryGroup {
    pub label: String,
    pub start: usize,
    pub end: usize,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PointColor {
    pub index: u32,
    pub color: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PointExplosion {
    pub index: u32,
    pub pct: u32,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeParagraph {

    #[serde(skip_serializing_if = "Option::is_none")]
    pub align: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub margin_left: Option<f64>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub indent: Option<f64>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub bullet_scheme: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub bullet_start_at: Option<u32>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub bullet_char: Option<String>,
    pub runs: Vec<ShapeRun>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeRun {
    pub text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "is_false")]
    pub bold: bool,
    #[serde(skip_serializing_if = "is_false")]
    pub italic: bool,
    #[serde(skip_serializing_if = "is_false")]
    pub underline: bool,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub size: Option<f64>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub caps: Option<String>,
}

fn is_false(value: &bool) -> bool {
    !*value
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ValueAxisBounds {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub min: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max: Option<f64>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AxisInfo {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub min: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub major_unit: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub num_fmt: Option<String>,
    pub major_gridlines: bool,

    pub hidden: bool,

    pub reversed: bool,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub label_size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub label_color: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub title_size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub title_color: Option<String>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub display_unit: Option<f64>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub display_unit_label: Option<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartTitleStyle {

    #[serde(skip_serializing_if = "Option::is_none")]
    pub size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AxisTitles {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub category: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value: Option<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartMetadata {
    pub chart_types: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bar_direction: Option<String>,
    pub title: String,

pub legend: String,

#[serde(skip_serializing_if = "Option::is_none")]
    pub data_labels: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub data_label_position: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub data_label_format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub axis_titles: Option<AxisTitles>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub grouping: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub gridlines: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value_axis: Option<ValueAxisBounds>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub category_axis_format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub gap_width_pct: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hole_size_pct: Option<u32>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub x_axis: Option<AxisInfo>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub y_axis: Option<AxisInfo>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub scatter_style: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_markers: Option<bool>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub secondary_y_axis: Option<AxisInfo>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub disp_blanks_as: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub title_style: Option<ChartTitleStyle>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub chart_area_fill: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub plot_area_fill: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub data_label_style: Option<ChartTitleStyle>,
    pub series: Vec<ChartSeries>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct VisualObject {
    pub id: String,
    pub sheet_id: String,
    pub kind: String,
    pub anchor: DrawingAnchor,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub chart: Option<ChartMetadata>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub chart_path: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub media_path: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub media_type: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub opacity: Option<f64>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub crop: Option<CropRect>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub fill_media_path: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill_media_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub shape_type: Option<String>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub custom_path: Option<CustomPath>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill_color: Option<String>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub fill_gradient: Option<FillGradient>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub line_color: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_width: Option<f64>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_dash: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_cap: Option<String>,

    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub flip_h: bool,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub flip_v: bool,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_color: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_anchor: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_vert_overflow: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_horz_overflow: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub paragraphs: Option<Vec<ShapeParagraph>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text: Option<String>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub prog_id: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub rotation: Option<f64>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub frame_width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub frame_height: Option<f64>,

#[serde(skip)]
    pub nv_id: Option<u32>,

#[serde(skip_serializing_if = "Option::is_none")]
    pub drawing_path: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub drawing_index: Option<usize>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub alt_text: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub edit_as: Option<String>,

    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink: Option<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CropRect {
    pub left: f64,
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CustomPath {
    pub width: f64,
    pub height: f64,
    pub d: String,

    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub stroke_only: bool,

#[serde(skip_serializing_if = "Option::is_none")]
    pub fill_d: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct MediaResult {
    pub media_type: String,
    pub base64: String,
}

#[derive(Clone)]
pub struct SheetVisualSource {
    pub sheet_id: String,
    pub worksheet_path: String,
}

#[derive(Clone)]
pub(crate) struct Relationship {
    pub(crate) target: String,
    pub(crate) relationship_type: String,
}

#[derive(Clone, Default)]
pub(crate) struct FontStyle {
    family: Option<String>,
    size: Option<f64>,
    bold: bool,
    italic: bool,
    underline: bool,
    strikethrough: bool,
    vert_align: Option<String>,
    color: Option<String>,
    color_theme: Option<usize>,
    color_tint: Option<f64>,
    scheme: Option<String>,
}

#[derive(Clone, Default)]
pub(crate) struct BorderSet {
    top: Option<BorderEdge>,
    bottom: Option<BorderEdge>,
    left: Option<BorderEdge>,
    right: Option<BorderEdge>,
    diagonal: Option<BorderEdge>,
    diagonal_up: bool,
    diagonal_down: bool,

vertical: Option<BorderEdge>,
    horizontal: Option<BorderEdge>,
}

#[derive(Clone, Default)]
pub struct ColorContext {
    theme: Vec<(u8, u8, u8)>,

fill_styles: Vec<Option<ThemeGradient>>,

indexed: Vec<String>,
}

#[derive(Clone, Debug)]
pub struct ThemeGradient {
    pub stops: Vec<ThemeGradientStop>,

    pub angle: f64,
}

#[derive(Clone, Debug)]
pub struct ThemeGradientStop {

    pub position: f64,

    pub modifiers: Vec<(String, f64)>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FillGradient {

    pub angle: f64,
    pub stops: Vec<FillGradientStop>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FillGradientStop {

    pub position: f64,
    pub color: String,
}

impl ColorContext {

#[cfg(test)]
    pub(crate) fn with_theme(theme: Vec<(u8, u8, u8)>) -> Self {
        ColorContext {
            theme,
            fill_styles: Vec::new(),
            indexed: Vec::new(),
        }
    }

pub fn palette_hex(&self) -> Option<Vec<String>> {
        if self.theme.is_empty() {
            return None;
        }
        Some(
            self.theme
                .iter()
                .map(|(red, green, blue)| format!("#{red:02X}{green:02X}{blue:02X}"))
                .collect(),
        )
    }
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ThemeFonts {
    pub major: String,
    pub minor: String,

#[serde(skip_serializing_if = "Option::is_none")]
    pub minor_ea: Option<String>,
}

pub fn read_theme_fonts(
    archive: &mut ZipArchive<File>,
) -> Result<Option<ThemeFonts>, SidecarError> {
    let Some(xml) = read_optional_xml(archive, "xl/theme/theme1.xml")? else {
        return Ok(None);
    };
    let document = parse_document(&xml, "theme1.xml")?;
    let Some(scheme) = document
        .descendants()
        .find(|node| node.has_tag_name("fontScheme"))
    else {
        return Ok(None);
    };
    let typeface = |name: &str, script: &str| -> Option<String> {
        scheme
            .children()
            .find(|child| child.has_tag_name(name))?
            .children()
            .find(|child| child.has_tag_name(script))?
            .attribute("typeface")
            .filter(|value| !value.is_empty())
            .map(ToOwned::to_owned)
    };
    Ok(
        match (
            typeface("majorFont", "latin"),
            typeface("minorFont", "latin"),
        ) {
            (Some(major), Some(minor)) => Some(ThemeFonts {
                major,
                minor,
                minor_ea: typeface("minorFont", "ea"),
            }),
            _ => None,
        },
    )
}

fn mc_children<'a, 'input>(parent: Node<'a, 'input>, tag: &str) -> Vec<Node<'a, 'input>> {
    let mut nodes = Vec::new();
    collect_mc_children(parent, tag, &mut nodes);
    nodes
}

fn collect_mc_children<'a, 'input>(
    parent: Node<'a, 'input>,
    tag: &str,
    nodes: &mut Vec<Node<'a, 'input>>,
) {
    for child in parent.children() {
        if child.has_tag_name(tag) {
            nodes.push(child);
        } else if child.has_tag_name("AlternateContent") {
            let branch = child
                .children()
                .find(|node| node.has_tag_name("Fallback"))
                .or_else(|| child.children().find(|node| node.has_tag_name("Choice")));
            if let Some(branch) = branch {
                collect_mc_children(branch, tag, nodes);
            }
        }
    }
}

fn is_chart_part(name: &str) -> bool {
    let lowered = name.to_ascii_lowercase().replace('\\', "/");
    let Some(rest) = lowered.strip_prefix("xl/") else {
        return false;
    };
    let Some(file) = rest.strip_prefix("charts/chart") else {
        return false;
    };
    let Some(stem) = file.strip_suffix(".xml") else {
        return false;
    };
    !stem.is_empty() && !stem.contains('/')
}

pub fn read_visual_objects(
    archive: &mut ZipArchive<File>,
    sheets: &[SheetVisualSource],
    colors: &ColorContext,
    formats: &mut SourceFormats,
) -> Result<Vec<VisualObject>, SidecarError> {

let chart_paths: Vec<String> = archive
        .file_names()
        .filter_map(Result::ok)
        .filter(|name| is_chart_part(name))
        .map(Cow::into_owned)
        .collect();
    if !chart_paths.is_empty() {
        let references: Vec<String> = chart_paths
            .iter()
            .flat_map(|path| charts::chart_formula_references(archive, path))
            .collect();
        formats.prefetch(archive, &references);
    }
    let mut visuals = Vec::new();

let mut ole_serial = 0usize;
    for sheet in sheets {
        let sheet_relationships = read_relationships(archive, &sheet.worksheet_path)?;
        let ole_objects = read_ole_objects(archive, &sheet.worksheet_path, &sheet_relationships)?;
        let ole_shape_ids: HashSet<u32> = ole_objects.iter().map(|ole| ole.shape_id).collect();
        let slicer_captions =
            read_slicer_captions(archive, &sheet.worksheet_path, &sheet_relationships);
        let drawing_relationship = sheet_relationships
            .values()
            .find(|relationship| relationship.relationship_type.ends_with("/drawing"));

if drawing_relationship.is_none() && ole_objects.is_empty() {
            continue;
        }
        let start = visuals.len();
        if let Some(drawing_relationship) = drawing_relationship {
            let drawing_path =
                resolve_part_target(&sheet.worksheet_path, &drawing_relationship.target)?;
            visuals.extend(read_drawing(
                archive,
                &drawing_path,
                &sheet.sheet_id,
                visuals.len(),
                colors,
                &ole_shape_ids,
                &slicer_captions,
                formats,
            )?);
        }
        if ole_objects.is_empty() {
            continue;
        }

let is_fallback = |visual: &VisualObject| {
            visual.kind == "shape" && visual.nv_id.is_some_and(|id| ole_shape_ids.contains(&id))
        };
        let mut fallback_slots: HashMap<u32, usize> = HashMap::new();
        for (index, visual) in visuals.iter().enumerate().skip(start) {
            if is_fallback(visual) {
                if let Some(id) = visual.nv_id {
                    fallback_slots.entry(id).or_insert(index);
                }
            }
        }
        for ole in ole_objects {
            let slot = fallback_slots.get(&ole.shape_id).copied();
            let Some(anchor) = ole
                .anchor
                .or_else(|| slot.map(|at| visuals[at].anchor.clone()))
            else {
                continue;
            };
            if anchor_is_zero_extent(&anchor) {
                continue;
            }
            ole_serial += 1;
            let visual = VisualObject {
                id: format!("ole-{ole_serial}"),
                sheet_id: sheet.sheet_id.clone(),
                kind: "ole".into(),
                anchor,
                chart: None,
                chart_path: None,
                media_type: ole
                    .preview_path
                    .as_deref()
                    .and_then(media_type_for_path)
                    .map(ToOwned::to_owned),
                media_path: ole.preview_path,
                opacity: None,
                crop: None,
                fill_media_path: None,
                fill_media_type: None,
                name: None,
                shape_type: None,
                custom_path: None,
                fill_color: ole.fill_color,
                fill_gradient: None,
                line_color: ole.frame_color,
                line_width: None,
                line_dash: None,
                line_cap: None,
                flip_h: false,
                flip_v: false,
                text_color: None,
                text_anchor: None,
                text_vert_overflow: None,
                text_horz_overflow: None,
                paragraphs: None,
                text: None,
                prog_id: Some(ole.prog_id),
                rotation: None,
                frame_width: None,
                frame_height: None,
                nv_id: None,

drawing_path: None,
                drawing_index: None,
                alt_text: None,
                edit_as: None,
                hyperlink: None,
            };
            match slot {
                Some(at) => visuals[at] = visual,
                None => visuals.push(visual),
            }
        }

visuals.retain(|visual| !is_fallback(visual));
    }
    Ok(visuals)
}

fn read_slicer_captions(
    archive: &mut ZipArchive<File>,
    worksheet_path: &str,
    relationships: &HashMap<String, Relationship>,
) -> HashMap<String, String> {
    let mut captions = HashMap::new();
    for relationship in relationships.values().filter(|relationship| {
        relationship.relationship_type.ends_with("/slicer")
            || relationship.relationship_type.ends_with("/timeline")
    }) {
        let Ok(path) = resolve_part_target(worksheet_path, &relationship.target) else {
            continue;
        };
        let Ok(xml) = read_xml(archive, &path) else {
            continue;
        };
        let Ok(document) = parse_document(&xml, &path) else {
            continue;
        };
        for node in document
            .descendants()
            .filter(|node| node.has_tag_name("slicer") || node.has_tag_name("timeline"))
        {
            if let (Some(name), Some(caption)) = (node.attribute("name"), node.attribute("caption"))
            {
                captions.insert(name.to_owned(), caption.to_owned());
            }
        }
    }
    captions
}

#[derive(Clone, Debug)]
pub(crate) struct OleObjectRecord {

pub(crate) shape_id: u32,
    pub(crate) prog_id: String,

pub(crate) preview_path: Option<String>,

    pub(crate) anchor: Option<DrawingAnchor>,

    pub(crate) frame_color: Option<String>,

    pub(crate) fill_color: Option<String>,
}

const EMU_PER_PIXEL: i64 = 9525;

pub(crate) fn read_ole_objects(
    archive: &mut ZipArchive<File>,
    worksheet_path: &str,
    sheet_relationships: &HashMap<String, Relationship>,
) -> Result<Vec<OleObjectRecord>, SidecarError> {
    let xml = read_worksheet_without_cells(archive, worksheet_path)?;
    if !xml.contains("oleObject") {
        return Ok(Vec::new());
    }
    let document = parse_document(&xml, worksheet_path)?;
    let mut records: Vec<OleObjectRecord> = Vec::new();
    for node in document
        .descendants()
        .filter(|node| node.has_tag_name("oleObject"))
    {
        let Some(shape_id) = node
            .attribute("shapeId")
            .and_then(|value| value.parse::<u32>().ok())
        else {
            continue;
        };
        let Some(prog_id) = node.attribute("progId") else {
            continue;
        };
        let object_pr = direct_child(node, "objectPr");
        let preview_path = object_pr
            .and_then(relationship_id)
            .and_then(|id| sheet_relationships.get(&id))
            .map(|relationship| resolve_part_target(worksheet_path, &relationship.target))
            .transpose()?;
        let anchor = object_pr
            .and_then(|node| direct_child(node, "anchor"))
            .and_then(parse_anchor);
        match records
            .iter_mut()
            .find(|record| record.shape_id == shape_id)
        {
            Some(existing) => {

                if existing.preview_path.is_none() {
                    existing.preview_path = preview_path;
                }
                if existing.anchor.is_none() {
                    existing.anchor = anchor;
                }
            }
            None => records.push(OleObjectRecord {
                shape_id,
                prog_id: prog_id.to_owned(),
                preview_path,
                anchor,
                frame_color: None,
                fill_color: None,
            }),
        }
    }

let legacy_path = document
        .descendants()
        .find(|node| node.has_tag_name("legacyDrawing"))
        .and_then(relationship_id)
        .and_then(|id| sheet_relationships.get(&id))
        .map(|relationship| resolve_part_target(worksheet_path, &relationship.target))
        .transpose()?;
    if let Some(legacy_path) = legacy_path {
        let vml_shapes = read_vml_object_shapes(archive, &legacy_path)?;
        for record in &mut records {
            let Some(shape) = vml_shapes.get(&record.shape_id) else {
                continue;
            };
            if record.anchor.is_none() {
                record.anchor = shape.anchor.clone();
            }
            if record.preview_path.is_none() {
                record.preview_path = shape.image_path.clone();
            }
            record.frame_color = shape.frame_color.clone();
            record.fill_color = shape.fill_color.clone();
        }
    }
    Ok(records)
}

#[derive(Clone, Debug, Default)]
pub(crate) struct VmlObjectShape {
    pub(crate) anchor: Option<DrawingAnchor>,
    pub(crate) image_path: Option<String>,

    pub(crate) frame_color: Option<String>,

    pub(crate) fill_color: Option<String>,
}

fn vml_color(value: Option<&str>, default: &str) -> String {
    let value = value.map(str::trim).unwrap_or("");
    match value.split_once(' ').map_or(value, |(head, _)| head) {
        hex if hex.starts_with('#') && hex.len() == 7 => hex.to_ascii_uppercase(),
        _ => default.to_owned(),
    }
}

fn vml_bool(value: &str) -> Option<bool> {
    match value.trim() {
        "t" | "true" | "1" => Some(true),
        "f" | "false" | "0" => Some(false),
        _ => None,
    }
}

pub(crate) fn read_vml_object_shapes(
    archive: &mut ZipArchive<File>,
    vml_path: &str,
) -> Result<HashMap<u32, VmlObjectShape>, SidecarError> {
    let Some(xml) = read_optional_xml(archive, vml_path)? else {
        return Ok(HashMap::new());
    };
    let Ok(document) = Document::parse(&xml) else {
        return Ok(HashMap::new());
    };
    let relationships = read_relationships(archive, vml_path)?;
    let shape_types: HashMap<String, (Option<bool>, Option<bool>)> = document
        .descendants()
        .filter(|node| node.has_tag_name("shapetype"))
        .filter_map(|node| {
            let id = node.attribute("id")?;
            Some((
                format!("#{id}"),
                (
                    node.attribute("filled").and_then(vml_bool),
                    node.attribute("stroked").and_then(vml_bool),
                ),
            ))
        })
        .collect();
    let mut shapes = HashMap::new();
    for node in document
        .descendants()
        .filter(|node| node.has_tag_name("shape"))
    {
        let Some(shape_id) = node
            .attribute("id")
            .and_then(|id| id.rsplit_once("_s"))
            .and_then(|(_, digits)| digits.parse::<u32>().ok())
        else {
            continue;
        };
        let inherited = node
            .attribute("type")
            .and_then(|kind| shape_types.get(kind))
            .copied()
            .unwrap_or((None, None));
        let filled = node
            .attribute("filled")
            .and_then(vml_bool)
            .or(inherited.0)
            .unwrap_or(true);
        let stroked = node
            .attribute("stroked")
            .and_then(vml_bool)
            .or(inherited.1)
            .unwrap_or(true);
        let fill_color = filled.then(|| vml_color(node.attribute("fillcolor"), "#FFFFFF"));
        let frame_color = stroked.then(|| vml_color(node.attribute("strokecolor"), "#000000"));
        let anchor = node
            .descendants()
            .find(|child| child.has_tag_name("Anchor"))
            .and_then(|child| child.text())
            .and_then(parse_vml_anchor);
        let image_path = node
            .descendants()
            .find(|child| child.has_tag_name("imagedata"))
            .and_then(|child| {
                child
                    .attributes()
                    .find(|attribute| attribute.name() == "relid" || attribute.name() == "id")
                    .map(|attribute| attribute.value().to_owned())
            })
            .and_then(|id| relationships.get(&id))
            .map(|relationship| resolve_part_target(vml_path, &relationship.target))
            .transpose()?;
        shapes.insert(
            shape_id,
            VmlObjectShape {
                anchor,
                image_path,
                frame_color,
                fill_color,
            },
        );
    }
    Ok(shapes)
}

pub(crate) fn parse_vml_anchor(text: &str) -> Option<DrawingAnchor> {
    let values: Vec<i64> = text
        .split(',')
        .map(|value| value.trim().parse::<i64>())
        .collect::<Result<_, _>>()
        .ok()?;
    let [
        from_column,
        from_column_px,
        from_row,
        from_row_px,
        to_column,
        to_column_px,
        to_row,
        to_row_px,
    ] = values[..]
    else {
        return None;
    };
    if from_column < 0 || from_row < 0 || to_column < 0 || to_row < 0 {
        return None;
    }
    Some(DrawingAnchor {
        from_row: from_row as usize,
        from_column: from_column as usize,
        from_row_offset: from_row_px * EMU_PER_PIXEL,
        from_column_offset: from_column_px * EMU_PER_PIXEL,
        to_row: to_row as usize,
        to_column: to_column as usize,
        to_row_offset: to_row_px * EMU_PER_PIXEL,
        to_column_offset: to_column_px * EMU_PER_PIXEL,
        explicit_to: true,
    })
}

pub fn read_media(
    archive: &mut ZipArchive<File>,
    media_path: &str,
) -> Result<MediaResult, SidecarError> {
    let mut entry = crate::zip_entry(archive, media_path)?;
    let declared = entry.size();
    if declared > MAX_MEDIA_BYTES {
        return Err(SidecarError::Workbook(
            "Embedded image exceeds the media response limit.".into(),
        ));
    }
    let media_type = media_type_for_path(media_path)
        .ok_or_else(|| SidecarError::Workbook("Unsupported embedded image type.".into()))?;
    let mut bytes = Vec::with_capacity(declared as usize);
    copy_entry_bounded(&mut entry, declared, MAX_MEDIA_BYTES, &mut bytes)?;
    Ok(MediaResult {
        media_type: media_type.to_owned(),
        base64: base64::engine::general_purpose::STANDARD.encode(bytes),
    })
}

pub struct PivotPartInfo {
    pub path: String,
    pub cache_path: Option<String>,
    pub output_ref: String,
    pub style_name: Option<String>,
    pub first_data_row: usize,

    pub first_data_col: usize,
    pub row_grand_totals: bool,
    pub show_row_stripes: bool,
    pub show_col_stripes: bool,

pub row_kinds: String,
}

fn pivot_row_kinds(document: &Document) -> String {
    let root = document.root_element();
    let pivot_fields: Vec<Node> = root
        .children()
        .find(|node| node.has_tag_name("pivotFields"))
        .map(|node| {
            node.children()
                .filter(|child| child.has_tag_name("pivotField"))
                .collect()
        })
        .unwrap_or_default();
    let row_field_outline: Vec<bool> = root
        .children()
        .find(|node| node.has_tag_name("rowFields"))
        .map(|node| {
            node.children()
                .filter(|child| child.has_tag_name("field"))
                .map(|field| {
                    field
                        .attribute("x")
                        .and_then(|value| value.parse::<usize>().ok())
                        .and_then(|index| pivot_fields.get(index))
                        .map(|pivot_field| pivot_field.attribute("outline") != Some("0"))
                        .unwrap_or(true)
                })
                .collect()
        })
        .unwrap_or_default();
    let row_field_count = row_field_outline.len();
    let Some(row_items) = root.children().find(|node| node.has_tag_name("rowItems")) else {
        return String::new();
    };
    row_items
        .children()
        .filter(|child| child.has_tag_name("i"))
        .map(|item| {
            let depth = item
                .attribute("r")
                .and_then(|value| value.parse::<usize>().ok())
                .unwrap_or(0);
            match item.attribute("t").unwrap_or("data") {
                "grand" => 'g',
                "blank" => 'b',
                "data" => {
                    let outer = depth + 1 < row_field_count
                        && row_field_outline.get(depth).copied().unwrap_or(true);
                    if !outer {
                        'd'
                    } else if depth == 0 {
                        's'
                    } else {
                        'S'
                    }
                }

_ => 't',
            }
        })
        .collect()
}

pub fn read_pivot_tables(
    archive: &mut ZipArchive<File>,
    worksheet_path: &str,
) -> Result<Vec<PivotPartInfo>, SidecarError> {
    let relationships = read_relationships(archive, worksheet_path)?;
    let mut infos = Vec::new();
    for relationship in relationships.values() {
        if !relationship.relationship_type.ends_with("/pivotTable") {
            continue;
        }
        let pivot_path = resolve_part_target(worksheet_path, &relationship.target)?;
        let Some(xml) = read_optional_xml(archive, &pivot_path)? else {
            continue;
        };
        let document = parse_document(&xml, &pivot_path)?;
        let Some(location) = document
            .descendants()
            .find(|node| node.has_tag_name("location"))
        else {
            continue;
        };
        let Some(output_ref) = location.attribute("ref") else {
            continue;
        };
        let first_data_row = location
            .attribute("firstDataRow")
            .and_then(|value| value.parse::<usize>().ok())
            .unwrap_or(1);
        let first_data_col = location
            .attribute("firstDataCol")
            .and_then(|value| value.parse::<usize>().ok())
            .unwrap_or(1);
        let root = document.root_element();
        let row_grand_totals = root
            .attribute("rowGrandTotals")
            .map(|value| value == "1" || value == "true")
            .unwrap_or(true);
        let style_info = document
            .descendants()
            .find(|node| node.has_tag_name("pivotTableStyleInfo"));
        let style_name = style_info
            .and_then(|node| node.attribute("name"))
            .map(str::to_owned);
        let show_row_stripes = style_info
            .and_then(|node| node.attribute("showRowStripes"))
            .is_some_and(|value| value == "1" || value == "true");
        let show_col_stripes = style_info
            .and_then(|node| node.attribute("showColStripes"))
            .is_some_and(|value| value == "1" || value == "true");
        let row_kinds = pivot_row_kinds(&document);
        let cache_path = read_relationships(archive, &pivot_path)?
            .values()
            .find(|part| part.relationship_type.ends_with("/pivotCacheDefinition"))
            .map(|part| resolve_part_target(&pivot_path, &part.target))
            .transpose()?;
        infos.push(PivotPartInfo {
            path: pivot_path,
            cache_path,
            output_ref: output_ref.to_owned(),
            style_name,
            first_data_row,
            first_data_col,
            row_grand_totals,
            show_row_stripes,
            show_col_stripes,
            row_kinds,
        });
    }
    Ok(infos)
}

pub struct ReadComment {
    pub reference: String,
    pub author: String,
    pub text: String,
    pub thread: Option<ThreadInfo>,

    pub image_media_path: Option<String>,
}

fn note_picture_paths(
    archive: &mut ZipArchive<File>,
    worksheet_path: &str,
) -> HashMap<String, String> {
    let mut pictures = HashMap::new();
    let Ok(relationships) = read_relationships(archive, worksheet_path) else {
        return pictures;
    };
    let Some(vml) = relationships
        .values()
        .find(|relationship| relationship.relationship_type.ends_with("/vmlDrawing"))
    else {
        return pictures;
    };
    let Ok(vml_path) = resolve_part_target(worksheet_path, &vml.target) else {
        return pictures;
    };
    let Ok(media_relationships) = read_relationships(archive, &vml_path) else {
        return pictures;
    };
    let Some(xml) = read_optional_xml(archive, &vml_path).ok().flatten() else {
        return pictures;
    };
    let Ok(document) = Document::parse(&xml) else {
        return pictures;
    };
    for shape in document
        .descendants()
        .filter(|node| node.has_tag_name("shape"))
    {

        let Some(client) = direct_child(shape, "ClientData") else {
            continue;
        };
        if client.attribute("ObjectType") != Some("Note") {
            continue;
        }
        let (Some(row), Some(column)) = (
            direct_child(client, "Row").and_then(|node| node.text()),
            direct_child(client, "Column").and_then(|node| node.text()),
        ) else {
            continue;
        };
        let (Ok(row), Ok(column)) = (row.trim().parse::<usize>(), column.trim().parse::<usize>())
        else {
            continue;
        };

let painted = direct_child(shape, "fill").filter(|fill| {
            fill.attributes()
                .any(|attribute| attribute.name() == "type" && attribute.value() == "frame")
                && fill
                    .attributes()
                    .any(|attribute| attribute.name() == "relid" || attribute.name() == "id")
        });
        let carrying = painted.or_else(|| direct_child(shape, "imagedata"));

        let Some(relationship_id) = carrying.and_then(|node| {
            node.attributes()
                .find(|attribute| attribute.name() == "relid" || attribute.name() == "id")
                .map(|attribute| attribute.value().to_owned())
        }) else {
            continue;
        };
        let Some(media) = media_relationships.get(relationship_id.as_str()) else {
            continue;
        };
        let Ok(media_path) = resolve_part_target(&vml_path, &media.target) else {
            continue;
        };
        if media_type_for_path(&media_path).is_none() {
            continue;
        }
        pictures.insert(format!("{}{}", column_label(column), row + 1), media_path);
    }
    pictures
}

fn column_label(mut index: usize) -> String {
    let mut label = String::new();
    loop {
        label.insert(0, char::from(b'A' + (index % 26) as u8));
        if index < 26 {
            return label;
        }
        index = index / 26 - 1;
    }
}

pub fn read_comments(
    archive: &mut ZipArchive<File>,
    worksheet_path: &str,
) -> Result<Vec<ReadComment>, SidecarError> {
    let relationships = read_relationships(archive, worksheet_path)?;
    let Some(comments_relationship) = relationships
        .values()
        .find(|relationship| relationship.relationship_type.ends_with("/comments"))
    else {
        return Ok(Vec::new());
    };
    let comments_path = resolve_part_target(worksheet_path, &comments_relationship.target)?;
    let Some(xml) = read_optional_xml(archive, &comments_path)? else {
        return Ok(Vec::new());
    };
    let threads = match relationships
        .values()
        .find(|relationship| relationship.relationship_type.ends_with("/threadedComment"))
    {
        Some(relationship) => {
            let path = resolve_part_target(worksheet_path, &relationship.target)?;
            read_threaded_comments(archive, &path)?
        }
        None => HashMap::new(),
    };
    let document = parse_document(&xml, &comments_path)?;
    let authors = document
        .descendants()
        .find(|node| node.has_tag_name("authors"))
        .map(|node| {
            node.children()
                .filter(|child| child.has_tag_name("author"))
                .map(|child| child.text().unwrap_or_default().to_owned())
                .collect::<Vec<_>>()
        })
        .unwrap_or_default();
    let pictures = note_picture_paths(archive, worksheet_path);
    Ok(document
        .descendants()
        .filter(|node| node.has_tag_name("comment"))
        .filter_map(|comment| {
            let reference = comment.attribute("ref")?.to_owned();
            let picture = pictures
                .get(
                    reference
                        .split(':')
                        .next()
                        .unwrap_or(&reference)
                        .replace('$', "")
                        .as_str(),
                )
                .cloned();
            if let Some(thread) = threads.get(&reference) {
                let body = std::iter::once(thread.text.as_str())
                    .chain(thread.replies.iter().map(|reply| reply.text.as_str()))
                    .collect::<Vec<_>>()
                    .join("\n\n");
                return Some(ReadComment {
                    reference,
                    author: thread.author.clone(),
                    text: body,
                    thread: Some(thread.clone()),
                    image_media_path: picture,
                });
            }
            let author = comment
                .attribute("authorId")
                .and_then(|id| id.parse::<usize>().ok())
                .and_then(|id| authors.get(id))
                .cloned()
                .unwrap_or_default();
            let text = comment
                .descendants()
                .filter(|node| node.has_tag_name("t"))
                .filter_map(|node| node.text())
                .collect::<String>();
            Some(ReadComment {
                reference,
                author,
                text,
                thread: None,
                image_media_path: picture,
            })
        })
        .collect())
}

fn read_threaded_comments(
    archive: &mut ZipArchive<File>,
    path: &str,
) -> Result<HashMap<String, ThreadInfo>, SidecarError> {
    let Some(xml) = read_optional_xml(archive, path)? else {
        return Ok(HashMap::new());
    };
    let persons = read_persons(archive)?;
    let document = parse_document(&xml, path)?;
    let mut threads: HashMap<String, ThreadInfo> = HashMap::new();
    for node in document
        .descendants()
        .filter(|node| node.has_tag_name("threadedComment"))
    {
        let Some(reference) = node.attribute("ref") else {
            continue;
        };
        let text = node
            .children()
            .find(|child| child.has_tag_name("text"))
            .and_then(|child| child.text())
            .unwrap_or_default()
            .to_owned();
        let person_id = node.attribute("personId").unwrap_or_default().to_owned();
        let author = persons.get(&person_id).cloned().unwrap_or_default();
        let id = node.attribute("id").unwrap_or_default().to_owned();
        let d_t = node.attribute("dT").unwrap_or_default().to_owned();
        let is_reply = node.attribute("parentId").is_some();
        match threads.get_mut(reference) {
            Some(thread) if is_reply => thread.replies.push(ThreadReplyInfo {
                id,
                person_id,
                author,
                d_t,
                text,
            }),
            Some(_) => {}
            None => {
                threads.insert(
                    reference.to_owned(),
                    ThreadInfo {
                        id,
                        person_id,
                        author,
                        d_t,
                        done: node.attribute("done") == Some("1"),
                        text,
                        replies: Vec::new(),
                    },
                );
            }
        }
    }
    Ok(threads)
}

fn read_persons(archive: &mut ZipArchive<File>) -> Result<HashMap<String, String>, SidecarError> {
    let path = read_relationships(archive, "xl/workbook.xml")?
        .values()
        .find(|relationship| relationship.relationship_type.ends_with("/person"))
        .map(|relationship| resolve_part_target("xl/workbook.xml", &relationship.target))
        .transpose()?
        .unwrap_or_else(|| "xl/persons/person.xml".to_owned());
    let Some(xml) = read_optional_xml(archive, &path)? else {
        return Ok(HashMap::new());
    };
    let document = parse_document(&xml, &path)?;
    Ok(document
        .descendants()
        .filter(|node| node.has_tag_name("person"))
        .filter_map(|node| {
            Some((
                node.attribute("id")?.to_owned(),
                node.attribute("displayName")?.to_owned(),
            ))
        })
        .collect())
}

const MAX_HEADER_FOOTER_PICTURE_BYTES: u64 = 2 * 1024 * 1024;

const MAX_HEADER_FOOTER_PICTURES: usize = 18;

pub fn read_header_footer_pictures(
    archive: &mut ZipArchive<File>,
    worksheet_path: &str,
    relationship_id: &str,
    sheet_index: usize,
) -> Result<Vec<crate::HeaderFooterPictureInfo>, SidecarError> {
    let relationships = read_relationships(archive, worksheet_path)?;
    let Some(relationship) = relationships.get(relationship_id) else {
        return Ok(Vec::new());
    };
    let vml_path = resolve_part_target(worksheet_path, &relationship.target)?;
    let Some(xml) = read_optional_xml(archive, &vml_path)? else {
        return Ok(Vec::new());
    };
    let Ok(document) = Document::parse(&xml) else {
        return Ok(Vec::new());
    };
    let media_relationships = read_relationships(archive, &vml_path)?;
    let mut pictures: Vec<crate::HeaderFooterPictureInfo> = Vec::new();
    for shape in document
        .descendants()
        .filter(|node| node.has_tag_name("shape"))
    {
        let Some(position) = shape.attribute("id").and_then(header_footer_slot) else {
            continue;
        };
        if pictures.iter().any(|picture| picture.position == position) {
            continue;
        }
        let Some(image_data) = direct_child(shape, "imagedata") else {
            continue;
        };

        let Some(relationship_id) = image_data
            .attributes()
            .find(|attribute| attribute.name() == "relid" || attribute.name() == "id")
            .map(|attribute| attribute.value())
        else {
            continue;
        };
        let Some(media) = media_relationships.get(relationship_id) else {
            continue;
        };
        let media_path = resolve_part_target(&vml_path, &media.target)?;
        let Some(media_type) = media_type_for_path(&media_path) else {
            continue;
        };
        let Some((width_pt, height_pt)) = shape.attribute("style").and_then(vml_size_pt) else {
            continue;
        };
        let Ok(entry) = crate::zip_entry(archive, &media_path) else {
            continue;
        };
        let size = entry.size();
        drop(entry);
        if size == 0 || size > MAX_HEADER_FOOTER_PICTURE_BYTES {
            continue;
        }
        pictures.push(crate::HeaderFooterPictureInfo {
            id: format!("hf-picture-{sheet_index}-{}", position.to_ascii_lowercase()),
            position,
            width_pt,
            height_pt,
            media_type: media_type.to_owned(),
            media_path,
        });
        if pictures.len() >= MAX_HEADER_FOOTER_PICTURES {
            break;
        }
    }
    Ok(pictures)
}

fn header_footer_slot(shape_id: &str) -> Option<String> {
    let upper = shape_id.trim().to_ascii_uppercase();
    let bytes = upper.as_bytes();
    if bytes.len() < 2
        || !matches!(bytes[0], b'L' | b'C' | b'R')
        || !matches!(bytes[1], b'H' | b'F')
    {
        return None;
    }
    matches!(&upper[2..], "" | "EVEN" | "FIRST").then_some(upper)
}

fn vml_size_pt(style: &str) -> Option<(f64, f64)> {
    let mut width = None;
    let mut height = None;
    for declaration in style.split(';') {
        let Some((name, value)) = declaration.split_once(':') else {
            continue;
        };
        match name.trim().to_ascii_lowercase().as_str() {
            "width" => width = css_length_pt(value.trim()),
            "height" => height = css_length_pt(value.trim()),
            _ => {}
        }
    }
    Some((width?, height?))
}

fn css_length_pt(value: &str) -> Option<f64> {
    let split = value
        .find(|character: char| character.is_ascii_alphabetic() || character == '%')
        .unwrap_or(value.len());
    let number: f64 = value[..split].trim().parse().ok()?;
    let factor = match value[split..].trim().to_ascii_lowercase().as_str() {
        "" | "pt" => 1.0,
        "in" => 72.0,
        "cm" => 72.0 / 2.54,
        "mm" => 72.0 / 25.4,
        "px" => 0.75,
        "pc" => 12.0,
        _ => return None,
    };
    let points = number * factor;
    (points.is_finite() && points > 0.0 && points <= 2_000.0).then_some(points)
}

pub fn table_part_paths(
    archive: &mut ZipArchive<File>,
    worksheet_path: &str,
) -> Result<Vec<String>, SidecarError> {
    let relationships = read_relationships(archive, worksheet_path)?;
    let mut paths = Vec::new();
    for relationship in relationships.values() {
        if relationship.relationship_type.ends_with("/table") {
            paths.push(resolve_part_target(worksheet_path, &relationship.target)?);
        }
    }
    Ok(paths)
}

pub fn hyperlink_targets(
    archive: &mut ZipArchive<File>,
    worksheet_path: &str,
) -> Result<HashMap<String, String>, SidecarError> {
    Ok(read_relationships(archive, worksheet_path)?
        .into_iter()
        .filter(|(_, relationship)| relationship.relationship_type.ends_with("/hyperlink"))
        .map(|(id, relationship)| (id, relationship.target))
        .collect())
}

pub(crate) fn read_relationships(
    archive: &mut ZipArchive<File>,
    source_path: &str,
) -> Result<HashMap<String, Relationship>, SidecarError> {
    let source = Path::new(source_path);
    let file_name = source
        .file_name()
        .and_then(|value| value.to_str())
        .ok_or_else(|| SidecarError::Workbook("Relationship source path is invalid.".into()))?;
    let parent = source.parent().unwrap_or_else(|| Path::new(""));
    let relationship_path = parent
        .join("_rels")
        .join(format!("{file_name}.rels"))
        .to_string_lossy()
        .replace('\\', "/");
    let Some(xml) = read_optional_xml(archive, &relationship_path)? else {
        return Ok(HashMap::new());
    };
    let document = parse_document(&xml, &relationship_path)?;
    Ok(document
        .descendants()
        .filter(|node| node.has_tag_name("Relationship"))
        .filter_map(|node| {
            Some((
                node.attribute("Id")?.to_owned(),
                Relationship {
                    target: node.attribute("Target")?.to_owned(),
                    relationship_type: node.attribute("Type").unwrap_or_default().to_owned(),
                },
            ))
        })
        .collect())
}

pub(crate) fn resolve_part_target(source_path: &str, target: &str) -> Result<String, SidecarError> {
    crate::archive::resolve_relationship_target(source_path, target)
}

fn read_worksheet_without_cells(
    archive: &mut ZipArchive<File>,
    path: &str,
) -> Result<String, SidecarError> {
    let entry = crate::zip_entry(archive, path)?;
    let mut reader = Reader::from_reader(BufReader::new(entry));
    let mut writer = Writer::new(Vec::new());
    let mut buffer = Vec::new();
    let mut skipped = Vec::new();
    loop {
        match reader.read_event_into(&mut buffer)? {
            Event::Eof => break,
            Event::Start(start) if start.local_name().as_ref() == b"sheetData" => {
                let end = start.to_end().into_owned();
                reader.read_to_end_into(end.name(), &mut skipped)?;
                skipped.clear();
            }
            Event::Empty(empty) if empty.local_name().as_ref() == b"sheetData" => {}
            event => writer.write_event(event)?,
        }
        buffer.clear();
    }
    String::from_utf8(writer.into_inner())
        .map_err(|_| SidecarError::Workbook(format!("{path} is not valid UTF-8.")))
}

fn read_xml(archive: &mut ZipArchive<File>, path: &str) -> Result<String, SidecarError> {
    read_optional_xml(archive, path)?
        .ok_or_else(|| SidecarError::Workbook(format!("Workbook is missing {path}.")))
}

pub(crate) fn read_optional_xml(
    archive: &mut ZipArchive<File>,
    path: &str,
) -> Result<Option<String>, SidecarError> {
    let Ok(mut entry) = crate::zip_entry(archive, path) else {
        return Ok(None);
    };
    let mut xml = String::new();
    entry.read_to_string(&mut xml)?;
    Ok(Some(xml))
}

pub(crate) fn parse_document<'a>(xml: &'a str, path: &str) -> Result<Document<'a>, SidecarError> {
    Document::parse(xml)
        .map_err(|error| SidecarError::Workbook(format!("Invalid XML in {path}: {error}")))
}

fn direct_child<'a>(node: Node<'a, 'a>, name: &str) -> Option<Node<'a, 'a>> {
    node.children().find(|child| child.has_tag_name(name))
}

fn relationship_id(node: Node<'_, '_>) -> Option<String> {
    node.attributes()
        .find(|attribute| attribute.name() == "id" || attribute.name() == "embed")
        .map(|attribute| attribute.value().to_owned())
}

fn drawing_name(anchor: Node<'_, '_>) -> Option<String> {
    anchor
        .descendants()
        .find(|node| node.has_tag_name("cNvPr"))
        .and_then(|node| node.attribute("name"))
        .map(ToOwned::to_owned)
}

fn media_type_for_path(path: &str) -> Option<&'static str> {

let extension = Path::new(path)
        .extension()
        .and_then(|value| value.to_str())?;
    let extension = extension.split(';').next().unwrap_or(extension);
    match extension.to_ascii_lowercase().as_str() {
        "png" => Some("image/png"),
        "jpg" | "jpeg" => Some("image/jpeg"),
        "gif" => Some("image/gif"),
        "bmp" => Some("image/bmp"),
        "webp" => Some("image/webp"),
        "svg" => Some("image/svg+xml"),

        "emf" => Some("image/x-emf"),
        "wmf" => Some("image/x-wmf"),
        "emz" => Some("image/x-emz"),
        "wmz" => Some("image/x-wmz"),
        _ => None,
    }
}

fn short_date_number_format(id: u32, short_date: Option<&str>) -> Option<String> {
    let short_date = short_date?;
    match id {
        14 | 55 | 56 => Some(short_date.to_owned()),
        22 => Some(format!("{short_date} hh:mm")),
        _ => None,
    }
}

fn locale_reserved_number_format(id: u32, locale: &str) -> Option<&'static str> {
    if !matches!(id, 27..=36 | 50..=58) {
        return None;
    }
    Some(match locale {
        "ja" => match id {
            27 | 36 | 50 | 57 => "yyyy/m/d",
            28 | 29 | 31 | 51 | 54 | 58 => "yyyy\"\u{5e74}\"m\"\u{6708}\"d\"\u{65e5}\"",
            30 => "m/d/yy",
            32 => "h\"\u{6642}\"mm\"\u{5206}\"",
            33 => "h\"\u{6642}\"mm\"\u{5206}\"ss\"\u{79d2}\"",
            34 | 52 => "yyyy\"\u{5e74}\"m\"\u{6708}\"",
            35 | 53 => "m\"\u{6708}\"d\"\u{65e5}\"",
            _ => "yyyy/m/d",
        },
        "ko" => match id {
            27 | 36 | 50 | 57 => "yyyy\"\u{5e74}\" mm\"\u{6708}\" dd\"\u{65e5}\"",
            28 | 29 | 51 | 54 | 58 => "mm-dd",
            30 => "mm-dd-yy",
            31 => "yyyy\"\u{b144}\" mm\"\u{c6d4}\" dd\"\u{c77c}\"",
            32 => "h\"\u{c2dc}\" mm\"\u{bd84}\"",
            33 => "h\"\u{c2dc}\" mm\"\u{bd84}\" ss\"\u{cd08}\"",
            34 | 35 | 52 | 53 => "yyyy-mm-dd",
            _ => "yyyy/m/d",
        },
        "zh" | "zh-TW" => match id {
            27 | 36 | 50 | 52 | 57 => "yyyy\"\u{5e74}\"m\"\u{6708}\"",
            28 | 29 | 51 | 53 | 54 | 58 => "m\"\u{6708}\"d\"\u{65e5}\"",
            30 => "m-d-yy",
            31 => "yyyy\"\u{5e74}\"m\"\u{6708}\"d\"\u{65e5}\"",
            32 | 34 => "h\"\u{65f6}\"mm\"\u{5206}\"",
            33 | 35 => "h\"\u{65f6}\"mm\"\u{5206}\"ss\"\u{79d2}\"",
            _ => "yyyy/m/d",
        },
        _ => match id {
            31 => "yyyy/m/d",
            _ => locale_short_date_format(locale),
        },
    })
}

fn builtin_number_format(id: u32, locale: &str) -> Option<&'static str> {
    if let Some(reserved) = locale_reserved_number_format(id, locale) {
        return Some(reserved);
    }
    match id {
        0 => Some("General"),
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        5 => Some(r##""$"#,##0_);("$"#,##0)"##),
        6 => Some(r##""$"#,##0_);[Red]("$"#,##0)"##),
        7 => Some(r##""$"#,##0.00_);("$"#,##0.00)"##),
        8 => Some(r##""$"#,##0.00_);[Red]("$"#,##0.00)"##),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        12 => Some("# ?/?"),
        13 => Some("# ??/??"),

14 => Some("m/d/yyyy"),
        15 => Some("d-mmm-yy"),
        16 => Some("d-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),

20 => Some("hh:mm"),
        21 => Some("hh:mm:ss"),
        22 => Some("m/d/yy hh:mm"),
        37 => Some("#,##0 ;(#,##0)"),
        38 => Some("#,##0 ;[Red](#,##0)"),
        39 => Some("#,##0.00;(#,##0.00)"),
        40 => Some("#,##0.00;[Red](#,##0.00)"),
        41 => Some(r#"_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)"#),
        42 => Some(r#"_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)"#),
        43 => Some(r#"_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)"#),
        44 => Some(r#"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"#),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),

47 => Some("mm:ss.0"),
        48 => Some("##0.0E+0"),
        49 => Some("@"),
        59 => Some("0"),
        60 => Some("0.00"),
        61 => Some("#,##0"),
        62 => Some("#,##0.00"),
        67 => Some("0%"),
        68 => Some("0.00%"),
        69 => Some("# ?/?"),
        70 => Some("# ??/??"),
        71 => Some("d/m/yyyy"),
        72 => Some("d-mmm-yy"),
        73 => Some("d-mmm"),
        74 => Some("mmm-yy"),
        75 => Some("h:mm"),
        76 => Some("h:mm:ss"),
        77 => Some("d/m/yyyy h:mm"),
        78 => Some("mm:ss"),
        79 => Some("[h]:mm:ss"),
        80 => Some("mm:ss.0"),
        81 => Some("d/m/yy"),
        _ => None,
    }
}

fn locale_short_date_format(locale: &str) -> &'static str {
    match locale {
        "en" => "m/d/yyyy",
        "de" | "pl" | "ru" => "d.m.yyyy",
        "nl" => "d-m-yyyy",
        _ => "d/m/yyyy",
    }
}

#[cfg(test)]
mod worksheet_without_cells_tests {
    use super::read_worksheet_without_cells;
    use crate::tests::open_fixture;
    use std::fs::File;
    use zip::ZipArchive;

    const CELLS: &str = r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>2</v></c></row><row r="2"><c r="A2"><f>B1*2</f><v>4</v></c></row></sheetData>"#;

    fn trimmed(xml: &str) -> String {
        let (_dir, path) = open_fixture(&[("xl/worksheets/sheet1.xml", xml)]);
        let mut archive = ZipArchive::new(File::open(&path).unwrap()).unwrap();
        read_worksheet_without_cells(&mut archive, "xl/worksheets/sheet1.xml").unwrap()
    }

    #[test]
    fn drops_the_cells_and_keeps_the_objects_around_them() {
        let xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><tabColor rgb="FF00FF00"/></sheetPr><cols><col min="1" max="1" width="12"/></cols>{CELLS}<legacyDrawing r:id="rId2"/><oleObjects><oleObject progId="Word.Document" shapeId="1025" r:id="rId3"/></oleObjects></worksheet>"#
        );
        let out = trimmed(&xml);
        assert!(!out.contains("<row"), "{out}");
        assert!(!out.contains("<c "), "{out}");
        assert!(!out.contains("sheetData"), "{out}");
        assert!(out.contains(r#"<tabColor rgb="FF00FF00"/>"#), "{out}");
        assert!(out.contains(r#"<legacyDrawing r:id="rId2"/>"#), "{out}");
        assert!(
            out.contains(r#"<oleObject progId="Word.Document" shapeId="1025" r:id="rId3"/>"#),
            "{out}"
        );
        assert!(roxmltree::Document::parse(&out).is_ok(), "{out}");
    }

    #[test]
    fn handles_a_prefixed_and_an_empty_sheet_data_element() {
        let prefixed = format!(
            r#"<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData><x:pageMargins left="0.7"/></x:worksheet>"#
        );
        let out = trimmed(&prefixed);
        assert!(!out.contains("<x:c "), "{out}");
        assert!(out.contains(r#"<x:pageMargins left="0.7"/>"#), "{out}");
        let empty = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><drawing r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></worksheet>"#;
        let out = trimmed(empty);
        assert!(out.contains("<drawing"), "{out}");
        assert!(!out.contains("sheetData"), "{out}");
    }
}
