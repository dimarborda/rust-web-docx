use crate::docx_parser::{
    is_dark_hex_str, BorderInfo, CellBorders, DocumentElement, HeaderFooterInfo, ImageRef,
    PageSetup, ParagraphInfo, RunInfo, SectionHeaderFooter, TableCellData, TableInfo, PAGE_BREAK,
};
use serde::{Deserialize, Serialize};
use std::collections::HashMap;

pub const PAGE_WIDTH: f64 = 800.0;
pub const PAGE_HEIGHT: f64 = 1130.0; // A4 standard ratio
pub const MARGIN_LEFT: f64 = 65.0;
pub const MARGIN_RIGHT: f64 = 65.0;
pub const MARGIN_TOP: f64 = 70.0;
pub const MARGIN_BOTTOM: f64 = 70.0;
pub const PRINTABLE_WIDTH: f64 = PAGE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT; // 670.0
pub const PRINTABLE_HEIGHT: f64 = PAGE_HEIGHT - MARGIN_TOP - MARGIN_BOTTOM; // 990.0

#[derive(Serialize, Deserialize, Debug, Clone)]
pub struct DocumentLayout {
    pub total_pages: usize,
    pub page_width: f64,
    pub page_height: f64,
    pub pages: Vec<PageLayout>,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
pub struct PageLayout {
    pub page_number: usize,
    pub width: f64,
    pub height: f64,
    pub margin_left: f64,
    pub margin_right: f64,
    pub printable_width: f64,
    pub bg_color: String,
    pub items: Vec<RenderCommand>,
}

#[derive(Serialize, Deserialize, Debug, Clone, PartialEq, Default)]
pub struct TextRun {
    pub text: String,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub color: String,
    pub font_size: Option<f64>,
    pub font_family: Option<String>,
    pub width: f64,
    /// Absolute x where the run starts (justification included)
    #[serde(default)]
    pub x: f64,
    /// Character offset of the run in its paragraph's text
    #[serde(default)]
    pub start: usize,
    /// Target of the `w:hyperlink` this run is inside, if any (PDF export turns it into a real
    /// link annotation at this run's position)
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub href: Option<String>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub strike: bool,
    /// Highlight color (hex without '#') drawn behind the run
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub highlight: Option<String>,
    /// Vertical shift of the baseline in px (negative raises superscript, positive lowers subscript)
    #[serde(default, skip_serializing_if = "is_zero")]
    pub baseline_shift: f64,
    /// Part of a tracked change (inserted, deleted or reformatted text)
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub revised: bool,
}

fn is_zero(v: &f64) -> bool {
    *v == 0.0
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[serde(tag = "type")]
pub enum RenderCommand {
    #[serde(rename = "text")]
    Text {
        text: String,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        font_size: f64,
        font_family: String,
        font_weight: String,
        font_style: String,
        color: String,
        align: String,
        paragraph_index: usize,
        line_index: usize,
        #[serde(default)]
        is_last_line: bool,
        #[serde(default)]
        max_width: f64,
        #[serde(default)]
        runs: Vec<TextRun>,
        /// Present on paragraph body lines (not on list labels or page decorations)
        #[serde(default, skip_serializing_if = "Option::is_none")]
        line: Option<LineRange>,
    },
    #[serde(rename = "table_cell")]
    TableCell {
        table_index: usize,
        row: usize,
        col: usize,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        text: String,
        #[serde(default)]
        lines: Vec<String>,
        is_header: bool,
        bg_color: Option<String>,
        color: String,
        font_size: f64,
        font_family: String,
        font_weight: String,
        align: String,
        border_color: String,
        /// Visible borders of this cell after resolving cell, table and table-style borders;
        /// a missing side has no border (the editor may show a non-printing gridline)
        #[serde(default)]
        borders: CellBorders,
    },
    #[serde(rename = "line")]
    Line {
        x1: f64,
        y1: f64,
        x2: f64,
        y2: f64,
        color: String,
        line_width: f64,
    },
    #[serde(rename = "image")]
    Image {
        data_url: String,
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        is_background: bool,
        opacity: f64,
        /// Body picture drawn: its paragraph and index among that paragraph's pictures
        /// (absent for backgrounds and header/footer pictures)
        #[serde(default, skip_serializing_if = "Option::is_none")]
        paragraph_index: Option<usize>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        image_index: Option<usize>,
        /// Floating picture (`wp:anchor`) rather than in line with the text
        #[serde(default)]
        anchored: bool,
    },
    /// Outline and fill of a shape or text box (its text comes as regular text items)
    #[serde(rename = "shape")]
    Shape {
        x: f64,
        y: f64,
        width: f64,
        height: f64,
        /// "rect", "roundRect", "ellipse" or "line"
        geometry: String,
        #[serde(default)]
        fill: Option<String>,
        #[serde(default)]
        stroke: Option<String>,
        stroke_width: f64,
        is_background: bool,
        /// Body shape drawn, as for pictures (absent for shapes that cannot be edited)
        #[serde(default, skip_serializing_if = "Option::is_none")]
        paragraph_index: Option<usize>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        image_index: Option<usize>,
        #[serde(default)]
        anchored: bool,
        /// A text box whose text can be edited: clicks inside it place the caret in its lines
        #[serde(default)]
        editable_text: bool,
    },
    #[serde(rename = "watermark")]
    Watermark {
        text: String,
        x: f64,
        y: f64,
        opacity: f64,
        font_size: f64,
        color: String,
        rotation_deg: f64,
    },
}

/// Which part of its paragraph a laid out line shows, for caret placement and hit testing
#[derive(Serialize, Deserialize, Debug, Clone, PartialEq)]
pub struct LineRange {
    /// Character offsets in the paragraph text: `[start, end)`
    pub start: usize,
    pub end: usize,
    /// Top of the line box (the text item's `y` is the baseline)
    pub top: f64,
    /// Extra px added to each space on justified lines
    pub space_extra: f64,
    /// Horizontal bounds of the line box (the paragraph's column, e.g. a table cell)
    #[serde(default)]
    pub left: f64,
    #[serde(default)]
    pub right: f64,
    /// Text box the line belongs to: its anchor paragraph and index among that paragraph's
    /// drawings (absent for body and table text)
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_box: Option<[usize; 2]>,
}

pub struct LayoutEngine {
    pub page_width: f64,
    pub page_height: f64,
    /// Pixels (data URLs) of the body's pictures by relationship id
    images: HashMap<String, String>,
    /// Draw tracked changes (Word's "All Markup"); without them the text reads as if every
    /// change were accepted ("No Markup")
    show_revisions: bool,
}

impl Default for LayoutEngine {
    fn default() -> Self {
        Self::new()
    }
}

impl LayoutEngine {
    pub fn new() -> Self {
        Self {
            page_width: PAGE_WIDTH,
            page_height: PAGE_HEIGHT,
            images: HashMap::new(),
            show_revisions: true,
        }
    }

    /// Provides the pixels of the body's pictures (relationship id → data URL)
    pub fn with_images(mut self, images: HashMap<String, String>) -> Self {
        self.images = images;
        self
    }

    /// Whether tracked changes are drawn (default) or the text shows as if all were accepted
    pub fn with_revisions(mut self, show: bool) -> Self {
        self.show_revisions = show;
        self
    }

    /// Computes the layout with estimated glyph widths (native builds and tests)
    #[allow(clippy::too_many_arguments)]
    pub fn compute_layout(
        &self,
        elements: &[DocumentElement],
        bg_color: &str,
        page_setup: &PageSetup,
        header_footer: &HeaderFooterInfo,
        bg_image_data_url: Option<&str>,
        watermark: Option<&str>,
        watermark_opacity: f64,
    ) -> DocumentLayout {
        let mut measurer = CachedMeasurer::new(EstimateMeasurer);
        self.compute_layout_with(
            elements,
            bg_color,
            page_setup,
            header_footer,
            bg_image_data_url,
            watermark,
            watermark_opacity,
            &mut measurer,
        )
    }

    /// Computes multi-page layout using `measurer` for text widths
    #[allow(clippy::too_many_arguments)]
    pub fn compute_layout_with(
        &self,
        elements: &[DocumentElement],
        bg_color: &str,
        page_setup: &PageSetup,
        header_footer: &HeaderFooterInfo,
        bg_image_data_url: Option<&str>,
        watermark: Option<&str>,
        watermark_opacity: f64,
        measurer: &mut dyn TextMeasurer,
    ) -> DocumentLayout {
        // "No Markup": the same layout over a copy without the tracked changes
        let (final_elements, final_hf);
        let (elements, header_footer) = if self.show_revisions {
            (elements, header_footer)
        } else {
            let mut els = elements.to_vec();
            strip_revisions(&mut els);
            let mut hf = header_footer.clone();
            for part in [&mut hf.header, &mut hf.footer] {
                strip_revisions(part);
            }
            for part in [&mut hf.first_header, &mut hf.first_footer]
                .into_iter()
                .flatten()
            {
                strip_revisions(part);
            }
            for s in hf.sections.iter_mut() {
                strip_revisions(&mut s.header);
                strip_revisions(&mut s.footer);
                for part in [
                    &mut s.first_header,
                    &mut s.first_footer,
                    &mut s.even_header,
                    &mut s.even_footer,
                ]
                .into_iter()
                .flatten()
                {
                    strip_revisions(part);
                }
            }
            final_elements = els;
            final_hf = hf;
            (&final_elements[..], &final_hf)
        };
        // Authors keep their color while the page lives: accepting the only change of the
        // first author must not repaint everyone else's
        let authors = revision_authors(elements, header_footer);
        REVISION_AUTHORS.with(|known| {
            let mut known = known.borrow_mut();
            for a in authors {
                if !known.contains(&a) {
                    known.push(a);
                }
            }
        });
        let page_w = page_setup.width.max(320.0);
        let page_h = page_setup.height.max(400.0);
        let margin_left = page_setup.margin_left.max(20.0);
        let margin_right = page_setup.margin_right.max(20.0);
        let margin_top = page_setup.margin_top.max(24.0);
        let margin_bottom = page_setup.margin_bottom.max(24.0);
        let hf = header_footer;
        // One entry per section; a value built by hand only has the last section's fields
        let legacy;
        let sections: &[SectionHeaderFooter] = if hf.sections.is_empty() {
            legacy = [SectionHeaderFooter {
                header: hf.header.clone(),
                footer: hf.footer.clone(),
                first_header: hf.first_header.clone(),
                first_footer: hf.first_footer.clone(),
                even_header: None,
                even_footer: None,
            }];
            &legacy
        } else {
            &hf.sections
        };
        // Documents read before header content was laid out only carry the header's pictures
        let laid_out_parts = sections.iter().any(|s| {
            !s.header.is_empty()
                || !s.footer.is_empty()
                || s.first_header.is_some()
                || s.first_footer.is_some()
                || s.even_header.is_some()
                || s.even_footer.is_some()
        });
        let header_inline_bottom = if laid_out_parts {
            0.0
        } else {
            hf.header_images
                .iter()
                .filter(|p| !p.image.anchored)
                .map(|p| page_setup.header_margin + p.image.height)
                .fold(0.0, f64::max)
        };
        let body_top = margin_top.max(header_inline_bottom);

        let mut geo = PageGeometry {
            page_w,
            page_h,
            margin_left,
            margin_right,
            printable_w: (page_w - margin_left - margin_right).max(100.0),
            top_first: body_top,
            top: body_top,
            bottom: page_h - margin_bottom,
            frame_top: margin_top,
            frame_bottom: page_h - margin_bottom,
            bg: css_color(bg_color, "#FFFFFF"),
        };

        // Header and footer of each kind of page of each section: laid out once to know their
        // height. A header taller than the top margin pushes the body down, a tall footer
        // pulls its end up, as in Word.
        let header_top = page_setup.header_margin.max(0.0);
        let mut heights: HashMap<(usize, bool, u8), f64> = HashMap::new();
        let mut bounds = PageBounds {
            sections: Vec::with_capacity(sections.len()),
        };
        for (si, section) in sections.iter().enumerate() {
            let mut kinds = [(geo.top, geo.bottom); 4];
            for (k, kind) in kinds.iter_mut().enumerate() {
                let (first, page_number) = (k & 1 == 1, if k & 2 == 2 { 2 } else { 1 });
                let mut height = |is_header: bool| {
                    let (variant, els) = page_part(section, is_header, first, page_number);
                    *heights.entry((si, is_header, variant)).or_insert_with(|| {
                        if els.is_empty() {
                            0.0
                        } else {
                            render_part(els, &geo, 0.0, &hf.images, measurer).1
                        }
                    })
                };
                let (header_h, footer_h) = (height(true), height(false));
                if laid_out_parts {
                    let top = margin_top.max(header_top + header_h);
                    let footer_space = page_setup.footer_margin.max(0.0) + footer_h;
                    let bottom = (page_h - margin_bottom)
                        .min(page_h - footer_space)
                        .max(top + 48.0);
                    *kind = (top, bottom);
                }
            }
            bounds.sections.push(kinds);
        }
        // The usual page (first section, not its first page) for what still reads `geo`
        (geo.top, geo.bottom) = bounds.get(0, false, 1);

        // Pass 1: measure every block; pass 2: paginate with look-ahead for keep rules
        let blocks: Vec<Block> = elements
            .iter()
            .map(|el| match el {
                DocumentElement::Paragraph(p) => Block::Paragraph(Box::new(prepare_paragraph(
                    p,
                    geo.margin_left,
                    geo.printable_w,
                    None,
                    measurer,
                    &[],
                ))),
                DocumentElement::Table(t) => Block::Table(prepare_table(t, &geo, measurer)),
            })
            .collect();

        let mut pag =
            Paginator::new(&geo, watermark, watermark_opacity, &self.images).with_bounds(&bounds);
        let mut flow = FlowState::default();
        for (i, block) in blocks.iter().enumerate() {
            match block {
                Block::Paragraph(b) => {
                    place_paragraph(&mut pag, &blocks, i, b, &mut flow, measurer)
                }
                Block::Table(t) => place_table(&mut pag, t, &mut flow),
            }
        }
        let (mut pages, page_sections) = pag.finish();
        let total_pages = pages.len();

        // Header and footer of each page: the ones of the section the page starts in, laid
        // out once per kind of page, or per page when they show page numbers
        let mut part_cache: HashMap<(usize, bool, u8), Vec<RenderCommand>> = HashMap::new();
        if laid_out_parts {
            for (i, page) in pages.iter_mut().enumerate() {
                let (section, first) = page_sections.get(i).copied().unwrap_or((0, i == 0));
                let si = section.min(sections.len() - 1);
                let mut prefix = Vec::new();
                for is_header in [true, false] {
                    let (variant, els) = page_part(&sections[si], is_header, first, i + 1);
                    if els.is_empty() {
                        continue;
                    }
                    let height = heights
                        .get(&(si, is_header, variant))
                        .copied()
                        .unwrap_or(0.0);
                    let top = if is_header {
                        header_top
                    } else {
                        page_h - page_setup.footer_margin.max(0.0) - height
                    };
                    match with_page_numbers(els, i + 1, total_pages) {
                        Some(numbered) => {
                            prefix.extend(render_part(&numbered, &geo, top, &hf.images, measurer).0)
                        }
                        None => {
                            let items =
                                part_cache
                                    .entry((si, is_header, variant))
                                    .or_insert_with(|| {
                                        render_part(els, &geo, top, &hf.images, measurer).0
                                    });
                            prefix.extend(items.iter().cloned());
                        }
                    }
                }
                // Behind the body, as Word draws them
                page.items.splice(0..0, prefix);
            }
        }

        for page in pages.iter_mut() {
            // 1. Full page background chosen in the editor ("Fondo / Marca de agua")
            if let Some(bg_url) = bg_image_data_url {
                page.items.insert(
                    0,
                    RenderCommand::Image {
                        data_url: bg_url.to_string(),
                        x: 0.0,
                        y: 0.0,
                        width: page_w,
                        height: page_h,
                        is_background: true,
                        opacity: 1.0,
                        paragraph_index: None,
                        image_index: None,
                        anchored: false,
                    },
                );
            }

            // 2. Header and footer pictures, positioned like the paragraph that anchors them
            let column = (geo.margin_left, page_w - geo.margin_right);
            let header_top = page_setup.header_margin;
            let footer_top = page_h - page_setup.footer_margin;
            for (placed, para_top) in header_footer
                .header_images
                .iter()
                .filter(|_| !laid_out_parts)
                .map(|p| (p, header_top))
                .chain(
                    header_footer
                        .footer_images
                        .iter()
                        .filter(|_| !laid_out_parts)
                        .map(|p| (p, footer_top - p.image.height)),
                )
            {
                let (x, y) = if placed.image.anchored {
                    anchored_position(&placed.image, &geo, column, para_top)
                } else {
                    (column.0, para_top)
                };
                let cmd = image_command(&placed.image, &placed.data_url, x, y, None);
                if placed.image.behind_text {
                    page.items.insert(0, cmd);
                } else {
                    page.items.push(cmd);
                }
            }

            if !laid_out_parts && !header_footer.header_text.is_empty() {
                page.items.push(RenderCommand::Text {
                    text: header_footer.header_text.clone(),
                    x: page_w - margin_right,
                    y: page_setup.header_margin.max(12.0) + 12.0,
                    width: 250.0,
                    height: 14.0,
                    font_size: 9.0,
                    font_family: "Inter, sans-serif".to_string(),
                    font_weight: "500".to_string(),
                    font_style: "normal".to_string(),
                    color: "#64748B".to_string(),
                    align: "right".to_string(),
                    paragraph_index: 0,
                    line_index: 0,
                    is_last_line: true,
                    max_width: 250.0,
                    runs: Vec::new(),
                    line: None,
                });
            }

            // 3. Footer (only if document has footer text)
            if !laid_out_parts && !header_footer.footer_text.is_empty() {
                page.items.push(RenderCommand::Text {
                    text: header_footer.footer_text.clone(),
                    x: margin_left,
                    y: page_h - page_setup.footer_margin.max(14.0),
                    width: 250.0,
                    height: 14.0,
                    font_size: 9.0,
                    font_family: "Inter, sans-serif".to_string(),
                    font_weight: "400".to_string(),
                    font_style: "normal".to_string(),
                    color: "#64748B".to_string(),
                    align: "left".to_string(),
                    paragraph_index: 0,
                    line_index: 0,
                    is_last_line: true,
                    max_width: 250.0,
                    runs: Vec::new(),
                    line: None,
                });
            }
        }

        let total_pages = pages.len();
        DocumentLayout {
            total_pages,
            page_width: page_w,
            page_height: page_h,
            pages,
        }
    }
}

/// The header (or footer) a page shows, and which kind it is (0 usual, 1 first page of the
/// section, 2 even page): the first-page one when the page opens a section with a different
/// first page, the even one on even pages when the document has them, otherwise the usual one
fn page_part(
    section: &SectionHeaderFooter,
    is_header: bool,
    first: bool,
    page_number: usize,
) -> (u8, &[DocumentElement]) {
    let (usual, first_page, even) = if is_header {
        (&section.header, &section.first_header, &section.even_header)
    } else {
        (&section.footer, &section.first_footer, &section.even_footer)
    };
    match (first_page, even) {
        (Some(els), _) if first => (1, els),
        (_, Some(els)) if page_number.is_multiple_of(2) => (2, els),
        _ => (0, usual),
    }
}

/// Body top and bottom of each kind of page of each section
struct PageBounds {
    /// Per section, indexed by `first page + 2 × even page`
    sections: Vec<[(f64, f64); 4]>,
}

impl PageBounds {
    fn get(&self, section: usize, first: bool, page_number: usize) -> (f64, f64) {
        let kinds = &self.sections[section.min(self.sections.len().saturating_sub(1))];
        kinds[usize::from(first) + 2 * usize::from(page_number.is_multiple_of(2))]
    }
}

/// Lays out header or footer content from `top` on a page of `geo`: its render commands (text
/// detached from the body, so the caret never goes there) and its height
fn render_part(
    elements: &[DocumentElement],
    geo: &PageGeometry,
    top: f64,
    images: &HashMap<String, String>,
    m: &mut dyn TextMeasurer,
) -> (Vec<RenderCommand>, f64) {
    let part_geo = PageGeometry {
        top_first: top,
        top,
        bottom: f64::MAX / 4.0,
        ..geo.clone()
    };
    let blocks: Vec<Block> = elements
        .iter()
        .map(|el| match el {
            DocumentElement::Paragraph(p) => Block::Paragraph(Box::new(prepare_paragraph(
                p,
                part_geo.margin_left,
                part_geo.printable_w,
                None,
                m,
                &[],
            ))),
            DocumentElement::Table(t) => Block::Table(prepare_table(t, &part_geo, m)),
        })
        .collect();
    let mut pag = Paginator::new(&part_geo, None, 0.0, images);
    let mut flow = FlowState::default();
    for (i, block) in blocks.iter().enumerate() {
        match block {
            Block::Paragraph(b) => place_paragraph(&mut pag, &blocks, i, b, &mut flow, m),
            Block::Table(t) => place_table(&mut pag, t, &mut flow),
        }
    }
    let height = pag.cursor_y - top;
    let mut items = pag.take_items();
    for cmd in items.iter_mut() {
        match cmd {
            // Header and footer paragraphs keep their caret lines (edited in header mode);
            // anything else in them (text box text, repeated rows) is not a caret target
            RenderCommand::Text {
                line,
                paragraph_index,
                ..
            } if *paragraph_index < crate::docx_parser::HEADER_FOOTER_BASE => *line = None,
            // Images and shapes keep the paragraph_index/image_index/editable_text already
            // computed for them (same as in the body): the canvas editor needs those to select
            // and drag anchored pictures and text boxes anchored in a header or footer.
            _ => {}
        }
    }
    (items, height)
}

/// `elements` with their page-number fields showing `page` / `total`, or `None` when they
/// have none
fn with_page_numbers(
    elements: &[DocumentElement],
    page: usize,
    total: usize,
) -> Option<Vec<DocumentElement>> {
    let mut any = false;
    let mut copy = elements.to_vec();
    crate::docx_parser::for_each_paragraph_mut(&mut copy, &mut |p| {
        if p.fields.is_empty() {
            return;
        }
        any = true;
        substitute_fields(p, page, total);
    });
    any.then_some(copy)
}

/// Replaces the cached result of each page field of `p` with the real value
fn substitute_fields(p: &mut ParagraphInfo, page: usize, total: usize) {
    let mut fields = p.fields.clone();
    fields.sort_by_key(|f| std::cmp::Reverse(f.start));
    // Every character tagged with the run it belongs to
    let mut chars: Vec<(char, usize)> = p
        .runs
        .iter()
        .enumerate()
        .flat_map(|(i, r)| r.text.chars().map(move |c| (c, i)))
        .collect();
    if p.runs.is_empty() {
        return;
    }
    for f in fields {
        let value = if f.kind == "PAGE" { page } else { total }.to_string();
        let start = f.start.min(chars.len());
        let end = f.end.clamp(start, chars.len());
        let run = chars
            .get(start)
            .or_else(|| chars.get(start.wrapping_sub(1)))
            .map_or(0, |c| c.1);
        chars.splice(start..end, value.chars().map(|c| (c, run)));
        // Deleted text after the field moves with the new length of its value
        let grown = value.chars().count() as isize - (end - start) as isize;
        for d in p.deleted.iter_mut().filter(|d| d.offset >= end) {
            d.offset = d.offset.saturating_add_signed(grown);
        }
    }
    for (i, r) in p.runs.iter_mut().enumerate() {
        r.text = chars.iter().filter(|c| c.1 == i).map(|c| c.0).collect();
    }
    p.text = p.runs.iter().map(|r| r.text.as_str()).collect();
}

/// Measures the advance width (px) of `text` in a font. The web build measures with the same
/// canvas API that draws the page, so line breaks match what is rendered exactly.
pub trait TextMeasurer {
    fn measure(&mut self, text: &str, font: &FontSpec) -> f64;
}

#[derive(Debug, Clone, PartialEq)]
pub struct FontSpec<'a> {
    /// Raw Word family ("Arial") or a CSS stack; the renderer maps both the same way
    pub family: &'a str,
    /// px
    pub size: f64,
    pub bold: bool,
    pub italic: bool,
}

/// Approximate glyph widths, for native builds and tests
pub struct EstimateMeasurer;

impl TextMeasurer for EstimateMeasurer {
    fn measure(&mut self, text: &str, font: &FontSpec) -> f64 {
        estimate_text_width(text, font.size) * if font.bold { 1.05 } else { 1.0 }
    }
}

/// Memoizes another measurer: a document measures the same words over and over
pub struct CachedMeasurer<M: TextMeasurer> {
    inner: M,
    cache: HashMap<String, f64>,
}

impl<M: TextMeasurer> CachedMeasurer<M> {
    pub fn new(inner: M) -> Self {
        CachedMeasurer {
            inner,
            cache: HashMap::new(),
        }
    }

    /// Reuses measurements from earlier layouts
    pub fn with_cache(inner: M, cache: HashMap<String, f64>) -> Self {
        CachedMeasurer { inner, cache }
    }

    /// Hands the measurements back for the next layout (dropped when they grow too large)
    pub fn into_cache(self) -> HashMap<String, f64> {
        if self.cache.len() > 300_000 {
            HashMap::new()
        } else {
            self.cache
        }
    }
}

impl<M: TextMeasurer> TextMeasurer for CachedMeasurer<M> {
    fn measure(&mut self, text: &str, font: &FontSpec) -> f64 {
        let key = format!(
            "{}|{}|{}{}|{}",
            font.family, font.size, font.bold as u8, font.italic as u8, text
        );
        if let Some(w) = self.cache.get(&key) {
            return *w;
        }
        let w = self.inner.measure(text, font);
        self.cache.insert(key, w);
        w
    }
}

const PX_PER_PT: f64 = 96.0 / 72.0;

/// Ascent and descent (em) behind Word's "single" line height: OS/2 win metrics plus line gap
fn font_vertical_metrics(family: &str) -> (f64, f64) {
    let first = family
        .split(',')
        .next()
        .unwrap_or("")
        .trim()
        .trim_matches(|c| c == '"' || c == '\'')
        .to_lowercase();
    let has = |names: &[&str]| names.iter().any(|n| first.contains(n));
    if has(&["calibri", "carlito"]) {
        (0.952, 0.269)
    } else if has(&["arial", "arimo", "helvetica", "liberation sans"]) {
        (0.938, 0.212)
    } else if has(&["times", "tinos", "liberation serif"]) {
        (0.933, 0.216)
    } else if has(&["cambria", "caladea"]) {
        (0.950, 0.222)
    } else if has(&["georgia"]) {
        (0.917, 0.219)
    } else if has(&["aptos"]) {
        (0.939, 0.261)
    } else if has(&["courier", "cousine", "consolas"]) {
        (0.833, 0.300)
    } else if has(&["verdana"]) {
        (1.005, 0.210)
    } else if has(&["tahoma"]) {
        (1.000, 0.207)
    } else if has(&["segoe"]) {
        (1.079, 0.251)
    } else {
        (0.920, 0.250)
    }
}

#[derive(Clone)]
struct PageGeometry {
    page_w: f64,
    page_h: f64,
    margin_left: f64,
    margin_right: f64,
    printable_w: f64,
    /// Content top of the first page (lower when a header logo is drawn)
    top_first: f64,
    top: f64,
    bottom: f64,
    /// Top and bottom page margins: the "margin" frame floating objects are positioned in
    /// (the body may start lower or end higher when the header or footer does not fit)
    frame_top: f64,
    frame_bottom: f64,
    bg: String,
}

/// A laid out line plus its vertical metrics
struct LineBox {
    line: LayoutLine,
    height: f64,
    /// Baseline offset from the top of the line box
    baseline: f64,
    /// Space skipped above the line to clear a floating picture (top-and-bottom wrapping)
    gap_before: f64,
    /// How far the next line starts below this one: its height, or 0 when the next line is the
    /// other half of the same row (text on both sides of a floating picture)
    advance: f64,
}

impl LineBox {
    /// Vertical space the line takes, including the space skipped above it
    fn outer_height(&self) -> f64 {
        self.gap_before + self.advance
    }
}

struct ParagraphBox<'a> {
    p: &'a ParagraphInfo,
    /// Left edge and width of the paragraph's column (page margin, or a table cell's content box)
    left: f64,
    width: f64,
    /// Extra x of the list label when a floating picture pushes the first line to the right
    label_shift: f64,
    /// Page (count of finished pages) the lines were fitted around floating pictures for;
    /// their `gap_before` only applies there
    wrap_page: Option<usize>,
    /// Text of the paragraph's text boxes laid out inside them, by picture index
    text_boxes: Vec<(usize, TextBoxContent<'a>)>,
    lines: Vec<LineBox>,
    font_size: f64,
    font_weight: &'static str,
    font_style: &'static str,
    font_family: String,
    color: String,
    space_before: f64,
    space_after: f64,
    label: Option<ListLabelGeometry>,
    top_border_h: f64,
}

impl<'a> ParagraphBox<'a> {
    fn lines_height(&self) -> f64 {
        self.lines.iter().map(LineBox::outer_height).sum()
    }

    fn text_box(&self, index: usize) -> Option<&TextBoxContent<'a>> {
        self.text_boxes
            .iter()
            .find(|(k, _)| *k == index)
            .map(|(_, c)| c)
    }
}

/// A text box's paragraphs laid out in its inner width, from x = its left inset
struct TextBoxContent<'a> {
    paragraphs: Vec<ParagraphBox<'a>>,
    height: f64,
}

fn prepare_text_box<'a>(img: &'a ImageRef, m: &mut dyn TextMeasurer) -> Option<TextBoxContent<'a>> {
    let tb = img.text_box.as_ref()?;
    let inner = (img.width - tb.inset_left - tb.inset_right).max(8.0);
    let paragraphs: Vec<ParagraphBox<'a>> = tb
        .paragraphs
        .iter()
        .map(|p| prepare_paragraph(p, tb.inset_left, inner, None, m, &[]))
        .collect();
    let height = paragraphs
        .iter()
        .map(|b| b.space_before + b.lines_height() + b.space_after)
        .sum();
    Some(TextBoxContent { paragraphs, height })
}

/// A table cell: its box and its paragraphs laid out inside it
struct CellBox<'a> {
    x: f64,
    width: f64,
    cell: &'a TableCellData,
    borders: CellBorders,
    paragraphs: Vec<ParagraphBox<'a>>,
    content_height: f64,
    /// First grid column the cell occupies
    grid_col: usize,
    merge: CellMerge,
}

/// Part a cell plays in a vertical merge (`w:vMerge`)
#[derive(Debug, Clone, Copy, PartialEq)]
enum CellMerge {
    None,
    /// Top cell of a merged block spanning this many rows; it is drawn once for all of them
    Start(usize),
    /// Covered by the merged cell above: not drawn
    Covered,
}

struct RowBox<'a> {
    height: f64,
    cells: Vec<CellBox<'a>>,
    is_header: bool,
}

struct TableBox<'a> {
    tbl: &'a TableInfo,
    rows: Vec<RowBox<'a>>,
}

/// Visible borders of a cell: its own `w:tcBorders` side, else the table's outer border on
/// the table edge or its inside border between cells
/// `col`..`col + span` are the grid columns the cell occupies out of `cols`
fn resolve_cell_borders(
    tbl: &TableInfo,
    cell: &TableCellData,
    row: usize,
    col: usize,
    span: usize,
    cols: usize,
) -> CellBorders {
    let tb = &tbl.borders;
    let rows = tbl.rich_rows.len();
    let pick = |own: &Option<BorderInfo>,
                outer: &Option<BorderInfo>,
                inner: &Option<BorderInfo>,
                at_edge: bool| {
        own.clone()
            .or_else(|| {
                if at_edge {
                    outer.clone()
                } else {
                    inner.clone()
                }
            })
            .filter(BorderInfo::is_visible)
    };
    CellBorders {
        top: pick(&cell.borders.top, &tb.top, &tb.inside_h, row == 0),
        bottom: pick(
            &cell.borders.bottom,
            &tb.bottom,
            &tb.inside_h,
            row + 1 == rows,
        ),
        left: pick(&cell.borders.left, &tb.left, &tb.inside_v, col == 0),
        right: pick(
            &cell.borders.right,
            &tb.right,
            &tb.inside_v,
            col + span >= cols,
        ),
    }
}

/// Word's default cell margins: 0.08" left/right, none top/bottom
const CELL_PAD_X: f64 = 7.2;
const CELL_PAD_Y: f64 = 1.0;

enum Block<'a> {
    Paragraph(Box<ParagraphBox<'a>>),
    Table(TableBox<'a>),
}

fn css_color(c: &str, fallback: &str) -> String {
    if c.is_empty() || c.eq_ignore_ascii_case("auto") {
        fallback.to_string()
    } else if c.starts_with('#') {
        c.to_string()
    } else {
        format!("#{}", c)
    }
}

/// Lays out a paragraph in the column starting at `left` with `width` px. `auto_color`
/// replaces the default text color (e.g. white text in dark table cells, like Word's "auto").
/// `slots` narrow (or push down) lines to keep them clear of floating pictures
fn prepare_paragraph<'a>(
    p: &'a ParagraphInfo,
    left: f64,
    width: f64,
    auto_color: Option<&str>,
    m: &mut dyn TextMeasurer,
    slots: &[LineSlot],
) -> ParagraphBox<'a> {
    let (font_size, _, font_weight, font_family, default_color) = get_paragraph_typography(p);
    let color = css_color(&p.color, auto_color.unwrap_or(&default_color));
    let lines = layout_paragraph_lines(p, font_size, &color, &font_family, left, width, slots, m);
    let label = list_label_geometry(p, font_size, &font_family, m);

    let lines: Vec<LineBox> = lines
        .into_iter()
        .enumerate()
        .map(|(idx, line)| {
            // The tallest run sets the line's natural height
            let (size, family) = line
                .runs
                .iter()
                .filter(|r| r.text != "\t" && !r.text.trim().is_empty())
                .map(|r| {
                    (
                        r.font_size.unwrap_or(font_size),
                        r.font_family.as_deref().unwrap_or(&font_family),
                    )
                })
                .fold((font_size, font_family.as_str()), |best, cur| {
                    if cur.0 > best.0 {
                        cur
                    } else {
                        best
                    }
                });
            let (ascent, descent) = font_vertical_metrics(family);
            let natural = size * (ascent + descent);
            let height = if let Some(pt) = p.line_exact {
                pt * PX_PER_PT
            } else if let Some(pt) = p.line_at_least {
                natural.max(pt * PX_PER_PT)
            } else {
                natural * p.line_spacing.unwrap_or(1.0)
            };
            // Extra leading sits above the text, as in Word
            let mut baseline = height - descent * size;
            let mut height = height;
            // Inline pictures stand on the baseline; the line grows to fit the tallest one
            let tallest = line.images.iter().map(|i| i.height).fold(0.0, f64::max);
            if tallest > baseline {
                height += tallest - baseline;
                baseline = tallest;
            }
            let gap_before = slots.get(idx).map_or(0.0, |s| s.gap);
            LineBox {
                line,
                height,
                baseline,
                gap_before,
                advance: height,
            }
        })
        .collect();
    // A row split in two around a floating picture: both halves share its top and baseline
    let mut lines = lines;
    for i in 1..lines.len() {
        if slots.get(i).is_some_and(|s| s.same_row) {
            let height = lines[i].height.max(lines[i - 1].height);
            let baseline = lines[i].baseline.max(lines[i - 1].baseline);
            for k in [i - 1, i] {
                lines[k].height = height;
                lines[k].baseline = baseline;
            }
            lines[i - 1].advance = 0.0;
            lines[i].advance = height;
        }
    }

    let (space_before, space_after) = (p.space_before * PX_PER_PT, p.space_after * PX_PER_PT);
    let top_border_h = p
        .borders
        .top
        .as_ref()
        .map_or(0.0, |b| b.space.max(3.0) + b.sz_px);

    let label_shift = match (&label, slots.first()) {
        (Some(g), Some(slot)) => (slot.left - g.text_offset).max(0.0),
        _ => 0.0,
    };
    let text_boxes = p
        .images
        .iter()
        .enumerate()
        .filter_map(|(k, img)| Some((k, prepare_text_box(img, m)?)))
        .collect();

    ParagraphBox {
        p,
        left,
        width,
        label_shift,
        wrap_page: None,
        text_boxes,
        lines,
        font_size,
        font_weight,
        font_style: if p.italic { "italic" } else { "normal" },
        font_family,
        color,
        space_before,
        space_after,
        label,
        top_border_h,
    }
}

fn prepare_table<'a>(
    tbl: &'a TableInfo,
    geo: &PageGeometry,
    m: &mut dyn TextMeasurer,
) -> TableBox<'a> {
    // Column widths come from the grid (twips → px); tables wider than the text area shrink
    let columns = tbl
        .rich_rows
        .iter()
        .map(|r| r.cells.len())
        .max()
        .unwrap_or(0)
        .max(tbl.grid_cols.len())
        .max(1);
    let grid_px: Vec<f64> = tbl.grid_cols.iter().map(|w| w / 15.0).collect();
    let grid_total: f64 = grid_px.iter().sum();
    let col_widths: Vec<f64> = if grid_total > 0.0 {
        let scale = if grid_total > geo.printable_w * 1.05 {
            geo.printable_w / grid_total
        } else {
            1.0
        };
        let mut widths: Vec<f64> = grid_px.iter().map(|w| w * scale).collect();
        while widths.len() < columns {
            widths.push(geo.printable_w / columns as f64);
        }
        widths
    } else {
        vec![geo.printable_w / columns as f64; columns]
    };

    let def_mar_left = tbl.cell_margins.left.unwrap_or(CELL_PAD_X);
    let def_mar_right = tbl.cell_margins.right.unwrap_or(CELL_PAD_X);
    let def_mar_top = tbl.cell_margins.top.unwrap_or(CELL_PAD_Y);
    let def_mar_bottom = tbl.cell_margins.bottom.unwrap_or(CELL_PAD_Y);

    // Left edge of every grid column
    let total_cols = col_widths.len();
    let mut col_x = vec![geo.margin_left];
    for w in &col_widths {
        col_x.push(col_x.last().copied().unwrap_or(geo.margin_left) + w);
    }

    let mut rows: Vec<RowBox> = tbl
        .rich_rows
        .iter()
        .enumerate()
        .map(|(row_index, row)| {
            let mut grid = row.grid_before.min(total_cols.saturating_sub(1));
            let cells: Vec<CellBox> = row
                .cells
                .iter()
                .map(|cell| {
                    // A cell spans `grid_span` grid columns (cells past the grid get an extra
                    // column of their own)
                    let span = cell
                        .grid_span
                        .max(1)
                        .min(total_cols.saturating_sub(grid).max(1));
                    let x = col_x
                        .get(grid)
                        .copied()
                        .unwrap_or_else(|| *col_x.last().unwrap());
                    let width = if grid + span <= total_cols {
                        col_x[grid + span] - col_x[grid]
                    } else {
                        geo.printable_w / total_cols.max(1) as f64
                    };
                    let dark = cell.bg_color.as_deref().is_some_and(is_dark_hex_str);
                    let pad_left = cell
                        .margins
                        .as_ref()
                        .and_then(|m| m.left)
                        .unwrap_or(def_mar_left);
                    let pad_right = cell
                        .margins
                        .as_ref()
                        .and_then(|m| m.right)
                        .unwrap_or(def_mar_right);
                    let pad_top = cell
                        .margins
                        .as_ref()
                        .and_then(|m| m.top)
                        .unwrap_or(def_mar_top);
                    let pad_bottom = cell
                        .margins
                        .as_ref()
                        .and_then(|m| m.bottom)
                        .unwrap_or(def_mar_bottom);

                    let paragraphs: Vec<ParagraphBox> = cell
                        .paragraphs
                        .iter()
                        .map(|p| {
                            let inner = (width - pad_left - pad_right).max(10.0);
                            prepare_paragraph(
                                p,
                                x + pad_left,
                                inner,
                                dark.then_some("#FFFFFF"),
                                m,
                                &[],
                            )
                        })
                        .collect();
                    let content_height = pad_top
                        + pad_bottom
                        + paragraphs
                            .iter()
                            .map(|b| b.space_before + b.lines_height() + b.space_after)
                            .sum::<f64>();
                    let borders =
                        resolve_cell_borders(tbl, cell, row_index, grid, span, total_cols);
                    let merge = match cell.v_merge.as_deref() {
                        Some("restart") => CellMerge::Start(1),
                        Some(_) => CellMerge::Covered,
                        None => CellMerge::None,
                    };
                    let cell_box = CellBox {
                        x,
                        width,
                        cell,
                        borders,
                        paragraphs,
                        content_height,
                        grid_col: grid,
                        merge,
                    };
                    grid += span;
                    cell_box
                })
                .collect();
            RowBox {
                height: 0.0,
                cells,
                is_header: row.is_header,
            }
        })
        .collect();

    // Vertical merges: a "restart" cell covers the "continue" cells below it in its column.
    // A "continue" with nothing above to extend is drawn as a normal cell, as Word does.
    for r in 0..rows.len() {
        for c in 0..rows[r].cells.len() {
            if rows[r].cells[c].merge == CellMerge::Covered {
                let covered = r > 0
                    && rows[r - 1].cells.iter().any(|above| {
                        above.grid_col == rows[r].cells[c].grid_col
                            && matches!(above.merge, CellMerge::Start(_) | CellMerge::Covered)
                    });
                if !covered {
                    rows[r].cells[c].merge = CellMerge::None;
                }
            }
            if rows[r].cells[c].merge != CellMerge::Start(1) {
                continue;
            }
            let col = rows[r].cells[c].grid_col;
            let mut span = 1;
            let mut bottom = None;
            while let Some(below) = rows
                .get(r + span)
                .and_then(|row| row.cells.iter().find(|x| x.grid_col == col))
            {
                if below.merge != CellMerge::Covered {
                    break;
                }
                bottom = below.borders.bottom.clone();
                span += 1;
            }
            rows[r].cells[c].merge = if span > 1 {
                CellMerge::Start(span)
            } else {
                CellMerge::None
            };
            if span > 1 {
                // The merged cell's bottom edge is the last covered cell's
                rows[r].cells[c].borders.bottom = bottom;
            }
        }
    }

    // Row heights from the cells that end in the row; merged cells add what they still need
    // to the last row they cover
    for (r, row) in rows.iter_mut().enumerate() {
        let natural = row
            .cells
            .iter()
            .filter(|c| c.merge == CellMerge::None)
            .map(|c| c.content_height)
            .fold(8.0, f64::max);
        let spec = &tbl.rich_rows[r];
        row.height = match spec.height_px {
            Some(h) if spec.height_rule.as_deref() == Some("exact") => h,
            Some(h) => natural.max(h),
            None => natural,
        };
    }
    for r in 0..rows.len() {
        for c in 0..rows[r].cells.len() {
            if let CellMerge::Start(span) = rows[r].cells[c].merge {
                let last = (r + span - 1).min(rows.len() - 1);
                let have: f64 = rows[r..=last].iter().map(|row| row.height).sum();
                let need = rows[r].cells[c].content_height;
                let exact = tbl.rich_rows[last].height_rule.as_deref() == Some("exact");
                if need > have && !exact {
                    rows[last].height += need - have;
                }
            }
        }
    }

    TableBox { tbl, rows }
}

/// Places content top to bottom and starts new pages as needed
struct Paginator<'a> {
    geo: &'a PageGeometry,
    watermark: Option<&'a str>,
    watermark_opacity: f64,
    /// Body pictures by relationship id
    images: &'a HashMap<String, String>,
    pages: Vec<PageLayout>,
    items: Vec<RenderCommand>,
    /// Floating objects behind and in front of the text: (stacking order, arrival, commands),
    /// sorted when the page is finished so the one with the higher `z_order` ends up on top
    behind: Vec<(i64, usize, Vec<RenderCommand>)>,
    front: Vec<(i64, usize, Vec<RenderCommand>)>,
    /// Areas of the current page that floating pictures keep free of text
    exclusions: Vec<Exclusion>,
    cursor_y: f64,
    /// Body top and bottom of each kind of page of each section (the header and footer
    /// shown there decide them); `None` keeps `geo`'s for every page
    bounds: Option<&'a PageBounds>,
    /// Body top and bottom of the current page
    top: f64,
    bottom: f64,
    /// Section the next block belongs to
    section: usize,
    /// Section the current page started in, and whether that section starts with it
    open_section: usize,
    open_first: bool,
    /// The next page opens a section (a section break asked for it)
    section_start: bool,
    /// (section, opens the section) of every finished page
    page_sections: Vec<(usize, bool)>,
}

impl<'a> Paginator<'a> {
    fn new(
        geo: &'a PageGeometry,
        watermark: Option<&'a str>,
        watermark_opacity: f64,
        images: &'a HashMap<String, String>,
    ) -> Self {
        Paginator {
            geo,
            watermark,
            watermark_opacity,
            images,
            pages: Vec::new(),
            items: Vec::new(),
            behind: Vec::new(),
            front: Vec::new(),
            exclusions: Vec::new(),
            cursor_y: geo.top_first,
            bounds: None,
            top: geo.top_first,
            bottom: geo.bottom,
            section: 0,
            open_section: 0,
            open_first: true,
            section_start: false,
            page_sections: Vec::new(),
        }
    }

    /// Uses per-page body bounds from now on, starting with the first page
    fn with_bounds(mut self, bounds: &'a PageBounds) -> Self {
        self.bounds = Some(bounds);
        (self.top, self.bottom) = bounds.get(0, true, 1);
        self.cursor_y = self.top;
        self
    }

    fn page_top(&self) -> f64 {
        self.top
    }

    /// The paragraph just placed ends its section; with `page_break` the next section starts
    /// on a new page (or on this one, if nothing was placed on it yet)
    fn end_section(&mut self, page_break: bool) {
        self.section += 1;
        if !page_break {
            return;
        }
        if self.at_top() {
            self.open_section = self.section;
            self.open_first = true;
            self.open_bounds();
        } else {
            self.section_start = true;
            self.new_page();
        }
    }

    /// Takes the body bounds of the page now open
    fn open_bounds(&mut self) {
        let page_number = self.pages.len() + 1;
        (self.top, self.bottom) = match self.bounds {
            Some(b) => b.get(self.open_section, self.open_first, page_number),
            None => (self.geo.top, self.geo.bottom),
        };
        self.cursor_y = self.top;
    }

    fn at_top(&self) -> bool {
        self.cursor_y <= self.page_top() + 0.01
    }

    fn remaining(&self) -> f64 {
        self.bottom - self.cursor_y
    }

    /// Room on the current page from its top: what any block taller than this can never fit
    fn capacity(&self) -> f64 {
        self.bottom - self.top
    }

    /// Adds a floating object's commands behind or in front of the text
    fn float(&mut self, z: i64, behind: bool, cmds: Vec<RenderCommand>) {
        let seq = self.behind.len() + self.front.len();
        if behind {
            self.behind.push((z, seq, cmds));
        } else {
            self.front.push((z, seq, cmds));
        }
    }

    /// The page's commands: objects behind the text, the text, objects in front of it
    fn take_items(&mut self) -> Vec<RenderCommand> {
        let order = |list: &mut Vec<(i64, usize, Vec<RenderCommand>)>| {
            let mut list = std::mem::take(list);
            list.sort_by_key(|(z, seq, _)| (*z, *seq));
            list.into_iter()
                .flat_map(|(_, _, cmds)| cmds)
                .collect::<Vec<_>>()
        };
        let mut items = order(&mut self.behind);
        items.append(&mut self.items);
        items.extend(order(&mut self.front));
        items
    }

    fn new_page(&mut self) {
        let mut items = self.take_items();
        if let Some(wm) = self.watermark {
            add_watermark_command(
                &mut items,
                wm,
                self.watermark_opacity,
                self.geo.page_w,
                self.geo.page_h,
            );
        }
        self.pages.push(PageLayout {
            page_number: self.pages.len() + 1,
            width: self.geo.page_w,
            height: self.geo.page_h,
            margin_left: self.geo.margin_left,
            margin_right: self.geo.margin_right,
            printable_width: self.geo.printable_w,
            bg_color: self.geo.bg.clone(),
            items,
        });
        self.page_sections
            .push((self.open_section, self.open_first));
        self.open_section = self.section;
        self.open_first = std::mem::take(&mut self.section_start);
        self.open_bounds();
        self.exclusions.clear();
    }

    /// The pages, and the (section, opens the section) of each
    fn finish(mut self) -> (Vec<PageLayout>, Vec<(usize, bool)>) {
        if !self.items.is_empty()
            || !self.front.is_empty()
            || !self.behind.is_empty()
            || self.pages.is_empty()
        {
            self.new_page();
        }
        (self.pages, self.page_sections)
    }
}

/// What the previous block left for the spacing between it and the next one
#[derive(Default)]
struct FlowState {
    pending_after: f64,
    prev_style: Option<String>,
    prev_contextual: bool,
}

/// Height that must stay on one page with a `keepNext` paragraph: the chain of following
/// keepNext paragraphs plus the first lines of the paragraph (or row of the table) after them
fn keep_chain_height(blocks: &[Block], start: usize) -> f64 {
    let mut h = 0.0;
    let mut j = start;
    while j < blocks.len() && j - start <= 20 {
        match &blocks[j] {
            Block::Paragraph(b) if j == start || b.p.keep_next => {
                if j > start {
                    h += b.space_before + b.top_border_h;
                }
                h += b.lines_height() + b.space_after;
                if !b.p.keep_next {
                    break;
                }
            }
            Block::Paragraph(b) => {
                let first_lines = if b.p.widow_control { 2 } else { 1 };
                h += b.space_before
                    + b.top_border_h
                    + b.lines
                        .iter()
                        .take(first_lines)
                        .map(|l| l.height)
                        .sum::<f64>();
                break;
            }
            Block::Table(t) => {
                h += t.rows.first().map_or(0.0, |r| r.height);
                break;
            }
        }
        j += 1;
    }
    h
}

fn place_paragraph(
    pag: &mut Paginator,
    blocks: &[Block],
    i: usize,
    b: &ParagraphBox,
    flow: &mut FlowState,
    m: &mut dyn TextMeasurer,
) {
    let p = b.p;
    if p.page_break_before && !pag.at_top() {
        pag.new_page();
    }

    // contextualSpacing drops the spacing between paragraphs of the same style
    let same_style = flow.prev_style.as_deref() == Some(p.style.as_str());
    let after_prev = if same_style && flow.prev_contextual {
        0.0
    } else {
        flow.pending_after
    };
    let before = if same_style && p.contextual_spacing {
        0.0
    } else {
        b.space_before
    };
    let lead =
        |pag: &Paginator| if pag.at_top() { 0.0 } else { after_prev } + before + b.top_border_h;

    // keepLines / keepNext: move to a new page when the block fits on a page but not here
    let total = b.lines_height();
    let keep_height = if p.keep_next {
        Some(keep_chain_height(blocks, i) - b.space_after)
    } else if p.keep_lines {
        Some(total)
    } else {
        None
    };
    if let Some(h) = keep_height {
        if !pag.at_top()
            && h + lead(pag) > pag.remaining()
            && h + before + b.top_border_h <= pag.capacity()
        {
            pag.new_page();
        }
    }
    pag.cursor_y += lead(pag) - b.top_border_h;

    if let Some(ref top) = p.borders.top {
        let y = pag.cursor_y;
        pag.items.push(RenderCommand::Line {
            x1: pag.geo.margin_left,
            y1: y,
            x2: pag.geo.page_w - pag.geo.margin_right,
            y2: y,
            color: css_color(&top.color, "#CBD5E1"),
            line_width: top.sz_px.max(0.75),
        });
        pag.cursor_y += b.top_border_h;
    }

    // Floating pictures (this paragraph's and earlier ones on the page) narrow the lines
    // beside them or push them below
    register_floats(pag, b, pag.cursor_y);
    let wrapped;
    let b = match wrap_around_floats(pag, b, pag.cursor_y, m) {
        Some(w) => {
            wrapped = w;
            &wrapped
        }
        None => b,
    };

    // Lines, split into chunks at manual page breaks, with widow/orphan control
    let n = b.lines.len();
    let mut k0 = 0;
    let mut seg_top = pag.cursor_y;
    while k0 < n {
        let chunk_end = (k0..n)
            .find(|&k| b.lines[k].line.page_break_after)
            .map_or(n, |k| k + 1);
        let mut fit = 0;
        let mut h = 0.0;
        while k0 + fit < chunk_end && h + b.lines[k0 + fit].outer_height() <= pag.remaining() + 0.01
        {
            h += b.lines[k0 + fit].outer_height();
            fit += 1;
        }
        let rest = chunk_end - k0;
        let mut k = fit;
        if fit < rest {
            if p.widow_control {
                // No single last line at the top of the next page (widow)...
                if rest - k == 1 && k >= 2 {
                    k -= 1;
                }
                // ...and no single first line at the bottom of this one (orphan)
                if k == 1 && k0 == 0 && rest > 1 {
                    k = 0;
                }
            }
            if k == 0 && pag.at_top() {
                k = fit.max(1);
            }
        }
        for idx in k0..k0 + k {
            draw_line(pag, b, idx);
        }
        k0 += k;
        let hard_break = k0 == chunk_end && k > 0 && b.lines[chunk_end - 1].line.page_break_after;
        if k0 < n || hard_break {
            draw_left_border(pag, b, seg_top);
            pag.new_page();
            seg_top = pag.cursor_y;
        }
    }
    draw_left_border(pag, b, seg_top);

    if let Some(ref bottom) = p.borders.bottom {
        let empty = b.lines.len() == 1 && b.lines[0].line.text.is_empty();
        let y = if empty {
            pag.cursor_y
        } else {
            pag.cursor_y + 3.0
        };
        pag.items.push(RenderCommand::Line {
            x1: pag.geo.margin_left,
            y1: y,
            x2: pag.geo.page_w - pag.geo.margin_right,
            y2: y,
            color: css_color(&bottom.color, "#CBD5E1"),
            line_width: bottom.sz_px.max(1.0),
        });
        pag.cursor_y += bottom.space.max(3.0) + bottom.sz_px;
    }

    flow.pending_after = b.space_after;
    flow.prev_style = Some(p.style.clone());
    flow.prev_contextual = p.contextual_spacing;

    if p.ends_section {
        pag.end_section(p.section_break_after);
    } else if p.section_break_after && !pag.at_top() {
        pag.new_page();
    }
}

fn draw_line(pag: &mut Paginator, b: &ParagraphBox, idx: usize) {
    if idx == 0 {
        place_floating_images(pag, b, pag.cursor_y, true);
    }
    let lb = &b.lines[idx];
    if b.wrap_page == Some(pag.pages.len()) {
        pag.cursor_y += lb.gap_before;
    }
    push_line_items(&mut pag.items, b, idx, pag.cursor_y);
    push_inline_images(pag, b, idx, pag.cursor_y);
    pag.cursor_y += lb.advance;
}

/// Puts a paragraph's floating pictures on the current page where they are anchored, behind
/// or in front of the text. With `register`, those that wrap text keep their area free of
/// it for the rest of the page.
fn place_floating_images(pag: &mut Paginator, b: &ParagraphBox, para_top: f64, register: bool) {
    if register {
        register_floats(pag, b, para_top);
    }
    for (k, img) in
        b.p.images
            .iter()
            .enumerate()
            .filter(|(_, img)| img.anchored)
    {
        let (x, y) = anchored_position(img, pag.geo, (b.left, b.left + b.width), para_top);
        let cmds = drawing_commands(pag.images, b, k, x, y);
        pag.float(img.z_order, img.behind_text, cmds);
    }
}

/// What draws picture or shape `k` of a paragraph with its top-left corner at (x, y)
fn drawing_commands(
    images: &HashMap<String, String>,
    b: &ParagraphBox,
    k: usize,
    x: f64,
    y: f64,
) -> Vec<RenderCommand> {
    let img = &b.p.images[k];
    // Shapes read from legacy VML are drawn but cannot be selected or edited
    let body = (!img.vml).then_some((b.p.index, k));
    if img.shape.is_none() {
        return images
            .get(&img.rel_id)
            .map(|url| image_command(img, url, x, y, body))
            .into_iter()
            .collect();
    }
    shape_commands(images, img, b.text_box(k), x, y, body)
}

/// The outline and fill of a shape, then the text of its text box
fn shape_commands(
    images: &HashMap<String, String>,
    img: &ImageRef,
    content: Option<&TextBoxContent>,
    x: f64,
    y: f64,
    body: Option<(usize, usize)>,
) -> Vec<RenderCommand> {
    let style = img.shape.clone().unwrap_or_default();
    let mut out = vec![RenderCommand::Shape {
        x,
        y,
        width: img.width,
        height: img.height,
        geometry: style.geometry,
        fill: style.fill.map(|c| css_color(&c, "#FFFFFF")),
        stroke: style.stroke.map(|c| css_color(&c, "#000000")),
        stroke_width: style.stroke_width,
        is_background: img.behind_text,
        paragraph_index: body.map(|(p, _)| p),
        image_index: body.map(|(_, i)| i),
        anchored: img.anchored,
        editable_text: false,
    }];
    let (Some(tb), Some(content)) = (img.text_box.as_ref(), content) else {
        return out;
    };
    // Paragraphs numbered for editing (see `TEXT_BOX_BASE`) keep their caret lines
    let editable = body.filter(|_| {
        tb.paragraphs
            .first()
            .is_some_and(|p| p.index >= crate::docx_parser::TEXT_BOX_BASE)
    });
    if let (Some(RenderCommand::Shape { editable_text, .. }), Some(_)) = (out.first_mut(), editable)
    {
        *editable_text = true;
    }
    let inner_h = img.height - tb.inset_top - tb.inset_bottom;
    let free = (inner_h - content.height).max(0.0);
    let mut top = y
        + tb.inset_top
        + match tb.v_anchor.as_str() {
            "ctr" => free / 2.0,
            "b" => free,
            _ => 0.0,
        };
    for pb in &content.paragraphs {
        top += pb.space_before;
        for idx in 0..pb.lines.len() {
            let lb = &pb.lines[idx];
            top += lb.gap_before;
            let start = out.len();
            push_line_items(&mut out, pb, idx, top);
            for li in &lb.line.images {
                let inner = &pb.p.images[li.index];
                if let Some(url) = images.get(&inner.rel_id) {
                    out.push(image_command(
                        inner,
                        url,
                        li.x,
                        top + lb.baseline - li.height,
                        None,
                    ));
                }
            }
            out[start..]
                .iter_mut()
                .for_each(|cmd| shift_into_box(cmd, x, editable));
            top += lb.advance;
        }
        top += pb.space_after;
    }
    out
}

/// Moves a command laid out from x = 0 to a box starting at `dx`. The text of an editable
/// text box (`editable` = its anchor paragraph and index) keeps its caret line, tagged with the
/// box; any other box text is left out of caret navigation.
fn shift_into_box(cmd: &mut RenderCommand, dx: f64, editable: Option<(usize, usize)>) {
    match cmd {
        RenderCommand::Text { x, runs, line, .. } => {
            *x += dx;
            runs.iter_mut().for_each(|r| r.x += dx);
            match (line.as_mut(), editable) {
                (Some(range), Some((p, i))) => {
                    range.left += dx;
                    range.right += dx;
                    range.text_box = Some([p, i]);
                }
                _ => *line = None,
            }
        }
        RenderCommand::Image { x, .. } => *x += dx,
        RenderCommand::Line { x1, x2, .. } => {
            *x1 += dx;
            *x2 += dx;
        }
        _ => {}
    }
}

/// Draws the inline pictures of line `idx`, standing on its baseline
fn push_inline_images(pag: &mut Paginator, b: &ParagraphBox, idx: usize, top: f64) {
    let lb = &b.lines[idx];
    for li in &lb.line.images {
        let cmds = drawing_commands(pag.images, b, li.index, li.x, top + lb.baseline - li.height);
        pag.items.extend(cmds);
    }
}

/// Narrowest text column worth filling beside a floating picture; less than this and the
/// line moves below the picture
const MIN_WRAP_WIDTH: f64 = 72.0;

/// Area of the page a floating picture keeps free of text (its box plus `dist*`)
#[derive(Debug, Clone)]
struct Exclusion {
    left: f64,
    right: f64,
    top: f64,
    bottom: f64,
    /// Text goes above and below only (top-and-bottom wrapping)
    full_width: bool,
    /// Side text may take: "bothSides", "left", "right" or "largest"
    side: String,
    paragraph: usize,
    image: usize,
    /// Contour (page coordinates) for tight / through wrapping, and the distances kept from it
    polygon: Option<Vec<(f64, f64)>>,
    dist_left: f64,
    dist_right: f64,
}

impl Exclusion {
    /// Horizontal extent the exclusion takes in the band `y0..y1`, or `None` when its contour
    /// does not reach the band
    fn x_range(&self, y0: f64, y1: f64) -> Option<(f64, f64)> {
        if self.top >= y1 || self.bottom <= y0 {
            return None;
        }
        let Some(poly) = &self.polygon else {
            return Some((self.left, self.right));
        };
        let mut xs: Vec<f64> = Vec::new();
        for (i, &(px, py)) in poly.iter().enumerate() {
            let (qx, qy) = poly[(i + 1) % poly.len()];
            if py >= y0 && py <= y1 {
                xs.push(px);
            }
            for band in [y0, y1] {
                if (py - band) * (qy - band) < 0.0 {
                    xs.push(px + (band - py) * (qx - px) / (qy - py));
                }
            }
        }
        let min = xs.iter().copied().fold(f64::INFINITY, f64::min);
        let max = xs.iter().copied().fold(f64::NEG_INFINITY, f64::max);
        (min.is_finite() && max.is_finite())
            .then_some((min - self.dist_left, max + self.dist_right))
    }
}

/// How a line must give way to floating pictures: insets from the column edges, or space to
/// skip above it
#[derive(Debug, Clone, Copy, Default, PartialEq)]
struct LineSlot {
    left: f64,
    right: f64,
    gap: f64,
    /// Second half of a row whose text flows on both sides of a floating picture: drawn at the
    /// same height as the line before it
    same_row: bool,
}

/// Records the text-wrapping pictures anchored in `b` as exclusions of the current page
fn register_floats(pag: &mut Paginator, b: &ParagraphBox, para_top: f64) {
    for (k, img) in
        b.p.images
            .iter()
            .enumerate()
            .filter(|(_, img)| img.wraps_text())
    {
        if pag
            .exclusions
            .iter()
            .any(|e| e.paragraph == b.p.index && e.image == k)
        {
            continue;
        }
        let (x, y) = anchored_position(img, pag.geo, (b.left, b.left + b.width), para_top);
        let contour =
            matches!(img.wrap.as_str(), "tight" | "through") && img.wrap_polygon.len() >= 3;
        pag.exclusions.push(Exclusion {
            left: x - img.dist_left,
            right: x + img.width + img.dist_right,
            top: y - img.dist_top,
            bottom: y + img.height + img.dist_bottom,
            full_width: img.wrap == "topAndBottom",
            side: img.wrap_side.clone(),
            paragraph: b.p.index,
            image: k,
            polygon: contour.then(|| {
                img.wrap_polygon
                    .iter()
                    .map(|[fx, fy]| (x + fx * img.width, y + fy * img.height))
                    .collect()
            }),
            dist_left: img.dist_left,
            dist_right: img.dist_right,
        });
    }
}

/// Where each line starting at `start_y` may go, given the exclusions of the page.
/// `heights` are the expected line heights (the last one repeats). A row with room on both
/// sides of a picture (`bothSides`) gets two slots, the second marked `same_row`.
fn line_slots(
    exclusions: &[Exclusion],
    column: (f64, f64),
    start_y: f64,
    page_bottom: f64,
    heights: &[f64],
) -> Vec<LineSlot> {
    let (col_left, col_right) = column;
    let mut slots = Vec::new();
    let mut top = start_y;
    let max_lines = heights.len() * 4 + 16;
    let mut n = 0;
    while n < max_lines && top < page_bottom {
        let h = heights
            .get(n)
            .or(heights.last())
            .copied()
            .unwrap_or(16.0)
            .max(1.0);
        let mut y = top;
        let mut intervals: Vec<(f64, f64)> = Vec::new();
        for _ in 0..16 {
            let overlapping: Vec<(&Exclusion, f64, f64)> = exclusions
                .iter()
                .filter_map(|e| {
                    let (l, r) = e.x_range(y, y + h)?;
                    (l < col_right && r > col_left).then_some((e, l, r))
                })
                .collect();
            let blocked = overlapping.iter().any(|(e, _, _)| e.full_width);
            intervals = vec![(col_left, col_right)];
            for &(e, l, r) in &overlapping {
                if e.full_width {
                    continue;
                }
                let mut cut = Vec::new();
                for (a, b) in intervals {
                    if r <= a || l >= b {
                        cut.push((a, b));
                        continue;
                    }
                    if l > a {
                        cut.push((a, l));
                    }
                    if r < b {
                        cut.push((r, b));
                    }
                }
                intervals = cut;
                let text_left_only = match e.side.as_str() {
                    "left" => Some(true),
                    "right" => Some(false),
                    "largest" => Some(l - col_left >= col_right - r),
                    // bothSides: text on whichever sides have room
                    _ => None,
                };
                match text_left_only {
                    Some(true) => intervals.retain(|&(a, _)| a < l),
                    Some(false) => intervals.retain(|&(_, b)| b > r),
                    None => {}
                }
            }
            intervals.retain(|&(a, b)| b - a >= MIN_WRAP_WIDTH);
            if !blocked && !intervals.is_empty() {
                break;
            }
            // No room beside the pictures: continue below the first one that ends
            intervals.clear();
            let below = overlapping
                .iter()
                .map(|(e, _, _)| e.bottom)
                .fold(f64::INFINITY, f64::min);
            if !below.is_finite() || below <= y {
                break;
            }
            y = below;
        }
        let gap = y - top;
        if intervals.len() > 2 {
            // At most two halves per row: keep the two widest, in reading order
            let mut widest = intervals.clone();
            widest.sort_by(|a, b| (b.1 - b.0).total_cmp(&(a.1 - a.0)));
            widest.truncate(2);
            intervals.retain(|i| widest.contains(i));
        }
        if intervals.is_empty() {
            slots.push(LineSlot {
                gap,
                ..LineSlot::default()
            });
            n += 1;
        } else {
            for (j, &(a, b)) in intervals.iter().enumerate() {
                slots.push(LineSlot {
                    left: a - col_left,
                    right: col_right - b,
                    gap: if j == 0 { gap } else { 0.0 },
                    same_row: j > 0,
                });
            }
            n += intervals.len();
        }
        top = y + h;
    }
    while slots.last() == Some(&LineSlot::default()) {
        slots.pop();
    }
    slots
}

/// The paragraph laid out again around the floating pictures of the page, or `None` when
/// none of them reaches its lines
fn wrap_around_floats<'a>(
    pag: &Paginator,
    b: &ParagraphBox<'a>,
    top: f64,
    m: &mut dyn TextMeasurer,
) -> Option<ParagraphBox<'a>> {
    if pag.exclusions.is_empty() {
        return None;
    }
    let column = (b.left, b.left + b.width);
    let heights: Vec<f64> = b.lines.iter().map(|l| l.height).collect();
    let slots = line_slots(&pag.exclusions, column, top, pag.bottom, &heights);
    if slots.is_empty() {
        return None;
    }
    let first = prepare_paragraph(b.p, b.left, b.width, None, m, &slots);
    // Narrower lines may change line heights (pictures, mixed sizes): settle once more
    let heights: Vec<f64> = first.lines.iter().map(|l| l.height).collect();
    let again = line_slots(&pag.exclusions, column, top, pag.bottom, &heights);
    let mut wrapped = if again == slots {
        first
    } else {
        prepare_paragraph(b.p, b.left, b.width, None, m, &again)
    };
    wrapped.wrap_page = Some(pag.pages.len());
    Some(wrapped)
}

/// Top-left corner of a floating picture, from what its position is relative to
fn anchored_position(
    img: &ImageRef,
    geo: &PageGeometry,
    column: (f64, f64),
    para_top: f64,
) -> (f64, f64) {
    let (left, right) = match img.h_relative.as_str() {
        "page" => (0.0, geo.page_w),
        "leftMargin" | "insideMargin" => (0.0, geo.margin_left),
        "rightMargin" | "outsideMargin" => (geo.page_w - geo.margin_right, geo.page_w),
        "column" | "character" => column,
        _ => (geo.margin_left, geo.page_w - geo.margin_right),
    };
    let x = match img.h_align.as_deref() {
        Some("center") => left + (right - left - img.width) / 2.0,
        Some("right") | Some("outside") => right - img.width,
        Some(_) => left,
        None => left + img.h_offset,
    };
    let (top, bottom) = match img.v_relative.as_str() {
        "page" => (0.0, geo.page_h),
        "topMargin" => (0.0, geo.frame_top),
        "bottomMargin" => (geo.frame_bottom, geo.page_h),
        "paragraph" | "line" => (para_top, para_top),
        _ => (geo.frame_top, geo.frame_bottom),
    };
    let y = match img.v_align.as_deref() {
        Some("center") => top + (bottom - top - img.height) / 2.0,
        Some("bottom") | Some("outside") => bottom - img.height,
        Some(_) => top,
        None => top + img.v_offset,
    };
    (x, y)
}

/// `body`: the picture's paragraph and index among its pictures
fn image_command(
    img: &ImageRef,
    data_url: &str,
    x: f64,
    y: f64,
    body: Option<(usize, usize)>,
) -> RenderCommand {
    RenderCommand::Image {
        data_url: data_url.to_string(),
        x,
        y,
        width: img.width,
        height: img.height,
        is_background: img.behind_text,
        opacity: 1.0,
        paragraph_index: body.map(|(p, _)| p),
        image_index: body.map(|(_, i)| i),
        anchored: img.anchored,
    }
}

/// Render commands for one line of a paragraph whose line box starts at `top`
fn push_line_items(items: &mut Vec<RenderCommand>, b: &ParagraphBox, idx: usize, top: f64) {
    let lb = &b.lines[idx];
    let baseline_y = top + lb.baseline;
    // Empty lines are emitted too, so the caret can be placed on them
    {
        items.push(RenderCommand::Text {
            text: lb.line.text.clone(),
            x: lb.line.x,
            y: baseline_y,
            width: lb.line.width,
            height: lb.height,
            font_size: b.font_size,
            font_family: b.font_family.clone(),
            font_weight: b.font_weight.to_string(),
            font_style: b.font_style.to_string(),
            color: b.color.clone(),
            align: b.p.align.clone(),
            paragraph_index: b.p.index,
            line_index: idx,
            is_last_line: lb.line.is_last_line,
            max_width: lb.line.max_width,
            runs: lb.line.runs.clone(),
            line: Some(LineRange {
                start: lb.line.start,
                end: lb.line.end,
                top,
                space_extra: lb.line.space_extra,
                left: lb.line.box_left,
                right: lb.line.box_right,
                text_box: None,
            }),
        });
    }

    // Text removed by tracked deletions: drawn, but outside the caret's lines (`line: None`)
    for d in &lb.line.deleted {
        items.push(RenderCommand::Text {
            text: d.text.clone(),
            x: d.x,
            y: baseline_y,
            width: d.width,
            height: lb.height,
            font_size: d.font_size.unwrap_or(b.font_size),
            font_family: b.font_family.clone(),
            font_weight: if d.bold { "700" } else { "400" }.to_string(),
            font_style: if d.italic { "italic" } else { "normal" }.to_string(),
            color: d.color.clone(),
            align: "left".to_string(),
            paragraph_index: b.p.index,
            line_index: idx,
            is_last_line: false,
            max_width: d.width,
            runs: vec![d.clone()],
            line: None,
        });
    }

    // Change bar in the left margin, as Word marks lines with tracked changes
    let paragraph_changed =
        b.p.format_revision.is_some() || (b.p.mark_revision.is_some() && lb.line.is_last_line);
    if lb.line.changed || paragraph_changed {
        let x = b.left - 10.0;
        items.push(RenderCommand::Line {
            x1: x,
            y1: top,
            x2: x,
            y2: top + lb.height,
            color: "#5F6368".to_string(),
            line_width: 1.25,
        });
    }

    // List number / bullet, drawn in the hanging indent of the first line
    if idx == 0 {
        if let (Some(label), Some(geo)) = (b.p.list_label.as_ref(), b.label.as_ref()) {
            items.push(RenderCommand::Text {
                text: label.text.clone(),
                x: b.left + geo.label_offset + b.label_shift,
                y: baseline_y,
                width: geo.label_width,
                height: lb.height,
                font_size: geo.font_size,
                font_family: b.font_family.clone(),
                font_weight: if label.bold { "700" } else { "400" }.to_string(),
                font_style: if label.italic { "italic" } else { "normal" }.to_string(),
                color: b.color.clone(),
                align: "left".to_string(),
                paragraph_index: b.p.index,
                line_index: 0,
                is_last_line: true,
                max_width: geo.label_width,
                runs: vec![TextRun {
                    text: label.text.clone(),
                    bold: label.bold,
                    italic: label.italic,
                    underline: label.underline,
                    color: label.color.clone(),
                    font_size: Some(geo.font_size),
                    font_family: label.font_family.clone(),
                    width: geo.label_width,
                    x: b.left + geo.label_offset + b.label_shift,
                    start: 0,
                    ..Default::default()
                }],
                line: None,
            });
        }
    }
}

/// Vertical accent bar for the part of the paragraph on the current page
fn draw_left_border(pag: &mut Paginator, b: &ParagraphBox, seg_top: f64) {
    let Some(ref left) = b.p.borders.left else {
        return;
    };
    if pag.cursor_y <= seg_top {
        return;
    }
    let x = (b.left + b.p.indent_left.max(0.0) - 7.0).max(10.0);
    pag.items.push(RenderCommand::Line {
        x1: x,
        y1: seg_top + 1.0,
        x2: x,
        y2: pag.cursor_y - 1.0,
        color: css_color(&left.color, "#334155"),
        line_width: left.sz_px.max(2.5),
    });
}

fn place_table(pag: &mut Paginator, t: &TableBox, flow: &mut FlowState) {
    if !pag.at_top() {
        pag.cursor_y += flow.pending_after;
    }

    /// A vertically merged cell being placed: drawn as one box per page it reaches
    struct OpenMerge<'c, 'a> {
        cell: &'c CellBox<'a>,
        row: usize,
        col: usize,
        last_row: usize,
        top: f64,
        content_drawn: bool,
        is_header: bool,
    }
    let mut open: Vec<OpenMerge> = Vec::new();
    // Header rows (w:tblHeader) at the start of the table repeat at the top of each new page,
    // unless they would fill most of it
    let header_rows = t.rows.iter().take_while(|r| r.is_header).count();
    let header_height: f64 = t.rows[..header_rows].iter().map(|r| r.height).sum();
    let repeat_header =
        header_rows > 0 && header_rows < t.rows.len() && header_height <= pag.capacity() / 2.0;

    for (row_idx, row) in t.rows.iter().enumerate() {
        // Rows are not split across pages, and a merged block stays on one page when it fits
        let block_height = row
            .cells
            .iter()
            .filter_map(|c| match c.merge {
                CellMerge::Start(span) => Some(
                    t.rows[row_idx..(row_idx + span).min(t.rows.len())]
                        .iter()
                        .map(|r| r.height)
                        .sum::<f64>(),
                ),
                _ => None,
            })
            .fold(row.height, f64::max);
        let need = if block_height <= pag.capacity() {
            block_height
        } else {
            row.height
        };
        if need > pag.remaining() && !pag.at_top() {
            for m in open.iter_mut() {
                draw_cell(
                    pag,
                    t.tbl,
                    m.cell,
                    m.row,
                    m.col,
                    m.top,
                    pag.cursor_y - m.top,
                    m.is_header,
                    !m.content_drawn,
                );
                m.content_drawn = true;
            }
            pag.new_page();
            if repeat_header && row_idx >= header_rows {
                repeat_header_rows(pag, t, header_rows);
            }
            for m in open.iter_mut() {
                m.top = pag.cursor_y;
            }
        }
        // A row that would run into a floating picture moves below it
        if let (Some(first), Some(last)) = (row.cells.first(), row.cells.last()) {
            let (left, right) = (first.x, last.x + last.width);
            for _ in 0..8 {
                let y = pag.cursor_y;
                let below = pag
                    .exclusions
                    .iter()
                    .filter(|e| {
                        e.x_range(y, y + row.height)
                            .is_some_and(|(l, r)| l < right && r > left)
                    })
                    .map(|e| e.bottom)
                    .fold(f64::NEG_INFINITY, f64::max);
                if !below.is_finite() || below <= y {
                    break;
                }
                pag.cursor_y = below;
            }
            if row.height > pag.remaining() && !pag.at_top() {
                for m in open.iter_mut() {
                    draw_cell(
                        pag,
                        t.tbl,
                        m.cell,
                        m.row,
                        m.col,
                        m.top,
                        pag.cursor_y - m.top,
                        m.is_header,
                        !m.content_drawn,
                    );
                    m.content_drawn = true;
                }
                pag.new_page();
                if repeat_header && row_idx >= header_rows {
                    repeat_header_rows(pag, t, header_rows);
                }
                for m in open.iter_mut() {
                    m.top = pag.cursor_y;
                }
            }
        }
        let top = pag.cursor_y;
        for (col_idx, cell) in row.cells.iter().enumerate() {
            match cell.merge {
                CellMerge::None => draw_cell(
                    pag,
                    t.tbl,
                    cell,
                    row_idx,
                    col_idx,
                    top,
                    row.height,
                    row.is_header,
                    true,
                ),
                CellMerge::Start(span) => open.push(OpenMerge {
                    cell,
                    row: row_idx,
                    col: col_idx,
                    last_row: row_idx + span - 1,
                    top,
                    content_drawn: false,
                    is_header: row.is_header,
                }),
                CellMerge::Covered => {}
            }
        }
        pag.cursor_y += row.height;
        let (done, rest): (Vec<_>, Vec<_>) = open.into_iter().partition(|m| m.last_row <= row_idx);
        open = rest;
        for m in done {
            draw_cell(
                pag,
                t.tbl,
                m.cell,
                m.row,
                m.col,
                m.top,
                pag.cursor_y - m.top,
                m.is_header,
                !m.content_drawn,
            );
        }
    }
    // A merge running past the last row (malformed table) still gets drawn
    for m in open {
        draw_cell(
            pag,
            t.tbl,
            m.cell,
            m.row,
            m.col,
            m.top,
            pag.cursor_y - m.top,
            m.is_header,
            !m.content_drawn,
        );
    }

    flow.pending_after = 0.0;
    flow.prev_style = None;
    flow.prev_contextual = false;
}

/// Draws the table's first `count` rows again at the top of a new page. The copies are not
/// caret targets: their text belongs to the rows on the first page.
fn repeat_header_rows(pag: &mut Paginator, t: &TableBox, count: usize) {
    let start = pag.items.len();
    for (row_idx, row) in t.rows[..count].iter().enumerate() {
        let top = pag.cursor_y;
        for (col_idx, cell) in row.cells.iter().enumerate() {
            let height = match cell.merge {
                CellMerge::Covered => continue,
                CellMerge::Start(span) => t.rows[row_idx..(row_idx + span).min(count)]
                    .iter()
                    .map(|r| r.height)
                    .sum(),
                CellMerge::None => row.height,
            };
            draw_cell(pag, t.tbl, cell, row_idx, col_idx, top, height, true, true);
        }
        pag.cursor_y += row.height;
    }
    for cmd in pag.items[start..].iter_mut() {
        if let RenderCommand::Text { line, .. } = cmd {
            *line = None;
        }
    }
}

/// Background, borders and (with `content`) the paragraphs of a cell box `height` px tall
#[allow(clippy::too_many_arguments)]
fn draw_cell(
    pag: &mut Paginator,
    tbl: &TableInfo,
    cell: &CellBox,
    row_idx: usize,
    col_idx: usize,
    top: f64,
    height: f64,
    is_header: bool,
    content: bool,
) {
    pag.items.push(RenderCommand::TableCell {
        table_index: tbl.index,
        row: row_idx,
        col: col_idx,
        x: cell.x,
        y: top,
        width: cell.width,
        height,
        text: String::new(),
        lines: Vec::new(),
        is_header,
        bg_color: cell.cell.bg_color.clone(),
        color: cell.cell.color.clone(),
        font_size: cell.cell.font_size * PX_PER_PT,
        font_family: cell.cell.font_family.clone(),
        font_weight: if cell.cell.bold { "700" } else { "400" }.to_string(),
        align: cell.cell.align.clone(),
        border_color: cell.cell.border_color.clone(),
        borders: cell.borders.clone(),
    });
    if !content {
        return;
    }

    let pad_top = cell
        .cell
        .margins
        .as_ref()
        .and_then(|m| m.top)
        .unwrap_or(tbl.cell_margins.top.unwrap_or(CELL_PAD_Y));
    let pad_bottom = cell
        .cell
        .margins
        .as_ref()
        .and_then(|m| m.bottom)
        .unwrap_or(tbl.cell_margins.bottom.unwrap_or(CELL_PAD_Y));
    let text_content_h = cell
        .paragraphs
        .iter()
        .map(|b| b.space_before + b.lines_height() + b.space_after)
        .sum::<f64>();
    let extra_v = (height - text_content_h - pad_top - pad_bottom).max(0.0);
    let v_offset = match cell.cell.valign.as_deref() {
        Some("center") => extra_v / 2.0,
        Some("bottom") => extra_v,
        _ => 0.0,
    };

    let mut y = top + pad_top + v_offset;
    for b in &cell.paragraphs {
        y += b.space_before;
        place_floating_images(pag, b, y, false);
        for idx in 0..b.lines.len() {
            y += b.lines[idx].gap_before;
            push_line_items(&mut pag.items, b, idx, y);
            push_inline_images(pag, b, idx, y);
            y += b.lines[idx].advance;
        }
        y += b.space_after;
    }
}

#[derive(Debug, Clone)]
struct LayoutLine {
    pub text: String,
    pub x: f64,
    pub width: f64,
    pub max_width: f64,
    pub is_last_line: bool,
    /// A manual page break ends this line
    pub page_break_after: bool,
    /// Character range of the paragraph text covered by this line. For wrapped lines `end` is
    /// where the next line starts (trailing spaces belong to this line but are not drawn)
    pub start: usize,
    pub end: usize,
    /// Extra px added to every space when the line is justified
    pub space_extra: f64,
    /// Horizontal bounds of the line box
    pub box_left: f64,
    pub box_right: f64,
    pub runs: Vec<TextRun>,
    /// Pictures in line with the text drawn on this line
    pub images: Vec<LineImage>,
    /// Text removed by tracked deletions on this line, placed where it was
    pub deleted: Vec<TextRun>,
    /// The line holds a tracked change (Word marks it with a bar in the margin)
    pub changed: bool,
}

/// An inline picture placed on a line: index in the paragraph's pictures and its box
#[derive(Debug, Clone)]
struct LineImage {
    index: usize,
    x: f64,
    height: f64,
}

#[derive(Clone, Debug)]
enum SegmentKind {
    Newline,
    PageBreak,
    Tab,
    Space(String),
    Text(String),
}

#[derive(Clone, Debug)]
struct LayoutSegment {
    kind: SegmentKind,
    /// Character offset of the segment in the paragraph text
    start: usize,
    bold: bool,
    italic: bool,
    underline: bool,
    color: String,
    font_size: f64,
    font_family: Option<String>,
    /// Target of the `w:hyperlink` this segment is inside, if any
    href: Option<String>,
    strike: bool,
    highlight: Option<String>,
    baseline_shift: f64,
    /// Part of a tracked change
    revised: bool,
}

enum AtomicUnit {
    Newline(usize),
    PageBreak(usize),
    Tab(usize),
    Spaces(Vec<LayoutSegment>),
    Word(Vec<LayoutSegment>),
    /// Inline picture (index in the paragraph's pictures)
    Image(usize),
    /// Text a tracked deletion removed: takes room on the line but no characters
    Deleted(LayoutSegment),
}

/// Size of superscript and subscript text relative to the run's size
const SCRIPT_SCALE: f64 = 2.0 / 3.0;

/// Colors of tracked changes, one per author in the order they appear in the document (as
/// Word does): the first eight authors always get clearly different colors
const REVISION_PALETTE: [&str; 8] = [
    "#C62828", "#1565C0", "#2E7D32", "#6A1B9A", "#E65100", "#00838F", "#5D4037", "#AD1457",
];

thread_local! {
    /// Authors seen in this page (thread), in order of appearance; it only grows
    static REVISION_AUTHORS: std::cell::RefCell<Vec<String>> =
        const { std::cell::RefCell::new(Vec::new()) };
}

/// Color of an author's tracked changes in the layout being computed
pub fn revision_color(author: &str) -> &'static str {
    let place = REVISION_AUTHORS.with(|a| a.borrow().iter().position(|x| x == author));
    let index = place.unwrap_or_else(|| {
        // An author the document does not list (a layout built by hand): a stable color
        author.bytes().fold(0usize, |h, b| {
            h.wrapping_mul(31).wrapping_add(usize::from(b))
        })
    });
    REVISION_PALETTE[index % REVISION_PALETTE.len()]
}

/// Authors of the tracked changes in `elements` and then in the headers and footers, in the
/// order they appear
fn revision_authors(elements: &[DocumentElement], hf: &HeaderFooterInfo) -> Vec<String> {
    let mut authors: Vec<String> = Vec::new();
    let mut add = |a: &str| {
        if !authors.iter().any(|x| x == a) {
            authors.push(a.to_string());
        }
    };
    fn visit(p: &ParagraphInfo, add: &mut dyn FnMut(&str)) {
        let mut deleted = p.deleted.iter().peekable();
        let mut offset = 0;
        for r in &p.runs {
            while let Some(d) = deleted.next_if(|d| d.offset <= offset) {
                add(&d.revision.author);
            }
            if let Some(rev) = r.revision.as_ref().or(r.format_revision.as_ref()) {
                add(&rev.author);
            }
            offset += r.text.chars().count();
        }
        deleted.for_each(|d| add(&d.revision.author));
        for img in &p.images {
            if let Some(tb) = &img.text_box {
                tb.paragraphs.iter().for_each(|inner| visit(inner, add));
            }
        }
    }
    let mut walk = |els: &[DocumentElement]| {
        for el in els {
            match el {
                DocumentElement::Paragraph(p) => visit(p, &mut add),
                DocumentElement::Table(t) => t
                    .rich_rows
                    .iter()
                    .flat_map(|row| row.cells.iter())
                    .flat_map(|cell| cell.paragraphs.iter())
                    .for_each(|p| visit(p, &mut add)),
            }
        }
    };
    walk(elements);
    for part in hf.all_parts() {
        walk(part);
    }
    authors
}

/// Removes the tracked changes from what is drawn: inserted text shows as plain text and
/// deleted text disappears, as if every change were accepted
fn strip_revisions(elements: &mut [DocumentElement]) {
    fn strip(p: &mut ParagraphInfo) {
        p.deleted.clear();
        p.mark_revision = None;
        p.format_revision = None;
        for r in p.runs.iter_mut() {
            r.revision = None;
            r.format_revision = None;
        }
        for img in p.images.iter_mut() {
            if let Some(tb) = img.text_box.as_mut() {
                tb.paragraphs.iter_mut().for_each(strip);
            }
        }
    }
    crate::docx_parser::for_each_paragraph_mut(elements, &mut strip);
}

/// Deleted text of a paragraph as layout pieces: one per word with the spaces after it, all
/// at the offset of the deletion, struck through in the author's color
fn deleted_segments(p: &ParagraphInfo, default_fs: f64) -> Vec<LayoutSegment> {
    let mut out = Vec::new();
    for d in &p.deleted {
        let color = revision_color(&d.revision.author).to_string();
        let font_size = d
            .run
            .font_size
            .map(|pt| pt * PX_PER_PT)
            .unwrap_or(default_fs);
        let mut chunk = String::new();
        let mut in_spaces = false;
        let mut push = |text: String| {
            out.push(LayoutSegment {
                kind: SegmentKind::Text(text),
                start: d.offset,
                bold: d.run.bold,
                italic: d.run.italic,
                underline: false,
                color: color.clone(),
                font_size,
                font_family: d.run.font_family.clone(),
                href: None,
                strike: true,
                highlight: None,
                baseline_shift: 0.0,
                revised: true,
            });
        };
        for ch in d.run.text.chars() {
            if !ch.is_whitespace() && in_spaces {
                push(std::mem::take(&mut chunk));
                in_spaces = false;
            }
            in_spaces |= ch.is_whitespace();
            chunk.push(ch);
        }
        if !chunk.is_empty() {
            push(chunk);
        }
    }
    out
}

/// Splits runs into words, spaces and breaks, remembering where each piece starts in the text
fn extract_segments(runs: &[RunInfo], default_color: &str, default_fs: f64) -> Vec<LayoutSegment> {
    let mut segments = Vec::new();
    let mut pos = 0usize;

    for r in runs {
        // Inserted text is underlined in its author's color, as Word's "All Markup" shows it
        let inserted = r.revision.as_ref();
        let color = match inserted {
            Some(rev) => revision_color(&rev.author).to_string(),
            None => css_color(&r.color, default_color),
        };
        // Word draws superscript and subscript at 2/3 of the size, raised by 1/3 of the full
        // size or lowered by about 1/7 (measured on Word's output)
        let full_fs = r.font_size.unwrap_or(default_fs);
        let (fs, shift) = match r.vert_align.as_deref() {
            Some("superscript") => (full_fs * SCRIPT_SCALE, -full_fs / 3.0),
            Some("subscript") => (full_fs * SCRIPT_SCALE, full_fs * 0.14),
            _ => (full_fs, 0.0),
        };
        let seg = |kind: SegmentKind, start: usize| LayoutSegment {
            kind,
            start,
            bold: r.bold,
            italic: r.italic,
            underline: r.underline || inserted.is_some(),
            color: color.clone(),
            font_size: fs,
            font_family: r.font_family.clone(),
            href: r.href.clone(),
            strike: r.strike,
            highlight: r.highlight.clone(),
            baseline_shift: shift,
            revised: inserted.is_some() || r.format_revision.is_some(),
        };
        let mut text = String::new();
        let mut text_start = pos;
        let mut spaces = String::new();
        let mut spaces_start = pos;

        for ch in r.text.chars() {
            let is_newline = ch == '\n' || ch == '\r' || ch == '\u{000b}';
            let is_break = is_newline || ch == PAGE_BREAK || ch == '\t';
            if (is_break || ch.is_whitespace()) && !text.is_empty() {
                segments.push(seg(
                    SegmentKind::Text(std::mem::take(&mut text)),
                    text_start,
                ));
            }
            if (is_break || !ch.is_whitespace()) && !spaces.is_empty() {
                segments.push(seg(
                    SegmentKind::Space(std::mem::take(&mut spaces)),
                    spaces_start,
                ));
            }
            if is_newline {
                segments.push(seg(SegmentKind::Newline, pos));
            } else {
                match ch {
                    PAGE_BREAK => segments.push(seg(SegmentKind::PageBreak, pos)),
                    '\t' => segments.push(seg(SegmentKind::Tab, pos)),
                    c if c.is_whitespace() => {
                        if spaces.is_empty() {
                            spaces_start = pos;
                        }
                        spaces.push(if c == '\u{2028}' || c == '\u{2029}' || c == '\u{00a0}' {
                            ' '
                        } else {
                            c
                        });
                    }
                    c => {
                        if text.is_empty() {
                            text_start = pos;
                        }
                        text.push(c);
                    }
                }
            }
            pos += 1;
        }
        if !text.is_empty() {
            segments.push(seg(SegmentKind::Text(text), text_start));
        }
        if !spaces.is_empty() {
            segments.push(seg(SegmentKind::Space(spaces), spaces_start));
        }
    }

    segments
}

fn group_into_units(segments: Vec<LayoutSegment>) -> Vec<AtomicUnit> {
    let mut units = Vec::new();
    let mut word: Vec<LayoutSegment> = Vec::new();
    let mut spaces: Vec<LayoutSegment> = Vec::new();

    for seg in segments {
        match seg.kind {
            SegmentKind::Newline | SegmentKind::PageBreak | SegmentKind::Tab => {
                if !word.is_empty() {
                    units.push(AtomicUnit::Word(std::mem::take(&mut word)));
                }
                if !spaces.is_empty() {
                    units.push(AtomicUnit::Spaces(std::mem::take(&mut spaces)));
                }
                units.push(match seg.kind {
                    SegmentKind::Newline => AtomicUnit::Newline(seg.start),
                    SegmentKind::PageBreak => AtomicUnit::PageBreak(seg.start),
                    _ => AtomicUnit::Tab(seg.start),
                });
            }
            SegmentKind::Space(_) => {
                if !word.is_empty() {
                    units.push(AtomicUnit::Word(std::mem::take(&mut word)));
                }
                spaces.push(seg);
            }
            SegmentKind::Text(_) => {
                if !spaces.is_empty() {
                    units.push(AtomicUnit::Spaces(std::mem::take(&mut spaces)));
                }
                word.push(seg);
            }
        }
    }
    if !word.is_empty() {
        units.push(AtomicUnit::Word(word));
    }
    if !spaces.is_empty() {
        units.push(AtomicUnit::Spaces(spaces));
    }
    units
}

/// Appends text to the line, growing the last run when it has the same format (runs before
/// `barrier` stay as they are: an inline picture follows them)
fn append_segment_to_runs(
    runs: &mut Vec<TextRun>,
    text: &str,
    seg: &LayoutSegment,
    width: f64,
    barrier: usize,
) {
    let can_grow = runs.len() > barrier;
    if let Some(last) = runs.last_mut().filter(|_| can_grow) {
        if last.bold == seg.bold
            && last.italic == seg.italic
            && last.underline == seg.underline
            && last.color == seg.color
            && last.font_size == Some(seg.font_size)
            && last.font_family == seg.font_family
            && last.href == seg.href
            && last.strike == seg.strike
            && last.highlight == seg.highlight
            && last.baseline_shift == seg.baseline_shift
            && last.revised == seg.revised
            && last.text != "\t"
            && last.start + last.text.chars().count() == seg.start
        {
            last.text.push_str(text);
            last.width += width;
            return;
        }
    }
    runs.push(TextRun {
        text: text.to_string(),
        bold: seg.bold,
        italic: seg.italic,
        underline: seg.underline,
        color: seg.color.clone(),
        font_size: Some(seg.font_size),
        font_family: seg.font_family.clone(),
        width,
        x: 0.0,
        start: seg.start,
        href: seg.href.clone(),
        strike: seg.strike,
        highlight: seg.highlight.clone(),
        baseline_shift: seg.baseline_shift,
        revised: seg.revised,
    });
}

fn seg_width(m: &mut dyn TextMeasurer, seg: &LayoutSegment, text: &str, family_css: &str) -> f64 {
    m.measure(
        text,
        &FontSpec {
            family: seg.font_family.as_deref().unwrap_or(family_css),
            size: seg.font_size,
            bold: seg.bold,
            italic: seg.italic,
        },
    )
}

#[allow(clippy::too_many_arguments, unused_assignments)]
fn layout_paragraph_lines(
    p: &ParagraphInfo,
    font_size: f64,
    default_color: &str,
    family_css: &str,
    margin_left: f64,
    printable_width: f64,
    slots: &[LineSlot],
    m: &mut dyn TextMeasurer,
) -> Vec<LayoutLine> {
    let first_line_indent = list_label_geometry(p, font_size, family_css, m)
        .map(|g| g.text_offset)
        .unwrap_or_else(|| (p.indent_left + p.indent_first_line).max(0.0));
    let slot = |idx: usize| slots.get(idx).copied().unwrap_or_default();
    // A floating picture beside the line moves its edge unless the indent already clears it
    let line_indent = |idx: usize| {
        (if idx == 0 {
            first_line_indent
        } else {
            p.indent_left.max(0.0)
        })
        .max(slot(idx).left)
    };
    let right_indent = |idx: usize| p.indent_right.max(0.0).max(slot(idx).right);
    // Indents never squeeze a line below 60 px, but a narrower column (a thin text box or
    // table cell) keeps its own width so centered and right-aligned text stays inside it
    let min_width = 60.0_f64.min(printable_width).max(1.0);
    let max_width =
        |idx: usize| (printable_width - line_indent(idx) - right_indent(idx)).max(min_width);
    let flush = |mut runs: Vec<TextRun>,
                 images: Vec<(usize, f64, usize)>,
                 deleted: Vec<(f64, usize, TextRun)>,
                 line_w: f64,
                 idx: usize,
                 ends_paragraph_line: bool,
                 page_break_after: bool,
                 range: (usize, usize)| {
        let indent = line_indent(idx);
        let max_w = max_width(idx);
        let x = match p.align.as_str() {
            "center" => margin_left + indent + (max_w - line_w).max(0.0) / 2.0,
            "right" => margin_left + indent + (max_w - line_w).max(0.0),
            _ => margin_left + indent,
        };
        // Justified lines (except the last one) stretch their spaces to fill the line
        let spaces = |r: &TextRun| {
            if r.text == "\t" {
                0
            } else {
                r.text.matches(' ').count()
            }
        };
        let space_count: usize = runs.iter().map(spaces).sum();
        let gap = max_w - line_w;
        let space_extra =
            if p.align == "both" && !ends_paragraph_line && space_count > 0 && gap > 0.0 {
                gap / space_count as f64
            } else {
                0.0
            };
        // Spaces stretched before each run, for the pictures between runs
        let mut stretched = Vec::with_capacity(runs.len() + 1);
        let mut acc = 0.0;
        let mut cur = x;
        for (i, r) in runs.iter_mut().enumerate() {
            cur += images
                .iter()
                .filter(|&&(_, _, before)| before == i)
                .map(|&(k, _, _)| p.images[k].width)
                .sum::<f64>()
                + deleted
                    .iter()
                    .filter(|(_, before, _)| *before == i)
                    .map(|(_, _, d)| d.width)
                    .sum::<f64>();
            stretched.push(acc);
            r.x = cur + acc;
            acc += space_extra * spaces(r) as f64;
            cur += r.width;
        }
        stretched.push(acc);
        let images = images
            .into_iter()
            .map(|(index, rel_x, runs_before)| {
                let img = &p.images[index];
                LineImage {
                    index,
                    x: x + rel_x + stretched[runs_before],
                    height: img.height,
                }
            })
            .collect();
        let changed = !deleted.is_empty() || runs.iter().any(|r| r.revised);
        let deleted = deleted
            .into_iter()
            .map(|(rel_x, runs_before, mut d)| {
                d.x = x + rel_x + stretched[runs_before];
                d
            })
            .collect();
        LayoutLine {
            deleted,
            changed,
            text: runs.iter().map(|r| r.text.as_str()).collect(),
            x,
            width: line_w,
            max_width: max_w,
            is_last_line: ends_paragraph_line,
            page_break_after,
            start: range.0,
            end: range.1,
            space_extra,
            box_left: margin_left + indent,
            box_right: margin_left + indent + max_w,
            runs,
            images,
        }
    };

    // Pictures in line with the text, by their position in it
    let mut inline: Vec<(usize, usize)> = p
        .images
        .iter()
        .enumerate()
        .filter(|(_, img)| !img.anchored)
        .map(|(k, img)| (img.offset, k))
        .collect();
    inline.sort();

    let total_chars = p.text.chars().count();
    if p.text.trim().is_empty() && p.runs.is_empty() && inline.is_empty() && p.deleted.is_empty() {
        return vec![flush(
            Vec::new(),
            Vec::new(),
            Vec::new(),
            0.0,
            0,
            true,
            false,
            (0, total_chars),
        )];
    }

    // Raw runs with font sizes scaled to px
    let source_runs: Vec<RunInfo> = if !p.runs.is_empty() {
        p.runs
            .iter()
            .map(|r| RunInfo {
                font_size: r.font_size.map(|pt| pt * PX_PER_PT),
                ..r.clone()
            })
            .collect()
    } else {
        vec![RunInfo {
            text: p.text.clone(),
            bold: p.bold,
            italic: p.italic,
            underline: false,
            color: if !p.color.is_empty() {
                p.color.clone()
            } else {
                default_color.to_string()
            },
            font_size: p.font_size.map(|pt| pt * PX_PER_PT),
            font_family: p.font_family.clone(),
            ..Default::default()
        }]
    };
    let total_chars = source_runs
        .iter()
        .map(|r| r.text.chars().count())
        .sum::<usize>();

    let units = with_deleted(
        with_inline_images(
            group_into_units(extract_segments(&source_runs, default_color, font_size)),
            &inline,
        ),
        deleted_segments(p, font_size),
    );

    let mut lines = Vec::new();
    let mut runs: Vec<TextRun> = Vec::new();
    // Pictures on the current line: (index in p.images, x from the line start, runs before it)
    let mut line_images: Vec<(usize, f64, usize)> = Vec::new();
    // Deleted text on the current line: (x from the line start, runs before it, the text)
    let mut line_deleted: Vec<(f64, usize, TextRun)> = Vec::new();
    // Runs before this count may not grow: a picture sits after them
    let mut barrier = 0usize;
    let mut line_w = 0.0;
    let mut line_start = 0usize;
    let mut pending_spaces: Vec<LayoutSegment> = Vec::new();
    // Spaces are only swallowed at automatic line wraps, not after manual breaks
    let mut just_wrapped = false;
    let mut ended_with_break = false;
    let mut idx = 0;

    macro_rules! new_line {
        ($ends:expr, $page_break:expr, $end:expr) => {{
            lines.push(flush(
                std::mem::take(&mut runs),
                std::mem::take(&mut line_images),
                std::mem::take(&mut line_deleted),
                line_w,
                idx,
                $ends,
                $page_break,
                (line_start, $end),
            ));
            line_w = 0.0;
            barrier = 0;
            idx += 1;
        }};
    }

    for unit in units {
        ended_with_break = false;
        let has_content = !runs.is_empty() || !line_images.is_empty() || !line_deleted.is_empty();
        match unit {
            AtomicUnit::Newline(at) | AtomicUnit::PageBreak(at) => {
                let page_break = matches!(unit, AtomicUnit::PageBreak(_));
                // Spaces before a manual break stay on the line
                for sp in pending_spaces.drain(..) {
                    if let SegmentKind::Space(ref s) = sp.kind {
                        if has_content || !just_wrapped {
                            let w = seg_width(m, &sp, s, family_css);
                            append_segment_to_runs(&mut runs, s, &sp, w, barrier);
                            line_w += w;
                        }
                    }
                }
                new_line!(true, page_break, at);
                line_start = at + 1;
                just_wrapped = false;
                ended_with_break = true;
            }
            AtomicUnit::Tab(at) => {
                // Default tab stops every 0.5in, measured from the left margin
                const DEFAULT_TAB: f64 = 48.0;
                for sp in pending_spaces.drain(..) {
                    if let SegmentKind::Space(ref s) = sp.kind {
                        if has_content || !just_wrapped {
                            let w = seg_width(m, &sp, s, family_css);
                            append_segment_to_runs(&mut runs, s, &sp, w, barrier);
                            line_w += w;
                        }
                    }
                }
                let advance = |indent: f64, w: f64| {
                    let pos = indent + w;
                    (((pos / DEFAULT_TAB).floor() + 1.0) * DEFAULT_TAB - pos).max(1.0)
                };
                let mut tab_w = advance(line_indent(idx), line_w);
                if line_w + tab_w > max_width(idx) && has_content {
                    new_line!(false, false, at);
                    line_start = at;
                    tab_w = advance(line_indent(idx), 0.0);
                }
                runs.push(TextRun {
                    text: "\t".to_string(),
                    bold: false,
                    italic: false,
                    underline: false,
                    color: default_color.to_string(),
                    font_size: Some(font_size),
                    font_family: None,
                    width: tab_w,
                    x: 0.0,
                    start: at,
                    ..Default::default()
                });
                line_w += tab_w;
                just_wrapped = false;
            }
            AtomicUnit::Spaces(spaces) => pending_spaces = spaces,
            AtomicUnit::Image(k) => {
                // A picture in line with the text breaks lines like a word without characters
                let img = &p.images[k];
                let at = img.offset.min(total_chars);
                let spaces: Vec<(String, LayoutSegment, f64)> = if has_content || !just_wrapped {
                    pending_spaces
                        .drain(..)
                        .filter_map(|sp| match sp.kind {
                            SegmentKind::Space(ref s) => {
                                let w = seg_width(m, &sp, s, family_css);
                                Some((s.clone(), sp, w))
                            }
                            _ => None,
                        })
                        .collect()
                } else {
                    Vec::new()
                };
                pending_spaces.clear();
                let spaces_w: f64 = spaces.iter().map(|(_, _, w)| w).sum();
                if line_w + spaces_w + img.width > max_width(idx) && has_content {
                    new_line!(false, false, at);
                    line_start = at;
                } else {
                    for (s, seg, w) in &spaces {
                        append_segment_to_runs(&mut runs, s, seg, *w, barrier);
                        line_w += w;
                    }
                }
                line_images.push((k, line_w, runs.len()));
                line_w += img.width;
                barrier = runs.len();
                just_wrapped = false;
            }
            AtomicUnit::Deleted(seg) => {
                // Deleted text breaks lines like a word, but has no characters of its own
                let SegmentKind::Text(ref text) = seg.kind else {
                    continue;
                };
                let at = seg.start.min(total_chars);
                let spaces: Vec<(String, LayoutSegment, f64)> = if has_content || !just_wrapped {
                    pending_spaces
                        .drain(..)
                        .filter_map(|sp| match sp.kind {
                            SegmentKind::Space(ref s) => {
                                let w = seg_width(m, &sp, s, family_css);
                                Some((s.clone(), sp, w))
                            }
                            _ => None,
                        })
                        .collect()
                } else {
                    Vec::new()
                };
                pending_spaces.clear();
                let spaces_w: f64 = spaces.iter().map(|(_, _, w)| w).sum();
                let w = seg_width(m, &seg, text, family_css);
                if line_w + spaces_w + w > max_width(idx) && has_content {
                    new_line!(false, false, at);
                    line_start = at;
                } else {
                    for (s, sp, sw) in &spaces {
                        append_segment_to_runs(&mut runs, s, sp, *sw, barrier);
                        line_w += sw;
                    }
                }
                line_deleted.push((
                    line_w,
                    runs.len(),
                    TextRun {
                        text: text.clone(),
                        bold: seg.bold,
                        italic: seg.italic,
                        color: seg.color.clone(),
                        font_size: Some(seg.font_size),
                        font_family: seg.font_family.clone(),
                        width: w,
                        start: at,
                        strike: true,
                        revised: true,
                        ..Default::default()
                    },
                ));
                line_w += w;
                barrier = runs.len();
                just_wrapped = false;
            }
            AtomicUnit::Word(word_segs) => {
                let word_start = word_segs.first().map_or(line_start, |s| s.start);
                let pieces: Vec<(String, LayoutSegment, f64)> = word_segs
                    .into_iter()
                    .filter_map(|seg| match seg.kind {
                        SegmentKind::Text(ref t) => {
                            let w = seg_width(m, &seg, t, family_css);
                            Some((t.clone(), seg, w))
                        }
                        _ => None,
                    })
                    .collect();
                let word_w: f64 = pieces.iter().map(|(_, _, w)| w).sum();
                let keep_spaces = has_content || !just_wrapped;
                let spaces: Vec<(String, LayoutSegment, f64)> = if keep_spaces {
                    pending_spaces
                        .drain(..)
                        .filter_map(|sp| match sp.kind {
                            SegmentKind::Space(ref s) => {
                                let w = seg_width(m, &sp, s, family_css);
                                Some((s.clone(), sp, w))
                            }
                            _ => None,
                        })
                        .collect()
                } else {
                    Vec::new()
                };
                pending_spaces.clear();
                let spaces_w: f64 = spaces.iter().map(|(_, _, w)| w).sum();

                if line_w + spaces_w + word_w > max_width(idx) && has_content {
                    new_line!(false, false, word_start);
                    line_start = word_start;
                } else {
                    for (s, seg, w) in &spaces {
                        append_segment_to_runs(&mut runs, s, seg, *w, barrier);
                        line_w += w;
                    }
                }
                if word_w <= max_width(idx) {
                    for (t, seg, w) in &pieces {
                        append_segment_to_runs(&mut runs, t, seg, *w, barrier);
                        line_w += w;
                    }
                } else {
                    // A word wider than the whole line (a long placeholder in a narrow table
                    // column, a URL) breaks between characters, as Word does
                    for (t, seg, _) in &pieces {
                        for (i, ch) in t.chars().enumerate() {
                            let offset = seg.start + i;
                            let text = ch.to_string();
                            let w = seg_width(m, seg, &text, family_css);
                            if line_w + w > max_width(idx)
                                && (!runs.is_empty()
                                    || !line_images.is_empty()
                                    || !line_deleted.is_empty())
                            {
                                new_line!(false, false, offset);
                                line_start = offset;
                            }
                            let piece = LayoutSegment {
                                start: offset,
                                ..seg.clone()
                            };
                            append_segment_to_runs(&mut runs, &text, &piece, w, barrier);
                            line_w += w;
                        }
                    }
                }
                just_wrapped = false;
            }
        }
        if let Some(last) = lines.last() {
            if !last.is_last_line
                && runs.is_empty()
                && line_images.is_empty()
                && line_deleted.is_empty()
            {
                just_wrapped = true;
            }
        }
    }

    // Trailing spaces stay on the last line (they are visible to the caret)
    let has_content = !runs.is_empty() || !line_images.is_empty() || !line_deleted.is_empty();
    for sp in pending_spaces.drain(..) {
        if let SegmentKind::Space(ref s) = sp.kind {
            if has_content || !just_wrapped {
                let w = seg_width(m, &sp, s, family_css);
                append_segment_to_runs(&mut runs, s, &sp, w, barrier);
                line_w += w;
            }
        }
    }
    if !runs.is_empty()
        || !line_images.is_empty()
        || !line_deleted.is_empty()
        || ended_with_break
        || lines.is_empty()
    {
        // A paragraph ending in a manual break still shows an (empty) last line
        lines.push(flush(
            runs,
            line_images,
            line_deleted,
            line_w,
            idx,
            true,
            false,
            (line_start, total_chars),
        ));
    }
    lines
}

/// Character offset where a unit starts
fn unit_start(unit: &AtomicUnit) -> usize {
    match unit {
        AtomicUnit::Newline(at) | AtomicUnit::PageBreak(at) | AtomicUnit::Tab(at) => *at,
        AtomicUnit::Spaces(segs) | AtomicUnit::Word(segs) => segs.first().map_or(0, |s| s.start),
        AtomicUnit::Image(_) => 0,
        AtomicUnit::Deleted(seg) => seg.start,
    }
}

/// Puts each piece of deleted text at its offset. A deletion inside a word splits the word
/// there, so "Hel[lo]p" shows the struck-through "lo" between "Hel" and "p".
fn with_deleted(units: Vec<AtomicUnit>, mut deleted: Vec<LayoutSegment>) -> Vec<AtomicUnit> {
    if deleted.is_empty() {
        return units;
    }
    // Stable: pieces at the same offset keep the document order
    deleted.sort_by_key(|d| d.start);
    let mut next = deleted.into_iter().peekable();
    let mut out = Vec::with_capacity(units.len());
    for unit in units {
        let AtomicUnit::Word(segs) = unit else {
            let start = unit_start(&unit);
            while let Some(d) = next.next_if(|d| d.start <= start) {
                out.push(AtomicUnit::Deleted(d));
            }
            out.push(unit);
            continue;
        };
        let mut part: Vec<LayoutSegment> = Vec::new();
        for mut seg in segs {
            loop {
                while let Some(d) = next.next_if(|d| d.start <= seg.start) {
                    if !part.is_empty() {
                        out.push(AtomicUnit::Word(std::mem::take(&mut part)));
                    }
                    out.push(AtomicUnit::Deleted(d));
                }
                let len = match &seg.kind {
                    SegmentKind::Text(t) => t.chars().count(),
                    _ => 0,
                };
                match next.peek() {
                    // A deletion inside this piece of text: split it there
                    Some(d) if d.start < seg.start + len => {
                        let cut = d.start - seg.start;
                        let SegmentKind::Text(t) = &seg.kind else {
                            unreachable!()
                        };
                        let head: String = t.chars().take(cut).collect();
                        let tail: String = t.chars().skip(cut).collect();
                        part.push(LayoutSegment {
                            kind: SegmentKind::Text(head),
                            ..seg.clone()
                        });
                        seg = LayoutSegment {
                            kind: SegmentKind::Text(tail),
                            start: seg.start + cut,
                            ..seg
                        };
                    }
                    _ => {
                        part.push(seg);
                        break;
                    }
                }
            }
        }
        if !part.is_empty() {
            out.push(AtomicUnit::Word(part));
        }
    }
    out.extend(next.map(AtomicUnit::Deleted));
    out
}

/// Puts each inline picture `(offset, index)` before the first unit starting at or after its
/// offset (a picture inside a word goes after the word)
fn with_inline_images(units: Vec<AtomicUnit>, images: &[(usize, usize)]) -> Vec<AtomicUnit> {
    if images.is_empty() {
        return units;
    }
    let mut out = Vec::with_capacity(units.len() + images.len());
    let mut next = images.iter().peekable();
    for unit in units {
        let start = unit_start(&unit);
        while let Some(&&(offset, k)) = next.peek() {
            if offset > start {
                break;
            }
            out.push(AtomicUnit::Image(k));
            next.next();
        }
        out.push(unit);
    }
    out.extend(next.map(|&(_, k)| AtomicUnit::Image(k)));
    out
}

fn add_watermark_command(
    items: &mut Vec<RenderCommand>,
    text: &str,
    opacity: f64,
    page_w: f64,
    page_h: f64,
) {
    items.insert(
        0,
        RenderCommand::Watermark {
            text: text.to_string(),
            x: page_w / 2.0,
            y: page_h / 2.0,
            opacity: if opacity <= 0.0 { 0.2 } else { opacity },
            font_size: (page_w * 0.09).clamp(48.0, 84.0),
            color: "#64748B".to_string(),
            rotation_deg: -30.0,
        },
    );
}

/// CSS font stack for a Word font, with metric-compatible web fallbacks
fn css_font_stack(family: &str) -> String {
    let f = family.to_lowercase();
    if f.contains("consolas") || f.contains("courier") || f.contains("monospace") {
        "Consolas, Cousine, 'JetBrains Mono', monospace".to_string()
    } else if f.contains("calibri") {
        "Calibri, Carlito, 'Segoe UI', Inter, sans-serif".to_string()
    } else if f.contains("cambria") {
        "Caladea, Cambria, Georgia, serif".to_string()
    } else if f.contains("times") {
        "Tinos, 'Times New Roman', Georgia, serif".to_string()
    } else if f.contains("arial") || f.contains("helvetica") {
        "Arimo, Arial, Helvetica, sans-serif".to_string()
    } else if f.contains("aptos") {
        "Aptos, Calibri, Carlito, 'Segoe UI', sans-serif".to_string()
    } else if f.contains("sans")
        || f.contains("gothic")
        || f.contains("tahoma")
        || f.contains("verdana")
        || f.contains("segoe")
        || f.contains("roboto")
    {
        format!(
            "'{}', Carlito, Arimo, 'Segoe UI', Inter, sans-serif",
            family
        )
    } else {
        format!("'{}', Tinos, 'Times New Roman', serif", family)
    }
}

/// Paragraph-level typography (size px, weight, CSS family, color) from the resolved
/// paragraph. Anything still missing gets Word's defaults: Times New Roman 10pt, black.
fn get_paragraph_typography(p: &ParagraphInfo) -> (f64, f64, &'static str, String, String) {
    let family = p
        .font_family
        .as_deref()
        .or_else(|| p.runs.iter().find_map(|r| r.font_family.as_deref()))
        .unwrap_or("Times New Roman");
    let font_size_px = p.font_size.unwrap_or(10.0) * PX_PER_PT;
    let weight = if p.bold { "700" } else { "400" };
    (
        font_size_px,
        font_size_px,
        weight,
        css_font_stack(family),
        css_color(&p.color, "#000000"),
    )
}

/// Where a paragraph's list label goes, relative to the left margin (px)
struct ListLabelGeometry {
    label_offset: f64,
    label_width: f64,
    /// Where the first line's text starts
    text_offset: f64,
    font_size: f64,
}

/// Word places the label at `left - hanging` and tabs to `left`; when the label is wider
/// than the hanging indent the text moves to the next default tab stop (0.5in)
fn list_label_geometry(
    p: &ParagraphInfo,
    paragraph_font_size: f64,
    family_css: &str,
    m: &mut dyn TextMeasurer,
) -> Option<ListLabelGeometry> {
    let label = p.list_label.as_ref()?;
    let font_size = label
        .font_size
        .map(|pt| pt * PX_PER_PT)
        .unwrap_or(paragraph_font_size);
    let label_offset = (p.indent_left + p.indent_first_line).max(0.0);
    let font = FontSpec {
        family: label.font_family.as_deref().unwrap_or(family_css),
        size: font_size,
        bold: label.bold,
        italic: label.italic,
    };
    let label_width = m.measure(&label.text, &font);
    let label_end = label_offset + label_width + font_size * 0.2;
    let text_offset = if label.text.ends_with(' ') {
        label_offset + label_width
    } else if p.indent_first_line < 0.0 && label_end <= p.indent_left {
        p.indent_left
    } else {
        const DEFAULT_TAB: f64 = 48.0;
        (label_end / DEFAULT_TAB).ceil() * DEFAULT_TAB
    };
    Some(ListLabelGeometry {
        label_offset,
        label_width,
        text_offset,
        font_size,
    })
}

/// Estimates text width with proportional font metrics
fn estimate_text_width(text: &str, font_size: f64) -> f64 {
    let avg_char_width = font_size * 0.54;
    text.chars()
        .map(|c| match c {
            'i' | 'l' | 'j' | '!' | '|' | ':' | ';' | '.' | ',' | '\'' => font_size * 0.28,
            'f' | 't' | 'r' | 'I' => font_size * 0.35,
            'm' | 'w' | 'M' | 'W' => font_size * 0.85,
            'A'..='Z' => font_size * 0.65,
            ' ' => font_size * 0.3,
            _ => avg_char_width,
        })
        .sum()
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Arial 12pt: one line is 16px × 1.15 = 18.4px; a default page holds 990px of content
    fn para(index: usize, text: &str) -> ParagraphInfo {
        ParagraphInfo {
            index,
            text: text.to_string(),
            style: "Normal".to_string(),
            align: "left".to_string(),
            font_size: Some(12.0),
            font_family: Some("Arial".to_string()),
            spacing_resolved: true,
            widow_control: true,
            runs: vec![RunInfo {
                text: text.to_string(),
                font_size: Some(12.0),
                font_family: Some("Arial".to_string()),
                ..Default::default()
            }],
            ..Default::default()
        }
    }

    fn lines(index: usize, n: usize) -> ParagraphInfo {
        let text = (0..n)
            .map(|i| format!("l{}", i))
            .collect::<Vec<_>>()
            .join("\n");
        para(index, &text)
    }

    fn layout(paragraphs: Vec<ParagraphInfo>) -> DocumentLayout {
        let elements: Vec<DocumentElement> = paragraphs
            .into_iter()
            .map(DocumentElement::Paragraph)
            .collect();
        LayoutEngine::new().compute_layout(
            &elements,
            "FFFFFF",
            &PageSetup::default(),
            &HeaderFooterInfo::default(),
            None,
            None,
            0.0,
        )
    }

    /// (page number, y, height) of every text line of a paragraph
    fn placed(layout: &DocumentLayout, paragraph: usize) -> Vec<(usize, f64, f64)> {
        layout
            .pages
            .iter()
            .flat_map(|page| {
                page.items.iter().filter_map(move |item| match item {
                    // Body lines only: not list labels or page decorations ("Página 1 de 2")
                    RenderCommand::Text {
                        paragraph_index,
                        y,
                        height,
                        line: Some(_),
                        ..
                    } if *paragraph_index == paragraph => Some((page.page_number, *y, *height)),
                    _ => None,
                })
            })
            .collect()
    }

    fn pages_of(layout: &DocumentLayout, paragraph: usize) -> Vec<usize> {
        placed(layout, paragraph)
            .into_iter()
            .map(|(p, _, _)| p)
            .collect()
    }

    #[test]
    fn test_manual_page_break_moves_following_text() {
        let l = layout(vec![para(
            0,
            &format!("uno{}dos", crate::docx_parser::PAGE_BREAK),
        )]);
        assert_eq!(pages_of(&l, 0), vec![1, 2]);
    }

    #[test]
    fn test_page_break_before_and_section_breaks() {
        let mut second = para(1, "segundo");
        second.page_break_before = true;
        let l = layout(vec![para(0, "primero"), second]);
        assert_eq!((pages_of(&l, 0), pages_of(&l, 1)), (vec![1], vec![2]));

        let mut first = para(0, "fin de sección");
        first.section_break_after = true;
        let l = layout(vec![first, para(1, "nueva sección")]);
        assert_eq!(pages_of(&l, 1), vec![2]);
    }

    #[test]
    fn test_widow_control_moves_two_lines() {
        // 50 lines leave room for 3 more; a 4-line paragraph would leave 1 line alone
        let l = layout(vec![lines(0, 50), lines(1, 4)]);
        assert_eq!(pages_of(&l, 1), vec![1, 1, 2, 2]);

        let mut no_control = lines(1, 4);
        no_control.widow_control = false;
        let l = layout(vec![lines(0, 50), no_control]);
        assert_eq!(pages_of(&l, 1), vec![1, 1, 1, 2]);
    }

    #[test]
    fn test_orphan_control_moves_whole_paragraph() {
        // 52 lines leave room for exactly one more line
        let mut b = lines(1, 4);
        b.widow_control = true;
        let l = layout(vec![lines(0, 52), b]);
        assert_eq!(pages_of(&l, 1), vec![2, 2, 2, 2]);
    }

    #[test]
    fn test_keep_next_moves_heading_with_its_paragraph() {
        // Room for 2 lines: the heading fits, but not with the first lines of its paragraph
        let mut heading = para(1, "Título");
        heading.keep_next = true;
        let l = layout(vec![lines(0, 51), heading.clone(), lines(2, 3)]);
        assert_eq!(pages_of(&l, 1), vec![2]);
        assert_eq!(pages_of(&l, 2), vec![2, 2, 2]);

        heading.keep_next = false;
        let l = layout(vec![lines(0, 51), heading, lines(2, 3)]);
        assert_eq!(pages_of(&l, 1), vec![1]);
    }

    #[test]
    fn test_keep_lines_keeps_paragraph_together() {
        let mut b = lines(1, 5);
        b.keep_lines = true;
        b.widow_control = false;
        let l = layout(vec![lines(0, 50), b]);
        assert_eq!(pages_of(&l, 1), vec![2; 5]);
    }

    #[test]
    fn test_line_spacing_rules() {
        let mut exact = para(0, "exacto");
        exact.line_exact = Some(24.0);
        let mut at_least = para(1, "mínimo");
        at_least.line_at_least = Some(6.0);
        let mut double = para(2, "doble");
        double.line_spacing = Some(2.0);
        let l = layout(vec![exact, at_least, double]);
        let h = |i| placed(&l, i)[0].2;
        assert!(
            (h(0) - 32.0).abs() < 0.01,
            "24pt exact = 32px, got {}",
            h(0)
        );
        assert!(
            (h(1) - 18.4).abs() < 0.01,
            "atLeast below natural keeps natural, got {}",
            h(1)
        );
        assert!(
            (h(2) - 36.8).abs() < 0.01,
            "double = 2 × natural, got {}",
            h(2)
        );
    }

    #[test]
    fn test_spacing_in_points_and_contextual_spacing() {
        let spaced = |i: usize, contextual: bool| {
            let mut p = para(i, "x");
            p.style = "ListParagraph".to_string();
            p.space_before = 6.0;
            p.space_after = 6.0;
            p.contextual_spacing = contextual;
            p
        };
        let gap = |l: &DocumentLayout| placed(l, 1)[0].1 - placed(l, 0)[0].1;

        // 6pt after + 6pt before = 16px between the two lines (18.4px each)
        let l = layout(vec![spaced(0, false), spaced(1, false)]);
        assert!((gap(&l) - (18.4 + 16.0)).abs() < 0.01, "got {}", gap(&l));

        let l = layout(vec![spaced(0, true), spaced(1, true)]);
        assert!(
            (gap(&l) - 18.4).abs() < 0.01,
            "same-style contextual spacing collapses, got {}",
            gap(&l)
        );
    }

    #[test]
    fn test_custom_measurer_drives_line_breaks() {
        struct Wide;
        impl TextMeasurer for Wide {
            fn measure(&mut self, text: &str, _font: &FontSpec) -> f64 {
                text.chars().count() as f64 * 100.0
            }
        }
        let p = para(0, "aaa bbb ccc");
        let elements = vec![DocumentElement::Paragraph(p)];
        let l = LayoutEngine::new().compute_layout_with(
            &elements,
            "FFFFFF",
            &PageSetup::default(),
            &HeaderFooterInfo::default(),
            None,
            None,
            0.0,
            &mut Wide,
        );
        // Each 3-letter word is 300px wide and the line holds 670px: one word per line... plus a space
        assert_eq!(placed(&l, 0).len(), 3);
    }

    fn picture(behind: bool) -> ImageRef {
        ImageRef {
            rel_id: "rId7".into(),
            width: 300.0,
            height: 200.0,
            anchored: true,
            behind_text: behind,
            h_relative: "page".into(),
            h_offset: 10.0,
            v_relative: "paragraph".into(),
            v_offset: -20.0,
            ..Default::default()
        }
    }

    fn images_per_page(l: &DocumentLayout) -> Vec<Vec<(f64, f64, bool, usize)>> {
        l.pages
            .iter()
            .map(|page| {
                page.items
                    .iter()
                    .enumerate()
                    .filter_map(|(i, item)| match item {
                        RenderCommand::Image {
                            x,
                            y,
                            is_background,
                            ..
                        } => Some((*x, *y, *is_background, i)),
                        _ => None,
                    })
                    .collect()
            })
            .collect()
    }

    #[test]
    fn test_anchored_picture_only_on_its_page() {
        // The picture is anchored in paragraph 1, which sits on page 2 of 3
        let mut anchor = para(1, "con imagen");
        anchor.images = vec![picture(true)];
        let elements: Vec<DocumentElement> = vec![lines(0, 60), anchor, lines(2, 60)]
            .into_iter()
            .map(DocumentElement::Paragraph)
            .collect();
        let images =
            HashMap::from([("rId7".to_string(), "data:image/png;base64,AAAA".to_string())]);
        let l = LayoutEngine::new().with_images(images).compute_layout(
            &elements,
            "FFFFFF",
            &PageSetup::default(),
            &HeaderFooterInfo::default(),
            None,
            None,
            0.0,
        );
        let per_page = images_per_page(&l);
        assert_eq!(
            per_page.iter().map(|p| p.len()).collect::<Vec<_>>(),
            vec![0, 1, 0],
            "one page only"
        );

        // Positioned from the page edge and the paragraph's top, and drawn before the text
        let (x, y, behind, index) = per_page[1][0];
        let para_top = l.pages[1]
            .items
            .iter()
            .find_map(|item| match item {
                RenderCommand::Text {
                    paragraph_index: 1,
                    line: Some(range),
                    ..
                } => Some(range.top),
                _ => None,
            })
            .unwrap();
        assert_eq!(x, 10.0, "10px from the page edge");
        assert!(
            (y - (para_top - 20.0)).abs() < 1e-9,
            "20px above its paragraph"
        );
        assert!(behind);
        assert_eq!(index, 0, "behind the text: first thing drawn on the page");
    }

    #[test]
    fn test_header_pictures_repeat_on_every_page_at_their_position() {
        use crate::docx_parser::PlacedImage;
        let header = HeaderFooterInfo {
            has_header: true,
            header_images: vec![PlacedImage {
                image: picture(false),
                data_url: "data:image/png;base64,AAAA".into(),
            }],
            ..Default::default()
        };
        let elements: Vec<DocumentElement> = vec![lines(0, 120)]
            .into_iter()
            .map(DocumentElement::Paragraph)
            .collect();
        let l = LayoutEngine::new().compute_layout(
            &elements,
            "FFFFFF",
            &PageSetup::default(),
            &header,
            None,
            None,
            0.0,
        );
        let per_page = images_per_page(&l);
        assert!(per_page.len() >= 3);
        let setup = PageSetup::default();
        for page in per_page {
            assert_eq!(page.len(), 1);
            let (x, y, behind, _) = page[0];
            assert_eq!((x, y, behind), (10.0, setup.header_margin - 20.0, false));
        }
    }

    #[test]
    fn test_table_row_height_and_valign_and_margins() {
        use crate::docx_parser::{CellMargins, TableCellData, TableInfo, TableRowData};
        let cell = |i: usize, text: &str, valign: Option<&str>, margins: Option<CellMargins>| {
            TableCellData {
                paragraphs: vec![para(i, text)],
                valign: valign.map(str::to_string),
                margins,
                ..Default::default()
            }
        };
        let table = TableInfo {
            index: 0,
            rows: vec![],
            rich_rows: vec![TableRowData {
                cells: vec![
                    cell(1, "Texto fila alta centrado", Some("center"), None),
                    cell(2, "Col 2", None, None),
                ],
                is_header: false,
                height_px: Some(60.0),
                height_rule: Some("atLeast".to_string()),
                ..Default::default()
            }],
            grid_cols: vec![3000.0, 3000.0],
            cell_margins: CellMargins {
                top: Some(2.0),
                left: Some(10.0),
                bottom: Some(2.0),
                right: Some(5.0),
            },
            ..Default::default()
        };
        let elements = vec![DocumentElement::Table(table)];
        let l = LayoutEngine::new().compute_layout(
            &elements,
            "FFFFFF",
            &PageSetup::default(),
            &HeaderFooterInfo::default(),
            None,
            None,
            0.0,
        );
        let items = &l.pages[0].items;

        // Find TableCell command and verify height is 60.0
        let cell_cmd = items
            .iter()
            .find(|it| matches!(it, RenderCommand::TableCell { .. }))
            .unwrap();
        if let RenderCommand::TableCell { height, .. } = cell_cmd {
            assert_eq!(
                *height, 60.0,
                "trHeight must enforce minimum height of 60px"
            );
        }

        // Find Text command in cell 1 and verify it is vertically centered
        let text_cmd = items
            .iter()
            .find(|it| {
                matches!(
                    it,
                    RenderCommand::Text {
                        paragraph_index: 1,
                        ..
                    }
                )
            })
            .unwrap();
        if let RenderCommand::Text { y, .. } = text_cmd {
            // Baseline should be shifted down to center inside 60px height
            assert!(
                *y > 70.0 + 20.0,
                "Vertically centered text baseline must be pushed down, got y={}",
                y
            );
        }
    }

    /// Text lines of a paragraph: (x, top, right edge of the line box, text)
    fn line_boxes(l: &DocumentLayout, paragraph: usize) -> Vec<(f64, f64, f64, String)> {
        l.pages[0]
            .items
            .iter()
            .filter_map(|item| match item {
                RenderCommand::Text {
                    paragraph_index,
                    x,
                    text,
                    line: Some(r),
                    ..
                } if *paragraph_index == paragraph => Some((*x, r.top, r.right, text.clone())),
                _ => None,
            })
            .collect()
    }

    fn layout_with_images(paragraphs: Vec<ParagraphInfo>) -> DocumentLayout {
        let elements: Vec<DocumentElement> = paragraphs
            .into_iter()
            .map(DocumentElement::Paragraph)
            .collect();
        let images =
            HashMap::from([("rId7".to_string(), "data:image/png;base64,AAAA".to_string())]);
        LayoutEngine::new().with_images(images).compute_layout(
            &elements,
            "FFFFFF",
            &PageSetup::default(),
            &HeaderFooterInfo::default(),
            None,
            None,
            0.0,
        )
    }

    fn body_images(l: &DocumentLayout) -> Vec<(f64, f64, Option<usize>, Option<usize>)> {
        l.pages[0]
            .items
            .iter()
            .filter_map(|item| match item {
                RenderCommand::Image {
                    x,
                    y,
                    paragraph_index,
                    image_index,
                    ..
                } => Some((*x, *y, *paragraph_index, *image_index)),
                _ => None,
            })
            .collect()
    }

    fn floating(wrap: &str, side: &str, h_offset: f64, width: f64, height: f64) -> ImageRef {
        ImageRef {
            rel_id: "rId7".into(),
            width,
            height,
            anchored: true,
            wrap: wrap.into(),
            wrap_side: side.into(),
            h_relative: "margin".into(),
            h_offset,
            v_relative: "paragraph".into(),
            dist_left: 10.0,
            dist_right: 10.0,
            ..Default::default()
        }
    }

    #[test]
    fn test_inline_picture_flows_with_the_text() {
        let mut p = para(0, "antes despues");
        p.images = vec![ImageRef {
            rel_id: "rId7".into(),
            width: 40.0,
            height: 60.0,
            wrap: "inline".into(),
            offset: 6,
            ..Default::default()
        }];
        let l = layout_with_images(vec![p]);
        let lines = line_boxes(&l, 0);
        assert_eq!(lines.len(), 1);
        let (line_x, top, _, _) = lines[0];
        let imgs = body_images(&l);
        assert_eq!(imgs.len(), 1);
        let (x, y, para, index) = imgs[0];
        assert_eq!((para, index), (Some(0), Some(0)));
        assert!(
            x > line_x + 20.0,
            "after the first word, not at the line start: {} vs {}",
            x,
            line_x
        );
        // The run after the picture starts after it
        let runs = match l.pages[0].items.iter().find(|i| {
            matches!(
                i,
                RenderCommand::Text {
                    paragraph_index: 0,
                    line: Some(_),
                    ..
                }
            )
        }) {
            Some(RenderCommand::Text { runs, .. }) => runs.clone(),
            _ => unreachable!(),
        };
        let after = runs
            .iter()
            .find(|r| r.start >= 6)
            .expect("run after the picture");
        assert!(
            after.x >= x + 40.0 - 0.01,
            "text after the picture is pushed right"
        );
        // The line grew so the picture stands on the baseline inside it
        assert!(y >= top - 0.01);
    }

    #[test]
    fn test_inline_pictures_wrap_to_new_lines() {
        let mut p = para(0, "");
        p.runs.clear();
        p.images = (0..3)
            .map(|_| ImageRef {
                rel_id: "rId7".into(),
                width: 300.0,
                height: 50.0,
                wrap: "inline".into(),
                ..Default::default()
            })
            .collect();
        let l = layout_with_images(vec![p]);
        let imgs = body_images(&l);
        assert_eq!(imgs.len(), 3);
        // 670 px of text width: two pictures on the first line, the third on the next one
        assert_eq!(imgs[0].1, imgs[1].1);
        assert!(imgs[2].1 > imgs[1].1 + 49.0);
        assert!(imgs[2].0 < imgs[1].0);
    }

    #[test]
    fn test_square_wrap_narrows_the_lines_beside_the_picture() {
        let long = "palabra ".repeat(120);
        let mut anchor = para(0, &long);
        // 200x100 at the left margin: text goes to its right
        anchor.images = vec![floating("square", "bothSides", 0.0, 200.0, 100.0)];
        let l = layout_with_images(vec![anchor]);
        let lines = line_boxes(&l, 0);
        let (first_x, first_top, _, _) = lines[0];
        let margin = PageSetup::default().margin_left;
        assert!(
            (first_x - (margin + 210.0)).abs() < 0.5,
            "starts after picture + distance: {}",
            first_x
        );
        let below = lines
            .iter()
            .find(|(_, top, _, _)| *top >= first_top + 100.0)
            .expect("a line below the picture");
        assert!(
            (below.0 - margin).abs() < 0.5,
            "below the picture the full width comes back: {}",
            below.0
        );
    }

    #[test]
    fn test_wrap_side_left_keeps_text_left_of_the_picture() {
        let long = "palabra ".repeat(120);
        let mut anchor = para(0, &long);
        // Picture near the left, but text may only use its left side: the narrow strip is
        // too small, so lines skip below it
        anchor.images = vec![floating("square", "left", 30.0, 200.0, 100.0)];
        let l = layout_with_images(vec![anchor]);
        let lines = line_boxes(&l, 0);
        let img_y = body_images(&l)[0].1;
        assert!(
            lines[0].1 >= img_y + 100.0 - 0.01,
            "first line pushed below: {} vs {}",
            lines[0].1,
            img_y
        );

        let mut right = para(0, &long);
        right.images = vec![floating("square", "left", 400.0, 200.0, 100.0)];
        let l = layout_with_images(vec![right]);
        let lines = line_boxes(&l, 0);
        let margin = PageSetup::default().margin_left;
        assert!(
            (lines[0].2 - (margin + 390.0)).abs() < 0.5,
            "line box ends before the picture: {}",
            lines[0].2
        );
    }

    #[test]
    fn test_top_and_bottom_pushes_text_below() {
        let mut anchor = para(0, "uno");
        anchor.images = vec![floating("topAndBottom", "", 100.0, 200.0, 120.0)];
        let next = para(1, "dos");
        let l = layout_with_images(vec![anchor, next]);
        let img_y = body_images(&l)[0].1;
        let first = line_boxes(&l, 0)[0].1;
        assert!(
            first >= img_y + 120.0 - 0.01,
            "the anchor's own line goes below the picture: {} vs {}",
            first,
            img_y
        );
        let second = line_boxes(&l, 1)[0].1;
        assert!(second > first);
    }

    #[test]
    fn test_pictures_in_front_do_not_move_text() {
        let mut anchor = para(0, "texto");
        anchor.images = vec![floating("inFront", "", 0.0, 200.0, 100.0)];
        let l = layout_with_images(vec![anchor]);
        let margin = PageSetup::default().margin_left;
        assert!((line_boxes(&l, 0)[0].0 - margin).abs() < 0.5);
    }

    #[test]
    fn test_centered_text_stays_inside_a_narrow_column() {
        // A 26 px wide column (a thin text box): centering uses its real width, not 60 px
        let mut p = para(0, "ab");
        p.align = "center".into();
        p.font_size = Some(1.0);
        p.runs[0].font_size = Some(1.0);
        let lines = layout_paragraph_lines(
            &p,
            1.0 * PX_PER_PT,
            "#000",
            "Arial",
            100.0,
            26.0,
            &[],
            &mut EstimateMeasurer,
        );
        let line = &lines[0];
        assert!(
            line.x >= 100.0 && line.x + line.width <= 126.0 + 0.01,
            "inside the column: {} + {}",
            line.x,
            line.width
        );
        assert!(
            ((line.x - 100.0) - (126.0 - line.x - line.width)).abs() < 0.01,
            "centered"
        );
    }

    #[test]
    fn test_both_sides_wrap_splits_rows_around_a_centered_picture() {
        let long = "palabra ".repeat(150);
        let mut anchor = para(0, &long);
        let mut img = floating("square", "bothSides", 0.0, 160.0, 120.0);
        img.h_align = Some("center".into());
        anchor.images = vec![img];
        let l = layout_with_images(vec![anchor]);
        let lines = line_boxes(&l, 0);
        let img_x = body_images(&l)[0].0;
        // Two halves on the first row: one ends before the picture, the other starts after it
        let (a, b) = (&lines[0], &lines[1]);
        assert!((a.1 - b.1).abs() < 0.01, "same row: {} vs {}", a.1, b.1);
        assert!(
            a.2 <= img_x - 9.9,
            "left half ends before the picture: {} vs {}",
            a.2,
            img_x
        );
        assert!(
            b.0 >= img_x + 160.0 + 9.9,
            "right half starts after it: {}",
            b.0
        );
        // Text keeps its order: the right half continues the left one
        assert!(!a.3.is_empty() && !b.3.is_empty());
        // Below the picture, full-width lines again
        let margin = PageSetup::default().margin_left;
        let below = lines.iter().find(|l| l.1 > lines[0].1 + 130.0).unwrap();
        assert!((below.0 - margin).abs() < 0.5);
    }

    #[test]
    fn test_tight_wrap_follows_the_contour() {
        let long = "palabra ".repeat(150);
        // A triangle pointing right: wide at the top, a point at the bottom
        let mut anchor = para(0, &long);
        let mut img = floating("tight", "right", 0.0, 300.0, 150.0);
        img.wrap_polygon = vec![[0.0, 0.0], [1.0, 0.0], [0.0, 1.0], [0.0, 0.0]];
        anchor.images = vec![img];
        let l = layout_with_images(vec![anchor]);
        let lines = line_boxes(&l, 0);
        let near_top = lines.iter().find(|l| l.1 < lines[0].1 + 1.0).unwrap().0;
        let lower = lines.iter().rfind(|l| l.1 < lines[0].1 + 140.0).unwrap().0;
        assert!(
            lower < near_top - 100.0,
            "lines start further left as the triangle narrows: {} → {}",
            near_top,
            lower
        );
    }

    #[test]
    fn test_tables_move_below_floating_pictures() {
        use crate::docx_parser::{TableCellData, TableInfo, TableRowData};
        let mut anchor = para(0, "ancla");
        let mut img = floating("square", "bothSides", 0.0, 200.0, 150.0);
        img.wrap = "topAndBottom".into();
        anchor.images = vec![img];
        let cell = |text: &str, index: usize| TableCellData {
            paragraphs: vec![para(index, text)],
            grid_span: 1,
            ..Default::default()
        };
        let table = TableInfo {
            grid_cols: vec![4000.0, 4000.0],
            rich_rows: vec![TableRowData {
                cells: vec![cell("a", 1), cell("b", 2)],
                ..Default::default()
            }],
            ..Default::default()
        };
        let elements = vec![
            DocumentElement::Paragraph(anchor),
            DocumentElement::Table(table),
        ];
        let images =
            HashMap::from([("rId7".to_string(), "data:image/png;base64,AAAA".to_string())]);
        let l = LayoutEngine::new().with_images(images).compute_layout(
            &elements,
            "FFFFFF",
            &PageSetup::default(),
            &HeaderFooterInfo::default(),
            None,
            None,
            0.0,
        );
        let img_bottom = body_images(&l)[0].1 + 150.0;
        let cell_top = l.pages[0]
            .items
            .iter()
            .find_map(|it| match it {
                RenderCommand::TableCell { y, .. } => Some(*y),
                _ => None,
            })
            .unwrap();
        assert!(
            cell_top >= img_bottom - 0.01,
            "table starts below the picture: {} vs {}",
            cell_top,
            img_bottom
        );
    }

    #[test]
    fn test_header_rows_repeat_on_every_page() {
        use crate::docx_parser::{TableCellData, TableInfo, TableRowData};
        let mut index = 0;
        let mut row = |text: &str, header: bool| {
            let cells = vec![TableCellData {
                paragraphs: vec![para(index, text)],
                grid_span: 1,
                ..Default::default()
            }];
            index += 1;
            TableRowData {
                cells,
                is_header: header,
                ..Default::default()
            }
        };
        let mut rows = vec![row("Encabezado", true)];
        rows.extend((0..120).map(|i| row(&format!("fila {}", i), false)));
        let table = TableInfo {
            grid_cols: vec![9000.0],
            rich_rows: rows,
            ..Default::default()
        };
        let l = LayoutEngine::new().compute_layout(
            &[DocumentElement::Table(table)],
            "FFFFFF",
            &PageSetup::default(),
            &HeaderFooterInfo::default(),
            None,
            None,
            0.0,
        );
        assert!(l.total_pages >= 2);
        for (n, page) in l.pages.iter().enumerate() {
            let first_text = page
                .items
                .iter()
                .find_map(|it| match it {
                    RenderCommand::Text { text, line, .. } => Some((text.clone(), line.is_some())),
                    _ => None,
                })
                .unwrap();
            assert_eq!(
                first_text.0,
                "Encabezado",
                "page {} starts with the header row",
                n + 1
            );
            assert_eq!(
                first_text.1,
                n == 0,
                "only the original header row is a caret target"
            );
        }
    }

    #[test]
    fn test_floating_objects_stack_by_relative_height() {
        let mut anchor = para(0, "texto");
        let mut low = floating("inFront", "", 0.0, 100.0, 100.0);
        low.z_order = 500;
        low.rel_id = "low".into();
        let mut high = floating("inFront", "", 50.0, 100.0, 100.0);
        high.z_order = 900;
        high.rel_id = "high".into();
        // Written in the document with the top one first
        anchor.images = vec![high, low];
        let elements = vec![DocumentElement::Paragraph(anchor)];
        let images = HashMap::from([
            ("low".to_string(), "data:image/png;base64,TE9X".to_string()),
            (
                "high".to_string(),
                "data:image/png;base64,SElHSA".to_string(),
            ),
        ]);
        let l = LayoutEngine::new().with_images(images).compute_layout(
            &elements,
            "FFFFFF",
            &PageSetup::default(),
            &HeaderFooterInfo::default(),
            None,
            None,
            0.0,
        );
        let order: Vec<String> = l.pages[0]
            .items
            .iter()
            .filter_map(|it| match it {
                RenderCommand::Image { data_url, .. } => Some(data_url.clone()),
                _ => None,
            })
            .collect();
        assert_eq!(
            order,
            vec!["data:image/png;base64,TE9X", "data:image/png;base64,SElHSA"],
            "the higher relativeHeight is drawn last"
        );
    }
}
