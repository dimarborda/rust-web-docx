//! Lossless paragraph editing.
//!
//! The editor only models text plus a handful of run properties (bold, italic,
//! underline, strikethrough, superscript/subscript, highlight, color, size, font). Instead of regenerating a paragraph from that
//! reduced model, an edit is applied as a minimal diff on the original XML:
//! untouched runs are copied byte-for-byte, changed runs keep their full `w:rPr`
//! (highlight, rStyle, lang, ...), and everything that is not text — hyperlinks,
//! fields, bookmarks, comments, drawings — stays exactly where it was.

use crate::docx_parser::{
    break_char, general_ref_text, parse_paragraph_with, tag_is, unescaped, ParagraphInfo, RunInfo,
    PAGE_BREAK,
};
use crate::styles::{highlight_name, StyleSheet};
use quick_xml::events::Event;
use quick_xml::reader::Reader;
use std::ops::Range;

/// Requested formatting for one character. `None` keeps the run's current value.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct FormatTarget {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub color: Option<String>,
    pub font_size: Option<f64>,
    pub font_family: Option<String>,
    pub strike: Option<bool>,
    /// "superscript", "subscript" or "" (baseline)
    pub vert_align: Option<String>,
    /// Hex color, or "" for no highlight
    pub highlight: Option<String>,
    /// Removes the run's direct formatting of every property above (clear formatting), so
    /// the paragraph and character styles show through; the other fields are ignored
    pub clear: bool,
}

impl FormatTarget {
    pub fn from_run(run: &RunInfo) -> Self {
        FormatTarget {
            bold: Some(run.bold),
            italic: Some(run.italic),
            underline: Some(run.underline),
            color: Some(run.color.clone()),
            font_size: run.font_size,
            font_family: run.font_family.clone(),
            strike: Some(run.strike),
            vert_align: Some(run.vert_align.clone().unwrap_or_default()),
            highlight: Some(run.highlight.clone().unwrap_or_default()),
            clear: false,
        }
    }

    /// Keeps only the properties that differ from `base`; `None` when nothing changes
    fn diff_against(&self, base: &RunInfo) -> Option<FormatTarget> {
        if self.clear {
            return Some(FormatTarget {
                clear: true,
                ..Default::default()
            });
        }
        let mut d = FormatTarget::default();
        if self.bold.is_some_and(|b| b != base.bold) {
            d.bold = self.bold;
        }
        if self.italic.is_some_and(|i| i != base.italic) {
            d.italic = self.italic;
        }
        if self.underline.is_some_and(|u| u != base.underline) {
            d.underline = self.underline;
        }
        if let Some(c) = &self.color {
            if normalize_color(c) != normalize_color(&base.color) {
                d.color = Some(normalize_color(c));
            }
        }
        if let Some(sz) = self.font_size {
            if base.font_size.is_none_or(|b| (b - sz).abs() > 0.01) {
                d.font_size = Some(sz);
            }
        }
        if let Some(fam) = &self.font_family {
            if base
                .font_family
                .as_deref()
                .is_none_or(|b| !b.eq_ignore_ascii_case(fam))
            {
                d.font_family = Some(fam.clone());
            }
        }
        if self.strike.is_some_and(|s| s != base.strike) {
            d.strike = self.strike;
        }
        if let Some(v) = &self.vert_align {
            let v = normalize_vert_align(v);
            if v != base.vert_align.as_deref().map_or("", normalize_vert_align) {
                d.vert_align = Some(v.to_string());
            }
        }
        if let Some(h) = &self.highlight {
            if normalize_color(h) != normalize_color(base.highlight.as_deref().unwrap_or("")) {
                d.highlight = Some(normalize_color(h));
            }
        }
        if d == FormatTarget::default() {
            None
        } else {
            Some(d)
        }
    }
}

fn normalize_color(c: &str) -> String {
    let c = c.trim().trim_start_matches('#').to_uppercase();
    if c == "AUTO" {
        String::new()
    } else {
        c
    }
}

fn normalize_vert_align(v: &str) -> &'static str {
    match v {
        "superscript" => "superscript",
        "subscript" => "subscript",
        _ => "",
    }
}

fn normalize_align(a: &str) -> &'static str {
    match a {
        "center" => "center",
        "right" | "end" => "right",
        "both" | "justify" | "distribute" => "both",
        _ => "left",
    }
}

/// Canonical child order of `w:rPr` (CT_RPr). Word rejects files with out-of-order children.
const RPR_ORDER: &[&str] = &[
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
    "rPrChange",
];

/// Direct run formatting removed by "clear formatting": what the editor models (character
/// styles such as a hyperlink's stay)
const CLEARED_RPR: &[&str] = &[
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "strike",
    "dstrike",
    "color",
    "sz",
    "szCs",
    "highlight",
    "u",
    "vertAlign",
];

/// Canonical child order of `w:pPr` (CT_PPr)
const PPR_ORDER: &[&str] = &[
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
];

pub(crate) struct Token<'a> {
    pub ev: Event<'a>,
    pub span: Range<usize>,
}

pub(crate) fn tokenize(xml: &str) -> Result<Vec<Token<'_>>, String> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);
    let mut tokens = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event() {
            Ok(Event::Eof) => break,
            Ok(ev) => {
                let end = reader.buffer_position() as usize;
                tokens.push(Token {
                    ev,
                    span: start..end,
                });
            }
            Err(e) => return Err(format!("XML error: {:?}", e)),
        }
    }
    Ok(tokens)
}

/// Index of the token closing the element opened at `i` (`i` itself for empty elements)
pub(crate) fn element_end(tokens: &[Token], i: usize) -> usize {
    if !matches!(tokens[i].ev, Event::Start(_)) {
        return i;
    }
    let mut depth = 0usize;
    for (j, tok) in tokens.iter().enumerate().skip(i) {
        match tok.ev {
            Event::Start(_) => depth += 1,
            Event::End(_) => {
                depth -= 1;
                if depth == 0 {
                    return j;
                }
            }
            _ => {}
        }
    }
    tokens.len() - 1
}

/// Qualified name of an element token, if it is one
pub(crate) fn element_name<'t>(tok: &'t Token) -> Option<&'t str> {
    match &tok.ev {
        Event::Start(e) | Event::Empty(e) => Some(e.name().into_inner()),
        _ => None,
    }
}

pub(crate) fn is_element(tok: &Token, local: &str) -> bool {
    element_name(tok).is_some_and(|n| tag_is(n, local))
}

fn local_name_of(name: &str) -> &str {
    let s = name;
    s.rsplit(':').next().unwrap_or(s)
}

/// Namespace prefix of an element name ("w" for "w:r"), used to name generated elements
pub(crate) fn prefix_of(name: &str) -> String {
    let s = name;
    s.split_once(':')
        .map(|(p, _)| p.to_string())
        .unwrap_or_default()
}

fn qualified(prefix: &str, local: &str) -> String {
    if prefix.is_empty() {
        local.to_string()
    } else {
        format!("{}:{}", prefix, local)
    }
}

fn escape_text(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn escape_attr(s: &str) -> String {
    escape_text(s).replace('"', "&quot;")
}

/// Byte ranges of every paragraph of the body in document order, including those inside
/// table cells, indexed exactly like `parse_document_elements` numbers them
pub fn body_paragraph_ranges(xml: &str) -> Result<Vec<Range<usize>>, String> {
    let tokens = tokenize(xml)?;
    let mut ranges = Vec::new();
    let mut in_body = false;
    let mut i = 0;
    while i < tokens.len() {
        match &tokens[i].ev {
            // Headers and footers (w:hdr / w:ftr) number their paragraphs the same way
            Event::Start(e)
                if ["body", "hdr", "ftr"]
                    .iter()
                    .any(|t| tag_is(e.name().as_ref(), t)) =>
            {
                in_body = true
            }
            Event::End(e)
                if ["body", "hdr", "ftr"]
                    .iter()
                    .any(|t| tag_is(e.name().as_ref(), t)) =>
            {
                in_body = false
            }
            Event::Start(e) | Event::Empty(e) if in_body && tag_is(e.name().as_ref(), "p") => {
                let end = element_end(&tokens, i);
                ranges.push(tokens[i].span.start..tokens[end].span.end);
                i = end + 1;
                continue;
            }
            _ => {}
        }
        i += 1;
    }
    Ok(ranges)
}

/// Byte ranges of the paragraphs inside cell (row, col) of the `table_index`-th body table,
/// with the same table/row/cell numbering as `parse_table_from_reader`
pub fn table_cell_paragraph_ranges(
    xml: &str,
    table_index: usize,
    row: usize,
    col: usize,
) -> Result<Vec<Range<usize>>, String> {
    let tokens = tokenize(xml)?;
    let not_found = || {
        format!(
            "No se encontró la celda ({}, {}) de la tabla {}",
            row, col, table_index
        )
    };

    // 1. Locate the top-level body table
    let mut in_body = false;
    let mut tbl_count = 0;
    let mut table = None;
    let mut i = 0;
    while i < tokens.len() {
        match &tokens[i].ev {
            Event::Start(e) if tag_is(e.name().as_ref(), "body") => in_body = true,
            Event::Start(e) if in_body && tag_is(e.name().as_ref(), "p") => {
                i = element_end(&tokens, i) + 1;
                continue;
            }
            Event::Start(e) if in_body && tag_is(e.name().as_ref(), "tbl") => {
                let end = element_end(&tokens, i);
                if tbl_count == table_index {
                    table = Some((i, end));
                    break;
                }
                tbl_count += 1;
                i = end + 1;
                continue;
            }
            _ => {}
        }
        i += 1;
    }
    let (tbl_start, tbl_end) = table.ok_or_else(not_found)?;

    // 2. Locate the row and cell
    let mut row_idx = 0;
    let mut i = tbl_start + 1;
    while i < tbl_end {
        if matches!(tokens[i].ev, Event::Start(_)) && is_element(&tokens[i], "tr") {
            let tr_end = element_end(&tokens, i);
            if row_idx == row {
                let mut col_idx = 0;
                let mut j = i + 1;
                while j < tr_end {
                    if is_element(&tokens[j], "tc") {
                        let tc_end = element_end(&tokens, j);
                        if col_idx == col {
                            return cell_paragraphs(&tokens, j, tc_end);
                        }
                        col_idx += 1;
                        j = tc_end + 1;
                        continue;
                    }
                    j += 1;
                }
                return Err(not_found());
            }
            row_idx += 1;
            i = tr_end + 1;
            continue;
        }
        i += 1;
    }
    Err(not_found())
}

fn cell_paragraphs(
    tokens: &[Token],
    tc_start: usize,
    tc_end: usize,
) -> Result<Vec<Range<usize>>, String> {
    let mut ranges = Vec::new();
    let mut j = tc_start + 1;
    while j < tc_end {
        if is_element(&tokens[j], "tbl") {
            return Err("Las celdas con tablas anidadas aún no se pueden editar.".to_string());
        }
        if is_element(&tokens[j], "p") {
            let end = element_end(tokens, j);
            ranges.push(tokens[j].span.start..tokens[end].span.end);
            j = end + 1;
            continue;
        }
        j += 1;
    }
    if ranges.is_empty() {
        return Err("La celda no contiene párrafos.".to_string());
    }
    Ok(ranges)
}

/// Splits a paragraph at `offset` (Enter). Both halves keep the paragraph properties and run
/// formatting; drawings, fields and note references end up in exactly one half; bookmarks and
/// comment ranges stay in the first half so their ids remain unique; a section break moves to
/// the second half (the paragraph that now ends the section). At the end of a paragraph the
/// new one takes the style's "next" style, as in Word.
pub fn split_paragraph(
    p_xml: &str,
    styles: &StyleSheet,
    offset: usize,
) -> Result<(String, String), String> {
    let info = parse_paragraph_fragment(p_xml, styles);
    let len = info.text.chars().count();
    let offset = offset.min(len);

    let first = apply_change(
        p_xml,
        styles,
        Change::Range {
            start: offset,
            end: len,
            text: "",
        },
        None,
        None,
        OpaquePolicy::KeepBefore { offset, len },
    )?;
    let first = set_paragraph_property(&first, "sectPr", None)?;

    let second = apply_change(
        p_xml,
        styles,
        Change::Range {
            start: 0,
            end: offset,
            text: "",
        },
        None,
        None,
        OpaquePolicy::KeepFrom { offset, len },
    )?;
    let mut second = strip_unique_markers(&second)?;
    if offset == len {
        // Typing in the new paragraph continues with the formatting of the last character
        if let Some(rpr) = last_text_run_rpr(p_xml)? {
            second = set_paragraph_property(&second, "rPr", Some(&rpr))?;
        }
        if let Some(next) = styles.next_style(&info.style).filter(|n| *n != info.style) {
            let element = format!(r#"<w:pStyle w:val="{}"/>"#, escape_attr(next));
            second = set_paragraph_property(&second, "pStyle", Some(&element))?;
        }
    }
    Ok((first, second))
}

/// Raw `w:rPr` of the last run that has text, if it has one
fn last_text_run_rpr(p_xml: &str) -> Result<Option<String>, String> {
    let tokens = tokenize(p_xml)?;
    let mut last = None;
    let mut i = 1;
    while i < tokens.len() {
        if matches!(tokens[i].ev, Event::Start(_)) && is_element(&tokens[i], "r") {
            let end = element_end(&tokens, i);
            let run = &tokens[i + 1..end];
            let has_text = run
                .iter()
                .any(|t| matches!(t.ev, Event::Text(_) | Event::GeneralRef(_)));
            if has_text {
                last = run
                    .iter()
                    .position(|t| is_element(t, "rPr"))
                    .map(|j| {
                        let first = i + 1 + j;
                        let rpr_end = element_end(&tokens, first);
                        p_xml[tokens[first].span.start..tokens[rpr_end].span.end].to_string()
                    })
                    .or(Some(String::new()));
            }
            i = end + 1;
            continue;
        }
        i += 1;
    }
    Ok(last.filter(|r| !r.is_empty()))
}

/// Joins two adjacent paragraphs (Backspace at the start of `b`, Delete at the end of `a`).
/// The result keeps `a`'s paragraph properties, unless `a` is empty: then `b`'s win, so
/// deleting an empty line in front of a heading leaves the heading.
pub fn merge_paragraphs(a: &str, b: &str, styles: &StyleSheet) -> Result<String, String> {
    let ta = tokenize(a)?;
    let tb = tokenize(b)?;
    let pa = paragraph_parts(&ta, a)?;
    let pb = paragraph_parts(&tb, b)?;
    let a_is_empty = parse_paragraph_fragment(a, styles).text.is_empty()
        && !ta.iter().any(|t| {
            ["drawing", "pict", "object"]
                .iter()
                .any(|n| is_element(t, n))
        });
    let (start, ppr, end) = if a_is_empty {
        (&pb.start, &pb.ppr, &pb.end)
    } else {
        (&pa.start, &pa.ppr, &pa.end)
    };
    Ok(format!(
        "{}{}{}{}{}",
        start, ppr, pa.content, pb.content, end
    ))
}

/// A paragraph as start tag, `w:pPr`, remaining content and end tag (raw XML)
struct ParagraphParts {
    start: String,
    ppr: String,
    content: String,
    end: String,
}

fn paragraph_parts(tokens: &[Token], xml: &str) -> Result<ParagraphParts, String> {
    let name = element_name(tokens.first().ok_or("Párrafo vacío")?)
        .ok_or("El fragmento no es un párrafo.")?;
    let end = format!("</{}>", name);
    if matches!(tokens[0].ev, Event::Empty(_)) {
        return Ok(ParagraphParts {
            start: open_tag_of(tokens, xml, 0, 0),
            ppr: String::new(),
            content: String::new(),
            end,
        });
    }
    let last = tokens.len() - 1;
    let mut i = 1;
    let mut ppr = String::new();
    while i < last {
        if element_name(&tokens[i]).is_some() {
            if is_element(&tokens[i], "pPr") {
                let pe = element_end(tokens, i);
                ppr = xml[tokens[i].span.start..tokens[pe].span.end].to_string();
                i = pe + 1;
            }
            break;
        }
        i += 1;
    }
    Ok(ParagraphParts {
        start: xml[tokens[0].span.clone()].to_string(),
        ppr,
        content: xml[tokens[i].span.start.min(tokens[last].span.start)..tokens[last].span.start]
            .to_string(),
        end,
    })
}

/// Sets (or with `None` removes) one child of the paragraph's `w:pPr`, in schema order
pub fn set_paragraph_property(
    p_xml: &str,
    local: &str,
    element: Option<&str>,
) -> Result<String, String> {
    let tokens = tokenize(p_xml)?;
    let parts = paragraph_parts(&tokens, p_xml)?;
    let mut kids: Vec<(String, String)> = if parts.ppr.is_empty() {
        Vec::new()
    } else {
        let ppr_tokens = tokenize(&parts.ppr)?;
        children(&ppr_tokens, &parts.ppr, 0, ppr_tokens.len() - 1)
    };
    let had = kids.iter().any(|(n, _)| n == local);
    if !had && element.is_none() {
        return Ok(p_xml.to_string());
    }
    kids.retain(|(n, _)| n != local);
    if let Some(el) = element {
        kids.push((local.to_string(), el.to_string()));
    }
    sort_children(&mut kids, PPR_ORDER);
    let ppr = if kids.is_empty() {
        String::new()
    } else {
        format!(
            "<w:pPr>{}</w:pPr>",
            kids.into_iter().map(|(_, x)| x).collect::<String>()
        )
    };
    Ok(format!(
        "{}{}{}{}",
        parts.start, ppr, parts.content, parts.end
    ))
}

/// Sets or removes (`None`) attributes of one empty child of `w:pPr` (`spacing`, `ind`),
/// keeping its other attributes; the child is created when missing and dropped when it
/// ends up without attributes. Names are local (`"line"` → `w:line`).
pub fn set_paragraph_attrs(
    p_xml: &str,
    local: &str,
    changes: &[(&str, Option<String>)],
) -> Result<String, String> {
    let tokens = tokenize(p_xml)?;
    let parts = paragraph_parts(&tokens, p_xml)?;
    let mut attrs: Vec<(String, String)> = Vec::new();
    if !parts.ppr.is_empty() {
        let ppr_tokens = tokenize(&parts.ppr)?;
        if let Some((_, kid)) = children(&ppr_tokens, &parts.ppr, 0, ppr_tokens.len() - 1)
            .into_iter()
            .find(|(n, _)| n == local)
        {
            let kid_tokens = tokenize(&kid)?;
            if let Some(Event::Start(e) | Event::Empty(e)) = kid_tokens.first().map(|t| &t.ev) {
                for a in e.attributes().flatten() {
                    let key = a.key.as_ref().to_string();
                    let value = a.value.to_string();
                    attrs.push((key, value));
                }
            }
        }
    }
    for (name, value) in changes {
        attrs.retain(|(k, _)| local_name_of(k) != *name);
        if let Some(v) = value {
            attrs.push((format!("w:{}", name), escape_attr(v)));
        }
    }
    let element = if attrs.is_empty() {
        None
    } else {
        let list: String = attrs
            .iter()
            .map(|(k, v)| format!(" {}=\"{}\"", k, v))
            .collect();
        Some(format!("<w:{}{}/>", local, list))
    };
    set_paragraph_property(p_xml, local, element.as_deref())
}

/// Removes markers whose ids must stay unique in the document (bookmarks, comment ranges,
/// permissions) and the paragraph's own ids, for a paragraph cloned from another one
fn strip_unique_markers(p_xml: &str) -> Result<String, String> {
    const MARKERS: &[&str] = &[
        "bookmarkStart",
        "bookmarkEnd",
        "commentRangeStart",
        "commentRangeEnd",
        "permStart",
        "permEnd",
    ];
    let tokens = tokenize(p_xml)?;
    let mut out = String::with_capacity(p_xml.len());
    let mut i = 0;
    while i < tokens.len() {
        let tok = &tokens[i];
        if i == 0 {
            if let Event::Start(e) | Event::Empty(e) = &tok.ev {
                let mut tag = format!("<{}", e.name().as_ref());
                for attr in e.attributes().flatten() {
                    let key = attr.key.as_ref().to_string();
                    if key.ends_with(":paraId") || key.ends_with(":textId") {
                        continue;
                    }
                    tag.push_str(&format!(" {}=\"{}\"", key, attr.value));
                }
                tag.push_str(if matches!(tok.ev, Event::Empty(_)) {
                    "/>"
                } else {
                    ">"
                });
                out.push_str(&tag);
                i += 1;
                continue;
            }
        }
        if MARKERS.iter().any(|m| is_element(tok, m)) {
            i = element_end(&tokens, i) + 1;
            continue;
        }
        out.push_str(&p_xml[tok.span.clone()]);
        i += 1;
    }
    Ok(out)
}

/// True when `xml` contains only complete elements (safe to cut out of the document)
pub fn is_balanced(xml: &str) -> bool {
    let Ok(tokens) = tokenize(xml) else {
        return false;
    };
    let mut depth = 0i64;
    for tok in &tokens {
        match tok.ev {
            Event::Start(_) => depth += 1,
            Event::End(_) => {
                depth -= 1;
                if depth < 0 {
                    return false;
                }
            }
            _ => {}
        }
    }
    depth == 0
}

/// True when `xml` has no elements at all (only whitespace between two siblings)
pub fn is_blank(xml: &str) -> bool {
    xml.trim().is_empty()
}

/// Parses a single `<w:p>` fragment with the regular paragraph parser
pub fn parse_paragraph_fragment(p_xml: &str, styles: &StyleSheet) -> ParagraphInfo {
    let mut reader = Reader::from_str(p_xml);
    reader.config_mut().trim_text(false);
    match reader.read_event() {
        Ok(Event::Start(_)) => parse_paragraph_with(&mut reader, 0, styles, None),
        _ => ParagraphInfo {
            style: "Normal".to_string(),
            align: "left".to_string(),
            ..Default::default()
        },
    }
}

enum AtomKind {
    Text(String),
    Tab,
    /// Line break ('\n') or page break (PAGE_BREAK)
    Break(char),
    /// Zero-width content kept verbatim (drawing, fldChar, footnote reference, ...)
    Opaque,
}

/// A direct child of a run, spanning tokens `first..=last`
struct Atom {
    kind: AtomKind,
    first: usize,
    last: usize,
}

struct RunModel {
    start: usize,
    end: usize,
    rpr: Option<(usize, usize)>,
    atoms: Vec<Atom>,
    /// Formatting as reported by the parser (what the editor was shown)
    info: Option<RunInfo>,
}

impl RunModel {
    fn text(&self) -> String {
        let mut s = String::new();
        for atom in &self.atoms {
            match &atom.kind {
                AtomKind::Text(t) => s.push_str(t),
                AtomKind::Tab => s.push('\t'),
                AtomKind::Break(c) => s.push(*c),
                AtomKind::Opaque => {}
            }
        }
        s
    }
}

/// The run at tokens `start..=end`. In a tracked deletion (`removed`) all of its content is
/// zero-width and kept verbatim, as the reader does not count it as text.
fn parse_run(
    tokens: &[Token],
    start: usize,
    end: usize,
    removed: bool,
) -> Result<RunModel, String> {
    let mut run = RunModel {
        start,
        end,
        rpr: None,
        atoms: Vec::new(),
        info: None,
    };
    let mut j = start + 1;
    while j < end {
        let child_end = element_end(tokens, j);
        if let Some(name) = element_name(&tokens[j]) {
            let kind = if tag_is(name, "rPr") {
                run.rpr = Some((j, child_end));
                None
            } else if removed {
                Some(AtomKind::Opaque)
            } else if tag_is(name, "t") {
                let mut text = String::new();
                for tok in &tokens[j + 1..child_end] {
                    match &tok.ev {
                        Event::Text(t) => text.push_str(&unescaped(t).map_err(|e| e.to_string())?),
                        Event::CData(c) => text.push_str(c),
                        Event::GeneralRef(r) => text.push_str(&general_ref_text(r)),
                        _ => {}
                    }
                }
                Some(AtomKind::Text(text))
            } else if tag_is(name, "tab") {
                Some(AtomKind::Tab)
            } else if tag_is(name, "br") {
                match &tokens[j].ev {
                    Event::Start(e) | Event::Empty(e) => Some(AtomKind::Break(break_char(e))),
                    _ => Some(AtomKind::Break('\n')),
                }
            } else if tag_is(name, "cr") {
                Some(AtomKind::Break('\n'))
            } else {
                Some(AtomKind::Opaque)
            };
            if let Some(kind) = kind {
                run.atoms.push(Atom {
                    kind,
                    first: j,
                    last: child_end,
                });
            }
        }
        j = child_end + 1;
    }
    Ok(run)
}

/// One piece of a rebuilt run
enum Item {
    /// A character; `atom` holds the original tokens of a kept tab/break
    Char {
        ch: char,
        atom: Option<(usize, usize)>,
        format: Option<FormatTarget>,
    },
    Opaque {
        first: usize,
        last: usize,
    },
}

/// Applies `new_text` (and optionally per-character formatting and paragraph alignment)
/// to the paragraph fragment `p_xml`, returning the edited fragment.
pub fn edit_paragraph(
    p_xml: &str,
    styles: &StyleSheet,
    new_text: &str,
    formats: Option<&[FormatTarget]>,
    align: Option<&str>,
) -> Result<String, String> {
    apply_change(
        p_xml,
        styles,
        Change::Text(new_text),
        formats,
        align,
        OpaquePolicy::Keep,
    )
}

/// Replaces the characters `start..end` of the paragraph text with `text`. Unlike
/// `edit_paragraph`, the edit position is explicit, so text typed at a caret lands exactly
/// there (and takes the formatting of the character before it).
pub fn edit_paragraph_range(
    p_xml: &str,
    styles: &StyleSheet,
    start: usize,
    end: usize,
    text: &str,
) -> Result<String, String> {
    apply_change(
        p_xml,
        styles,
        Change::Range { start, end, text },
        None,
        None,
        OpaquePolicy::Keep,
    )
}

enum Change<'a> {
    /// The whole new text; the edited region is inferred (common prefix/suffix)
    Text(&'a str),
    Range {
        start: usize,
        end: usize,
        text: &'a str,
    },
}

/// What happens to zero-width content (drawings, fields, note references) of a paragraph
#[derive(Clone, Copy)]
enum OpaquePolicy {
    Keep,
    /// First half of a split at `offset` (of `len` characters): content before the split point.
    /// At the very end of the paragraph everything stays in the first half.
    KeepBefore {
        offset: usize,
        len: usize,
    },
    /// Second half of a split: content from the split point on
    KeepFrom {
        offset: usize,
        len: usize,
    },
}

impl OpaquePolicy {
    fn keeps(self, position: usize) -> bool {
        match self {
            OpaquePolicy::Keep => true,
            OpaquePolicy::KeepBefore { offset, len } => offset == len || position < offset,
            OpaquePolicy::KeepFrom { offset, len } => offset != len && position >= offset,
        }
    }
}

fn apply_change(
    p_xml: &str,
    styles: &StyleSheet,
    change: Change,
    formats: Option<&[FormatTarget]>,
    align: Option<&str>,
    opaque: OpaquePolicy,
) -> Result<String, String> {
    let out = apply_change_to_runs(p_xml, styles, change, formats, align, opaque)?;
    if out == p_xml {
        return Ok(out);
    }
    drop_empty_revisions(&out)
}

/// Removes tracked-change wrappers (`w:ins`, `w:del`, moves) left without content: an edit
/// that took all their text, or the half of a split paragraph they no longer reach. Word never
/// writes them, and two of them would share one `w:id`.
fn drop_empty_revisions(p_xml: &str) -> Result<String, String> {
    if !["ins ", "del ", "moveFrom ", "moveTo "]
        .iter()
        .any(|w| p_xml.contains(&format!(":{}", w)))
    {
        return Ok(p_xml.to_string());
    }
    let tokens = tokenize(p_xml)?;
    let mut out = String::with_capacity(p_xml.len());
    let mut i = 0;
    while i < tokens.len() {
        let tok = &tokens[i];
        // Only wrappers: a paragraph mark's `<w:ins/>` is an empty element and stays
        if i > 0 && matches!(tok.ev, Event::Start(_)) && is_revision_wrapper(tok) {
            let last = element_end(&tokens, i);
            let empty = tokens[i + 1..last].iter().all(|t| match &t.ev {
                Event::Text(text) => text.as_ref().trim().is_empty(),
                _ => false,
            });
            if empty {
                i = last + 1;
                continue;
            }
        }
        out.push_str(&p_xml[tok.span.clone()]);
        i += 1;
    }
    Ok(out)
}

fn apply_change_to_runs(
    p_xml: &str,
    styles: &StyleSheet,
    change: Change,
    formats: Option<&[FormatTarget]>,
    align: Option<&str>,
    opaque: OpaquePolicy,
) -> Result<String, String> {
    let tokens = tokenize(p_xml)?;
    let p_is_empty_tag = match tokens.first().map(|t| &t.ev) {
        Some(Event::Start(e)) if tag_is(e.name().as_ref(), "p") => false,
        Some(Event::Empty(e)) if tag_is(e.name().as_ref(), "p") => true,
        _ => return Err("El fragmento no es un párrafo.".to_string()),
    };
    let p_name = element_name(&tokens[0]).unwrap_or("w:p");
    let p_prefix = prefix_of(p_name);
    let content_end = if p_is_empty_tag { 1 } else { tokens.len() - 1 };

    // 1. Build the run model
    let mut runs: Vec<RunModel> = Vec::new();
    let mut ppr: Option<(usize, usize)> = None;
    // Last token of the tracked deletion (or move source) being walked: its runs are not text
    let mut removed_until: Option<usize> = None;
    let mut i = 1;
    while i < content_end {
        if removed_until.is_some_and(|last| i > last) {
            removed_until = None;
        }
        if let Some(name) = element_name(&tokens[i]) {
            let end = element_end(&tokens, i);
            if tag_is(name, "pPr") && ppr.is_none() && runs.is_empty() {
                ppr = Some((i, end));
                i = end + 1;
                continue;
            }
            if removed_until.is_none()
                && (tag_is(name, "del") || tag_is(name, "moveFrom"))
                && matches!(tokens[i].ev, Event::Start(_))
            {
                removed_until = Some(end);
            }
            if tag_is(name, "r") {
                runs.push(parse_run(&tokens, i, end, removed_until.is_some())?);
                i = end + 1;
                continue;
            }
        }
        i += 1;
    }

    // 2. Attach the parser's view of each run; both must agree on the text
    let info = parse_paragraph_fragment(p_xml, styles);
    let mut parsed_runs = info.runs.iter();
    for run in runs.iter_mut() {
        let text = run.text();
        if text.is_empty() {
            continue;
        }
        match parsed_runs.next() {
            Some(pr) if pr.text == text => run.info = Some(pr.clone()),
            _ => return Err(unsupported()),
        }
    }
    if parsed_runs.next().is_some() {
        return Err(unsupported());
    }

    // 3. Character-level diff (common prefix/suffix)
    let mut owners: Vec<usize> = Vec::new();
    for (r, run) in runs.iter().enumerate() {
        owners.extend(std::iter::repeat_n(r, run.text().chars().count()));
    }
    let old_chars: Vec<char> = runs
        .iter()
        .flat_map(|r| r.text().chars().collect::<Vec<_>>())
        .collect();
    let old_len = old_chars.len();
    let (new_chars, prefix, suffix) = match change {
        Change::Text(text) => {
            let new_chars: Vec<char> = text.chars().collect();
            let new_len = new_chars.len();
            let mut prefix = 0;
            while prefix < old_len && prefix < new_len && old_chars[prefix] == new_chars[prefix] {
                prefix += 1;
            }
            let mut suffix = 0;
            while suffix < old_len - prefix
                && suffix < new_len - prefix
                && old_chars[old_len - 1 - suffix] == new_chars[new_len - 1 - suffix]
            {
                suffix += 1;
            }
            (new_chars, prefix, suffix)
        }
        Change::Range { start, end, text } => {
            let start = start.min(old_len);
            let end = end.clamp(start, old_len);
            let mut new_chars = old_chars[..start].to_vec();
            new_chars.extend(text.chars());
            new_chars.extend_from_slice(&old_chars[end..]);
            (new_chars, start, old_len - end)
        }
    };
    let new_len = new_chars.len();
    if formats.is_some_and(|f| f.len() != new_len) {
        return Err("El número de formatos no coincide con el texto.".to_string());
    }
    let deleted = prefix..old_len - suffix;
    let inserted = prefix..new_len - suffix;
    let new_pos = |k: usize| if k < prefix { k } else { k + new_len - old_len };
    let insert_owner = if inserted.is_empty() {
        None
    } else if prefix > 0 {
        Some(owners[prefix - 1])
    } else {
        owners.first().copied()
    };

    let format_for = |pos: usize, run: Option<&RunInfo>| -> Option<FormatTarget> {
        let target = formats?.get(pos)?;
        match run {
            Some(base) => target.diff_against(base),
            None => target.diff_against(&paragraph_base_format(&info)),
        }
    };
    let insert_items = |run: Option<&RunInfo>| -> Vec<Item> {
        inserted
            .clone()
            .map(|p| Item::Char {
                ch: new_chars[p],
                atom: None,
                format: format_for(p, run),
            })
            .collect()
    };

    // 4. Distribute kept, deleted and inserted characters over the runs
    let mut items: Vec<Vec<Item>> = (0..runs.len()).map(|_| Vec::new()).collect();
    let mut dirty = vec![false; runs.len()];
    let mut k = 0usize;
    for (r, run) in runs.iter().enumerate() {
        let info = run.info.as_ref();
        for atom in &run.atoms {
            let chars: Vec<(char, Option<(usize, usize)>)> = match &atom.kind {
                AtomKind::Opaque => {
                    if opaque.keeps(k) {
                        items[r].push(Item::Opaque {
                            first: atom.first,
                            last: atom.last,
                        });
                    } else {
                        dirty[r] = true;
                    }
                    continue;
                }
                AtomKind::Text(t) => t.chars().map(|c| (c, None)).collect(),
                AtomKind::Tab => vec![('\t', Some((atom.first, atom.last)))],
                AtomKind::Break(c) => vec![(*c, Some((atom.first, atom.last)))],
            };
            for (ch, original) in chars {
                if prefix == 0 && k == 0 && insert_owner == Some(r) {
                    items[r].extend(insert_items(info));
                    dirty[r] = true;
                }
                if deleted.contains(&k) {
                    dirty[r] = true;
                } else {
                    let format = format_for(new_pos(k), info);
                    dirty[r] |= format.is_some();
                    items[r].push(Item::Char {
                        ch,
                        atom: original,
                        format,
                    });
                }
                if prefix > 0 && k + 1 == prefix && insert_owner == Some(r) {
                    items[r].extend(insert_items(info));
                    dirty[r] = true;
                }
                k += 1;
            }
        }
    }

    let new_align = align
        .map(normalize_align)
        .filter(|a| *a != normalize_align(&info.align));

    if !dirty.contains(&true)
        && new_align.is_none()
        && (inserted.is_empty() || insert_owner.is_some())
    {
        return Ok(p_xml.to_string());
    }

    // 5. Emit the paragraph
    let raw = |a: usize, b: usize| &p_xml[tokens[a].span.start..tokens[b].span.end];
    let mut out = String::with_capacity(p_xml.len() + 128);
    if p_is_empty_tag {
        let tag = raw(0, 0);
        out.push_str(tag.trim_end_matches("/>").trim_end());
        out.push('>');
    } else {
        out.push_str(raw(0, 0));
    }

    if let (Some(a), None) = (new_align, ppr) {
        out.push_str(&format!(
            "<{ppr}><{jc} {val}=\"{a}\"/></{ppr}>",
            ppr = qualified(&p_prefix, "pPr"),
            jc = qualified(&p_prefix, "jc"),
            val = qualified(&p_prefix, "val"),
        ));
    }

    let mut next_run = 0;
    let mut i = 1;
    while i < content_end {
        if let (Some(a), Some((ps, pe))) = (new_align, ppr) {
            if i == ps {
                out.push_str(&rebuild_ppr_with_jc(&tokens, p_xml, ps, pe, a));
                i = pe + 1;
                continue;
            }
        }
        if next_run < runs.len() && runs[next_run].start == i {
            let run = &runs[next_run];
            if dirty[next_run] {
                emit_run(&mut out, &tokens, p_xml, run, &items[next_run]);
            } else {
                out.push_str(raw(run.start, run.end));
            }
            i = run.end + 1;
            next_run += 1;
            continue;
        }
        out.push_str(raw(i, i));
        i += 1;
    }

    // Paragraph without any text: inserted text goes into a new run that inherits the
    // paragraph mark formatting, like Word does when typing into an empty paragraph
    if !inserted.is_empty() && insert_owner.is_none() {
        let run_items = insert_items(None);
        let base_rpr = ppr.and_then(|(ps, pe)| paragraph_mark_rpr(&tokens, p_xml, ps, pe));
        emit_new_run(&mut out, &p_prefix, base_rpr, &run_items);
    }

    if p_is_empty_tag {
        out.push_str(&format!("</{}>", p_name));
    } else {
        out.push_str(raw(tokens.len() - 1, tokens.len() - 1));
    }
    Ok(out)
}

fn unsupported() -> String {
    "El párrafo contiene contenido que el editor aún no soporta; no se modificó.".to_string()
}

/// Formatting a new run inherits in a paragraph that has no text yet
fn paragraph_base_format(info: &ParagraphInfo) -> RunInfo {
    RunInfo {
        text: String::new(),
        bold: info.bold,
        italic: info.italic,
        underline: false,
        color: info.color.clone(),
        font_size: info.font_size,
        font_family: info.font_family.clone(),
        ..Default::default()
    }
}

/// Children of an element (`first..=last`) as (local name, raw xml), skipping whitespace
fn children(tokens: &[Token], xml: &str, first: usize, last: usize) -> Vec<(String, String)> {
    let mut out = Vec::new();
    if first == last {
        return out;
    }
    let mut j = first + 1;
    while j < last {
        let end = element_end(tokens, j);
        if let Some(name) = element_name(&tokens[j]) {
            out.push((
                local_name_of(name).to_string(),
                xml[tokens[j].span.start..tokens[end].span.end].to_string(),
            ));
        }
        j = end + 1;
    }
    out
}

/// Stable-sorts children into schema order; unknown elements stay after their predecessor
fn sort_children(children: &mut Vec<(String, String)>, order: &[&str]) {
    let mut last_known = 0;
    let mut keyed: Vec<(usize, (String, String))> = children
        .drain(..)
        .map(|c| {
            if let Some(pos) = order.iter().position(|o| *o == c.0) {
                last_known = pos;
            }
            (last_known, c)
        })
        .collect();
    keyed.sort_by_key(|(k, _)| *k);
    children.extend(keyed.into_iter().map(|(_, c)| c));
}

fn open_tag_of(tokens: &[Token], xml: &str, first: usize, last: usize) -> String {
    let tag = &xml[tokens[first].span.clone()];
    if first == last {
        format!("{}>", tag.trim_end_matches("/>").trim_end())
    } else {
        tag.to_string()
    }
}

fn rebuild_ppr_with_jc(
    tokens: &[Token],
    xml: &str,
    first: usize,
    last: usize,
    align: &str,
) -> String {
    let name = element_name(&tokens[first]).unwrap_or("w:pPr");
    let prefix = prefix_of(name);
    let mut kids = children(tokens, xml, first, last);
    kids.retain(|(n, _)| n != "jc");
    kids.push((
        "jc".to_string(),
        format!(
            "<{} {}=\"{}\"/>",
            qualified(&prefix, "jc"),
            qualified(&prefix, "val"),
            align
        ),
    ));
    sort_children(&mut kids, PPR_ORDER);
    let body: String = kids.into_iter().map(|(_, x)| x).collect();
    format!(
        "{}{}</{}>",
        open_tag_of(tokens, xml, first, last),
        body,
        name
    )
}

/// The `w:rPr` inside `w:pPr` (paragraph mark formatting) as a list of children
fn paragraph_mark_rpr(
    tokens: &[Token],
    xml: &str,
    first: usize,
    last: usize,
) -> Option<Vec<(String, String)>> {
    let mut j = first + 1;
    while j < last {
        let end = element_end(tokens, j);
        if is_element(&tokens[j], "rPr") {
            let mut kids = children(tokens, xml, j, end);
            kids.retain(|(n, _)| {
                n != "ins" && n != "del" && n != "rPrChange" && n != "moveFrom" && n != "moveTo"
            });
            return Some(kids);
        }
        j = end + 1;
    }
    None
}

/// Applies a formatting diff to rPr children, keeping every property the editor doesn't model
fn patch_rpr(kids: &mut Vec<(String, String)>, prefix: &str, diff: &FormatTarget) {
    let el = |local: &str, attrs: &str| format!("<{}{}/>", qualified(prefix, local), attrs);
    let val = |v: &str| format!(" {}=\"{}\"", qualified(prefix, "val"), escape_attr(v));
    let set = |kids: &mut Vec<(String, String)>, local: &str, xml: Option<String>| {
        kids.retain(|(n, _)| n != local);
        if let Some(x) = xml {
            kids.push((local.to_string(), x));
        }
    };

    if diff.clear {
        kids.retain(|(n, _)| !CLEARED_RPR.contains(&n.as_str()));
    }
    if let Some(b) = diff.bold {
        set(
            kids,
            "b",
            Some(if b { el("b", "") } else { el("b", &val("0")) }),
        );
    }
    if let Some(i) = diff.italic {
        set(
            kids,
            "i",
            Some(if i { el("i", "") } else { el("i", &val("0")) }),
        );
    }
    if let Some(u) = diff.underline {
        set(
            kids,
            "u",
            Some(el("u", &val(if u { "single" } else { "none" }))),
        );
    }
    if let Some(c) = &diff.color {
        set(
            kids,
            "color",
            if c.is_empty() {
                None
            } else {
                Some(el("color", &val(c)))
            },
        );
    }
    if let Some(sz) = diff.font_size {
        set(
            kids,
            "sz",
            Some(el("sz", &val(&((sz * 2.0).round() as i64).to_string()))),
        );
    }
    if let Some(fam) = &diff.font_family {
        let f = escape_attr(fam);
        let attrs = format!(
            " {}=\"{f}\" {}=\"{f}\"",
            qualified(prefix, "ascii"),
            qualified(prefix, "hAnsi")
        );
        set(kids, "rFonts", Some(el("rFonts", &attrs)));
    }
    if let Some(on) = diff.strike {
        kids.retain(|(n, _)| n != "dstrike");
        set(
            kids,
            "strike",
            Some(if on {
                el("strike", "")
            } else {
                el("strike", &val("0"))
            }),
        );
    }
    if let Some(v) = &diff.vert_align {
        set(
            kids,
            "vertAlign",
            if v.is_empty() {
                None
            } else {
                Some(el("vertAlign", &val(v)))
            },
        );
    }
    if let Some(h) = &diff.highlight {
        set(
            kids,
            "highlight",
            if h.is_empty() {
                None
            } else {
                Some(el("highlight", &val(highlight_name(h))))
            },
        );
    }
    sort_children(kids, RPR_ORDER);
}

fn emit_run(out: &mut String, tokens: &[Token], xml: &str, run: &RunModel, items: &[Item]) {
    if items.is_empty() {
        // Every character of this run was deleted and it held nothing else
        return;
    }
    let run_name = element_name(&tokens[run.start]).unwrap_or("w:r");
    let prefix = prefix_of(run_name);
    let open = &xml[tokens[run.start].span.clone()];
    let close = format!("</{}>", run_name);
    let original_rpr = run
        .rpr
        .map(|(a, b)| &xml[tokens[a].span.start..tokens[b].span.end]);

    for group in group_items(items) {
        out.push_str(open);
        match group_format(group) {
            None => {
                if let Some(rpr) = original_rpr {
                    out.push_str(rpr);
                }
            }
            Some(diff) => {
                let mut kids = run
                    .rpr
                    .map(|(a, b)| children(tokens, xml, a, b))
                    .unwrap_or_default();
                patch_rpr(&mut kids, &prefix, diff);
                let rpr_open = run
                    .rpr
                    .map(|(a, b)| open_tag_of(tokens, xml, a, b))
                    .unwrap_or_else(|| format!("<{}>", qualified(&prefix, "rPr")));
                write_rpr(out, &prefix, &rpr_open, &kids);
            }
        }
        write_items(out, &prefix, group, |first, last| {
            &xml[tokens[first].span.start..tokens[last].span.end]
        });
        out.push_str(&close);
    }
}

fn emit_new_run(
    out: &mut String,
    prefix: &str,
    base_rpr: Option<Vec<(String, String)>>,
    items: &[Item],
) {
    for group in group_items(items) {
        out.push_str(&format!("<{}>", qualified(prefix, "r")));
        let mut kids = base_rpr.clone().unwrap_or_default();
        if let Some(diff) = group_format(group) {
            patch_rpr(&mut kids, prefix, diff);
        }
        write_rpr(
            out,
            prefix,
            &format!("<{}>", qualified(prefix, "rPr")),
            &kids,
        );
        write_items(out, prefix, group, |_, _| "");
        out.push_str(&format!("</{}>", qualified(prefix, "r")));
    }
}

fn write_rpr(out: &mut String, prefix: &str, open: &str, kids: &[(String, String)]) {
    if kids.is_empty() {
        return;
    }
    out.push_str(open);
    for (_, x) in kids {
        out.push_str(x);
    }
    out.push_str(&format!("</{}>", qualified(prefix, "rPr")));
}

/// Splits items into consecutive groups sharing the same formatting diff
fn group_items(items: &[Item]) -> Vec<&[Item]> {
    let mut groups = Vec::new();
    let mut start = 0;
    let mut current: Option<&Option<FormatTarget>> = None;
    for (idx, item) in items.iter().enumerate() {
        if let Item::Char { format, .. } = item {
            match current {
                Some(c) if c != format => {
                    groups.push(&items[start..idx]);
                    start = idx;
                    current = Some(format);
                }
                None => current = Some(format),
                _ => {}
            }
        }
    }
    if start < items.len() {
        groups.push(&items[start..]);
    }
    groups
}

fn group_format(group: &[Item]) -> Option<&FormatTarget> {
    group.iter().find_map(|item| match item {
        Item::Char { format, .. } => Some(format.as_ref()),
        _ => None,
    })?
}

fn write_items<'x>(
    out: &mut String,
    prefix: &str,
    group: &[Item],
    raw: impl Fn(usize, usize) -> &'x str,
) {
    let mut pending = String::new();
    let flush = |out: &mut String, pending: &mut String| {
        if !pending.is_empty() {
            let t = qualified(prefix, "t");
            out.push_str(&format!(
                "<{t} xml:space=\"preserve\">{}</{t}>",
                escape_text(pending)
            ));
            pending.clear();
        }
    };
    for item in group {
        match item {
            Item::Char {
                atom: Some((first, last)),
                ..
            } => {
                flush(out, &mut pending);
                out.push_str(raw(*first, *last));
            }
            Item::Char { ch: '\t', .. } => {
                flush(out, &mut pending);
                out.push_str(&format!("<{}/>", qualified(prefix, "tab")));
            }
            Item::Char { ch: '\n', .. } => {
                flush(out, &mut pending);
                out.push_str(&format!("<{}/>", qualified(prefix, "br")));
            }
            Item::Char { ch: PAGE_BREAK, .. } => {
                flush(out, &mut pending);
                out.push_str(&format!(
                    "<{} {}=\"page\"/>",
                    qualified(prefix, "br"),
                    qualified(prefix, "type")
                ));
            }
            Item::Char { ch, .. } => pending.push(*ch),
            Item::Opaque { first, last } => {
                flush(out, &mut pending);
                out.push_str(raw(*first, *last));
            }
        }
    }
    flush(out, &mut pending);
}

// ---------- Tracked changes ----------

/// Author and date of the tracked changes the editor writes
pub struct RevisionStamp<'a> {
    pub author: &'a str,
    pub date: &'a str,
}

impl RevisionStamp<'_> {
    /// ` w:id=".." w:author=".." w:date=".."` with the document's prefix
    fn attrs(&self, prefix: &str, id: u64) -> String {
        format!(
            " {}=\"{}\" {}=\"{}\" {}=\"{}\"",
            qualified(prefix, "id"),
            id,
            qualified(prefix, "author"),
            escape_attr(self.author),
            qualified(prefix, "date"),
            escape_attr(self.date)
        )
    }
}

fn attr_of(tok: &Token, local: &str) -> Option<String> {
    match &tok.ev {
        Event::Start(e) | Event::Empty(e) => ooxml_core::xml::get_attr_value(e, local),
        _ => None,
    }
}

fn is_revision_wrapper(tok: &Token) -> bool {
    ["ins", "del", "moveFrom", "moveTo"]
        .iter()
        .any(|w| is_element(tok, w))
}

/// A run of a paragraph edited with tracked changes, with its place among revisions
struct TrackedRun {
    model: RunModel,
    /// Inside a deletion or a move source: not part of the text
    removed: bool,
    /// Inside an insertion of the stamp's author: deleting it removes it for good and typing
    /// next to it extends it, as Word does with your own changes
    own: bool,
    /// Its direct parent is another author's insertion (or move target): tokens (open, close)
    parent: Option<(usize, usize)>,
}

#[derive(Clone, Copy, PartialEq)]
enum Fate {
    Keep,
    /// Marked as deleted
    Delete,
    /// Removed for good (the stamp's own insertion)
    Drop,
}

enum Piece {
    Run { fate: Fate, items: Vec<PieceItem> },
    Insert,
}

enum PieceItem {
    Text(String),
    Raw(usize, usize),
}

/// Replaces the characters `start..end` of the paragraph text with `text`, recording the change
/// as Word's track changes do: the old text stays as a deletion (`w:del`/`w:delText`) and the
/// new one goes into an insertion (`w:ins`). Text the stamp's author inserted earlier is edited
/// in place instead. `next_id` hands out unused `w:id` values.
pub fn track_edit_range(
    p_xml: &str,
    styles: &StyleSheet,
    start: usize,
    end: usize,
    text: &str,
    stamp: &RevisionStamp,
    next_id: &mut dyn FnMut() -> u64,
) -> Result<String, String> {
    let tokens = tokenize(p_xml)?;
    let p_is_empty_tag = match tokens.first().map(|t| &t.ev) {
        Some(Event::Start(e)) if tag_is(e.name().as_ref(), "p") => false,
        Some(Event::Empty(e)) if tag_is(e.name().as_ref(), "p") => true,
        _ => return Err("El fragmento no es un párrafo.".to_string()),
    };
    let p_name = element_name(&tokens[0]).unwrap_or("w:p");
    let prefix = prefix_of(p_name);
    let content_end = if p_is_empty_tag { 1 } else { tokens.len() - 1 };

    // 1. Runs, with the revisions around them
    let mut runs: Vec<TrackedRun> = Vec::new();
    let mut ppr: Option<(usize, usize)> = None;
    let mut open: Vec<(usize, usize)> = Vec::new();
    let mut i = 1;
    while i < content_end {
        while open.last().is_some_and(|&(_, close)| i > close) {
            open.pop();
        }
        let Some(name) = element_name(&tokens[i]) else {
            i += 1;
            continue;
        };
        let last = element_end(&tokens, i);
        if tag_is(name, "pPr") && ppr.is_none() && runs.is_empty() {
            ppr = Some((i, last));
            i = last + 1;
            continue;
        }
        if tag_is(name, "r") {
            let wrappers: Vec<usize> = open
                .iter()
                .map(|&(o, _)| o)
                .filter(|&o| is_revision_wrapper(&tokens[o]))
                .collect();
            let removed = wrappers
                .iter()
                .any(|&o| is_element(&tokens[o], "del") || is_element(&tokens[o], "moveFrom"));
            let own = wrappers.last().is_some_and(|&o| {
                is_element(&tokens[o], "ins")
                    && attr_of(&tokens[o], "author").as_deref() == Some(stamp.author)
            });
            let parent = open.last().copied().filter(|&(o, _)| {
                !own && (is_element(&tokens[o], "ins") || is_element(&tokens[o], "moveTo"))
            });
            runs.push(TrackedRun {
                model: parse_run(&tokens, i, last, removed)?,
                removed,
                own,
                parent,
            });
            i = last + 1;
            continue;
        }
        if matches!(tokens[i].ev, Event::Start(_)) {
            open.push((i, last));
        }
        i += 1;
    }

    // 2. The parser must see the same text, or positions would not match what the user sees
    let info = parse_paragraph_fragment(p_xml, styles);
    let visible: String = runs
        .iter()
        .filter(|r| !r.removed)
        .map(|r| r.model.text())
        .collect();
    let parsed: String = info.runs.iter().map(|r| r.text.as_str()).collect();
    if visible != parsed {
        return Err(unsupported());
    }

    let mut owners: Vec<usize> = Vec::new();
    for (r, run) in runs.iter().enumerate() {
        if !run.removed {
            owners.extend(std::iter::repeat_n(r, run.model.text().chars().count()));
        }
    }
    let len = owners.len();
    let start = start.min(len);
    let end = end.clamp(start, len);
    if start == end && text.is_empty() {
        return Ok(p_xml.to_string());
    }
    let own = |k: usize| runs[owners[k]].own;
    if (start..end).all(own) && (text.is_empty() || (start > 0 && own(start - 1))) {
        // Only the author's own insertion changes: edit it like untracked text
        return edit_paragraph_range(p_xml, styles, start, end, text);
    }

    // 3. The new text: formatted like the first selected character (or the one before the
    // caret), placed right after the deleted text, or before the first character at the start
    let format_run = if start < end {
        Some(owners[start])
    } else if start > 0 {
        Some(owners[start - 1])
    } else {
        owners.first().copied()
    };
    let base_rpr = match format_run {
        Some(r) => runs[r].model.rpr.map(|(a, b)| {
            let mut kids = children(&tokens, p_xml, a, b);
            kids.retain(|(n, _)| {
                !matches!(
                    n.as_str(),
                    "ins" | "del" | "moveFrom" | "moveTo" | "rPrChange"
                )
            });
            kids
        }),
        None => ppr.and_then(|(ps, pe)| paragraph_mark_rpr(&tokens, p_xml, ps, pe)),
    };
    let mut new_run = String::new();
    if !text.is_empty() {
        let items: Vec<Item> = text
            .chars()
            .map(|ch| Item::Char {
                ch,
                atom: None,
                format: None,
            })
            .collect();
        emit_new_run(&mut new_run, &prefix, base_rpr, &items);
    }
    // (character, after it?)
    let anchor = if text.is_empty() {
        None
    } else if end > 0 {
        Some((end - 1, true))
    } else if len > 0 {
        Some((0, false))
    } else {
        None
    };

    // 4. Split each touched run into pieces that are kept, deleted or dropped
    let mut pieces: Vec<Option<Vec<Piece>>> = Vec::with_capacity(runs.len());
    let mut k = 0usize;
    for run in &runs {
        if run.removed {
            pieces.push(None);
            continue;
        }
        let mut list: Vec<Piece> = Vec::new();
        let mut touched = false;
        let push = |list: &mut Vec<Piece>, fate: Fate, item: PieceItem| {
            if let Some(Piece::Run { fate: f, items }) = list.last_mut() {
                if *f == fate {
                    match (items.last_mut(), item) {
                        (Some(PieceItem::Text(t)), PieceItem::Text(n)) => t.push_str(&n),
                        (_, item) => items.push(item),
                    }
                    return;
                }
            }
            list.push(Piece::Run {
                fate,
                items: vec![item],
            });
        };
        let fate = |k: usize| {
            if (start..end).contains(&k) {
                if run.own {
                    Fate::Drop
                } else {
                    Fate::Delete
                }
            } else {
                Fate::Keep
            }
        };
        for atom in &run.model.atoms {
            let chars: Vec<PieceItem> = match &atom.kind {
                AtomKind::Opaque => {
                    push(&mut list, Fate::Keep, PieceItem::Raw(atom.first, atom.last));
                    continue;
                }
                AtomKind::Text(t) => t.chars().map(|c| PieceItem::Text(c.to_string())).collect(),
                AtomKind::Tab | AtomKind::Break(_) => vec![PieceItem::Raw(atom.first, atom.last)],
            };
            for item in chars {
                if anchor == Some((k, false)) {
                    list.push(Piece::Insert);
                    touched = true;
                }
                let f = fate(k);
                touched |= f != Fate::Keep;
                push(&mut list, f, item);
                if anchor == Some((k, true)) {
                    list.push(Piece::Insert);
                    touched = true;
                }
                k += 1;
            }
        }
        pieces.push(touched.then_some(list));
    }

    // 5. Emit the paragraph
    let raw = |a: usize, b: usize| &p_xml[tokens[a].span.start..tokens[b].span.end];
    let del = qualified(&prefix, "del");
    let ins = qualified(&prefix, "ins");
    let mut out = String::with_capacity(p_xml.len() + 256);
    if p_is_empty_tag {
        out.push_str(raw(0, 0).trim_end_matches("/>").trim_end());
        out.push('>');
    } else {
        out.push_str(raw(0, 0));
    }
    let mut del_open = false;
    let close_del = |out: &mut String, del_open: &mut bool| {
        if *del_open {
            out.push_str(&format!("</{}>", del));
            *del_open = false;
        }
    };
    let insertion = |out: &mut String, next_id: &mut dyn FnMut() -> u64| {
        out.push_str(&format!(
            "<{}{}>{}</{}>",
            ins,
            stamp.attrs(&prefix, next_id()),
            new_run,
            ins
        ));
    };

    let mut next_run = 0;
    let mut i = 1;
    while i < content_end {
        if next_run < runs.len() && runs[next_run].model.start == i {
            let run = &runs[next_run];
            let model = &run.model;
            match &pieces[next_run] {
                None => {
                    close_del(&mut out, &mut del_open);
                    out.push_str(raw(model.start, model.end));
                }
                Some(list) => {
                    let run_name = element_name(&tokens[model.start]).unwrap_or("w:r");
                    let run_prefix = prefix_of(run_name);
                    let rpr = model.rpr.map(|(a, b)| raw(a, b)).unwrap_or("");
                    for piece in list {
                        match piece {
                            Piece::Insert => {
                                close_del(&mut out, &mut del_open);
                                if run.own {
                                    out.push_str(&new_run);
                                } else if let Some((o, c)) = run.parent {
                                    // Another author's insertion is split around the new one
                                    out.push_str(raw(c, c));
                                    insertion(&mut out, next_id);
                                    out.push_str(raw(o, o));
                                } else {
                                    insertion(&mut out, next_id);
                                }
                            }
                            Piece::Run {
                                fate: Fate::Drop, ..
                            } => {}
                            Piece::Run { fate, items } => {
                                let text_tag = if *fate == Fate::Delete {
                                    if !del_open {
                                        out.push_str(&format!(
                                            "<{}{}>",
                                            del,
                                            stamp.attrs(&prefix, next_id())
                                        ));
                                        del_open = true;
                                    }
                                    qualified(&run_prefix, "delText")
                                } else {
                                    close_del(&mut out, &mut del_open);
                                    qualified(&run_prefix, "t")
                                };
                                out.push_str(raw(model.start, model.start));
                                out.push_str(rpr);
                                for item in items {
                                    match item {
                                        PieceItem::Text(t) => out.push_str(&format!(
                                            "<{text_tag} xml:space=\"preserve\">{}</{text_tag}>",
                                            escape_text(t)
                                        )),
                                        PieceItem::Raw(a, b) => out.push_str(raw(*a, *b)),
                                    }
                                }
                                out.push_str(&format!("</{}>", run_name));
                            }
                        }
                    }
                }
            }
            i = model.end + 1;
            next_run += 1;
            continue;
        }
        close_del(&mut out, &mut del_open);
        out.push_str(raw(i, i));
        i += 1;
    }
    close_del(&mut out, &mut del_open);
    if anchor.is_none() && !text.is_empty() {
        // No visible text to attach to: the insertion ends the paragraph
        insertion(&mut out, next_id);
    }
    if p_is_empty_tag {
        out.push_str(&format!("</{}>", p_name));
    } else {
        out.push_str(raw(tokens.len() - 1, tokens.len() - 1));
    }
    drop_empty_revisions(&out)
}

/// The tracked changes on a paragraph's mark: (`"ins"` or `"del"`, author, element)
pub fn paragraph_mark_revisions(p_xml: &str) -> Result<Vec<(String, String, String)>, String> {
    let tokens = tokenize(p_xml)?;
    let mut found = Vec::new();
    let Some((a, b)) = mark_rpr_span(&tokens) else {
        return Ok(found);
    };
    let mut j = a + 1;
    while j < b {
        let last = element_end(&tokens, j);
        for kind in ["ins", "del"] {
            if is_element(&tokens[j], kind) {
                let author = attr_of(&tokens[j], "author").unwrap_or_default();
                let element = p_xml[tokens[j].span.start..tokens[last].span.end].to_string();
                found.push((kind.to_string(), author, element));
            }
        }
        j = last + 1;
    }
    Ok(found)
}

/// Tokens (open, close) of the paragraph mark's `w:rPr` (inside `w:pPr`)
fn mark_rpr_span(tokens: &[Token]) -> Option<(usize, usize)> {
    if !matches!(tokens.first()?.ev, Event::Start(_)) {
        return None;
    }
    let mut i = 1;
    while i < tokens.len() - 1 {
        if element_name(&tokens[i]).is_some() {
            if !is_element(&tokens[i], "pPr") {
                return None;
            }
            let ppr_end = element_end(tokens, i);
            let mut j = i + 1;
            while j < ppr_end {
                let last = element_end(tokens, j);
                if is_element(&tokens[j], "rPr") {
                    return Some((j, last));
                }
                j = last + 1;
            }
            return None;
        }
        i += 1;
    }
    None
}

/// The element that marks a paragraph mark as inserted or deleted (`kind`)
pub fn mark_revision_element(kind: &str, stamp: &RevisionStamp, id: u64) -> String {
    format!("<w:{}{}/>", kind, stamp.attrs("w", id))
}

/// Puts a tracked change on the paragraph mark (`Some((kind, element))`, see
/// `mark_revision_element`; one of the other kind stays) or clears both (`None`), keeping the
/// mark's formatting
pub fn set_paragraph_mark_revision(
    p_xml: &str,
    change: Option<(&str, &str)>,
) -> Result<String, String> {
    let tokens = tokenize(p_xml)?;
    let prefix = prefix_of(element_name(tokens.first().ok_or("Párrafo vacío")?).unwrap_or("w:p"));
    let (open, mut kids) = match mark_rpr_span(&tokens) {
        Some((a, b)) => (
            open_tag_of(&tokens, p_xml, a, b),
            children(&tokens, p_xml, a, b),
        ),
        None => (format!("<{}>", qualified(&prefix, "rPr")), Vec::new()),
    };
    let had = kids.iter().any(|(n, _)| n == "ins" || n == "del");
    if !had && change.is_none() {
        return Ok(p_xml.to_string());
    }
    match change {
        // A mark can be inserted by one author and deleted by another: `ins` comes first
        Some((kind, element)) => {
            kids.retain(|(n, _)| n != kind);
            let at = if kind == "del" {
                kids.iter()
                    .position(|(n, _)| n != "ins")
                    .unwrap_or(kids.len())
            } else {
                0
            };
            kids.insert(at, (kind.to_string(), element.to_string()));
        }
        None => kids.retain(|(n, _)| n != "ins" && n != "del"),
    }
    let element = (!kids.is_empty()).then(|| {
        format!(
            "{}{}</{}>",
            open,
            kids.into_iter().map(|(_, x)| x).collect::<String>(),
            qualified(&prefix, "rPr")
        )
    });
    set_paragraph_property(p_xml, "rPr", element.as_deref())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn plain(text: &str) -> String {
        text.to_string()
    }

    fn formats_for(runs: &[(&str, bool)]) -> (String, Vec<FormatTarget>) {
        let text: String = runs.iter().map(|(t, _)| *t).collect();
        let formats = runs
            .iter()
            .flat_map(|(t, bold)| {
                std::iter::repeat_n(
                    FormatTarget {
                        bold: Some(*bold),
                        ..Default::default()
                    },
                    t.chars().count(),
                )
            })
            .collect();
        (text, formats)
    }

    #[test]
    fn test_noop_edit_is_byte_identical() {
        let p = r#"<w:p w:rsidR="00A1"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Hola</w:t></w:r></w:p>"#;
        assert_eq!(
            edit_paragraph(p, &StyleSheet::default(), "Hola", None, Some("center")).unwrap(),
            p
        );
    }

    #[test]
    fn test_typing_preserves_hyperlink_and_run_properties() {
        let link = r#"<w:hyperlink r:id="rId5"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>enlace</w:t></w:r></w:hyperlink>"#;
        let tail = r#"<w:r><w:t xml:space="preserve"> final</w:t></w:r>"#;
        let p = format!(
            r#"<w:p><w:r><w:rPr><w:highlight w:val="yellow"/><w:lang w:val="es-CO"/></w:rPr><w:t xml:space="preserve">Hola </w:t></w:r>{link}{tail}</w:p>"#
        );
        let out = edit_paragraph(
            &p,
            &StyleSheet::default(),
            &plain("Hola mundo enlace final"),
            None,
            None,
        )
        .unwrap();
        assert!(out.contains(r#"<w:rPr><w:highlight w:val="yellow"/><w:lang w:val="es-CO"/></w:rPr><w:t xml:space="preserve">Hola mundo </w:t>"#), "{}", out);
        assert!(out.contains(link), "hyperlink must be untouched: {}", out);
        assert!(
            out.contains(tail),
            "untouched runs are copied verbatim: {}",
            out
        );
        assert_eq!(
            parse_paragraph_fragment(&out, &StyleSheet::default()).text,
            "Hola mundo enlace final"
        );
    }

    #[test]
    fn test_drawing_keeps_its_position() {
        let drawing = r#"<w:r><w:drawing><wp:inline><a:graphic/></wp:inline></w:drawing></w:r>"#;
        let p = format!(
            r#"<w:p><w:r><w:t>Antes</w:t></w:r>{drawing}<w:r><w:t>Después</w:t></w:r></w:p>"#
        );
        let out = edit_paragraph(&p, &StyleSheet::default(), "AhoraDespués", None, None).unwrap();
        let expected = format!(
            r#"<w:p><w:r><w:t xml:space="preserve">Ahora</w:t></w:r>{drawing}<w:r><w:t>Después</w:t></w:r></w:p>"#
        );
        assert_eq!(out, expected);
    }

    #[test]
    fn test_bold_one_word_splits_run_and_keeps_rpr_order() {
        let p = r#"<w:p><w:r><w:rPr><w:highlight w:val="cyan"/><w:lang w:val="es-ES"/></w:rPr><w:t>uno dos tres</w:t></w:r></w:p>"#;
        let (text, formats) = formats_for(&[("uno ", false), ("dos", true), (" tres", false)]);
        let out = edit_paragraph(p, &StyleSheet::default(), &text, Some(&formats), None).unwrap();
        assert!(out.contains(r#"<w:rPr><w:b/><w:highlight w:val="cyan"/><w:lang w:val="es-ES"/></w:rPr><w:t xml:space="preserve">dos</w:t>"#), "{}", out);
        let info = parse_paragraph_fragment(&out, &StyleSheet::default());
        let bold: Vec<(&str, bool)> = info
            .runs
            .iter()
            .map(|r| (r.text.as_str(), r.bold))
            .collect();
        assert_eq!(bold, vec![("uno ", false), ("dos", true), (" tres", false)]);
    }

    #[test]
    fn test_strike_script_and_highlight_round_trip() {
        let p =
            r#"<w:p><w:r><w:rPr><w:lang w:val="es-ES"/></w:rPr><w:t>H2O y E=mc2</w:t></w:r></w:p>"#;
        let styles = StyleSheet::default();
        let info = parse_paragraph_fragment(p, &styles);
        let mut runs = vec![info.runs[0].clone(); 3];
        runs[0].text = "H".into();
        runs[1].text = "2".into();
        runs[1].vert_align = Some("subscript".into());
        runs[2].text = "O y E=mc2".into();
        runs[2].strike = true;
        runs[2].highlight = Some("FFF200".into()); // closest Word color: yellow
        let text: String = runs.iter().map(|r| r.text.as_str()).collect();
        let formats: Vec<FormatTarget> = runs
            .iter()
            .flat_map(|r| std::iter::repeat_n(FormatTarget::from_run(r), r.text.chars().count()))
            .collect();
        let out = edit_paragraph(p, &styles, &text, Some(&formats), None).unwrap();
        // Schema order: vertAlign goes before lang
        assert!(
            out.contains(
                r#"<w:rPr><w:vertAlign w:val="subscript"/><w:lang w:val="es-ES"/></w:rPr>"#
            ),
            "{}",
            out
        );
        assert!(
            out.contains(r#"<w:strike/>"#) && out.contains(r#"<w:highlight w:val="yellow"/>"#),
            "{}",
            out
        );

        let back = parse_paragraph_fragment(&out, &styles);
        let got: Vec<(&str, bool, Option<&str>, Option<&str>)> = back
            .runs
            .iter()
            .map(|r| {
                (
                    r.text.as_str(),
                    r.strike,
                    r.vert_align.as_deref(),
                    r.highlight.as_deref(),
                )
            })
            .collect();
        assert_eq!(
            got,
            vec![
                ("H", false, None, None),
                ("2", false, Some("subscript"), None),
                ("O y E=mc2", true, None, Some("FFFF00"))
            ]
        );

        // Clearing them removes the elements (strike is switched off explicitly, as Word does)
        let cleared: Vec<FormatTarget> = back
            .runs
            .iter()
            .flat_map(|r| {
                let plain = RunInfo {
                    strike: false,
                    vert_align: None,
                    highlight: None,
                    ..r.clone()
                };
                std::iter::repeat_n(FormatTarget::from_run(&plain), r.text.chars().count())
            })
            .collect();
        let out = edit_paragraph(&out, &styles, &text, Some(&cleared), None).unwrap();
        assert!(
            !out.contains("vertAlign") && !out.contains("highlight"),
            "{}",
            out
        );
        assert!(parse_paragraph_fragment(&out, &styles)
            .runs
            .iter()
            .all(|r| !r.strike));
    }

    #[test]
    fn test_font_size_not_lost_when_editor_omits_it() {
        let p = r#"<w:p><w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="28"/></w:rPr><w:t>Título</w:t></w:r></w:p>"#;
        let run = RunInfo {
            text: "Título nuevo".into(),
            ..Default::default()
        };
        let formats = vec![FormatTarget::from_run(&run); run.text.chars().count()];
        let out =
            edit_paragraph(p, &StyleSheet::default(), &run.text, Some(&formats), None).unwrap();
        assert!(
            out.contains(r#"<w:sz w:val="28"/>"#) && out.contains("Georgia"),
            "{}",
            out
        );
    }

    #[test]
    fn test_fields_survive_edits_outside_them() {
        let field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let p = format!(r#"<w:p><w:r><w:t xml:space="preserve">Página </w:t></w:r>{field}</w:p>"#);
        let out = edit_paragraph(&p, &StyleSheet::default(), "Pág. 3", None, None).unwrap();
        assert!(out.contains(field), "{}", out);
        assert_eq!(
            parse_paragraph_fragment(&out, &StyleSheet::default()).text,
            "Pág. 3"
        );
    }

    #[test]
    fn test_delete_across_runs() {
        let p = r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>AB</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>CD</w:t></w:r></w:p>"#;
        let out = edit_paragraph(p, &StyleSheet::default(), "AD", None, None).unwrap();
        let runs = parse_paragraph_fragment(&out, &StyleSheet::default()).runs;
        assert_eq!(runs.len(), 2);
        assert_eq!((runs[0].text.as_str(), runs[0].bold), ("A", true));
        assert_eq!((runs[1].text.as_str(), runs[1].italic), ("D", true));
    }

    #[test]
    fn test_tabs_and_breaks_keep_original_markup() {
        let p = r#"<w:p><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br w:type="page"/><w:t>c</w:t></w:r></w:p>"#;
        let text = format!("a\tb{}cX", PAGE_BREAK);
        let out = edit_paragraph(p, &StyleSheet::default(), &text, None, None).unwrap();
        assert!(
            out.contains(r#"<w:tab/>"#) && out.contains(r#"<w:br w:type="page"/>"#),
            "{}",
            out
        );
        assert_eq!(
            parse_paragraph_fragment(&out, &StyleSheet::default()).text,
            text
        );
    }

    #[test]
    fn test_inserting_page_break_writes_typed_br() {
        let p = r#"<w:p><w:r><w:t>uno dos</w:t></w:r></w:p>"#;
        let text = format!("uno{}dos", PAGE_BREAK);
        let out = edit_paragraph(p, &StyleSheet::default(), &text, None, None).unwrap();
        assert!(out.contains(r#"<w:br w:type="page"/>"#), "{}", out);
        assert_eq!(
            parse_paragraph_fragment(&out, &StyleSheet::default()).text,
            text
        );
    }

    #[test]
    fn test_typing_into_empty_paragraph_uses_paragraph_mark_format() {
        let p = r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:color w:val="1F6F6B"/></w:rPr></w:pPr></w:p>"#;
        let out = edit_paragraph(p, &StyleSheet::default(), "Nuevo", None, None).unwrap();
        assert!(out.contains(r#"<w:r><w:rPr><w:color w:val="1F6F6B"/></w:rPr><w:t xml:space="preserve">Nuevo</w:t></w:r></w:p>"#), "{}", out);

        let out =
            edit_paragraph("<w:p/>", &StyleSheet::default(), "x", None, Some("center")).unwrap();
        assert_eq!(
            out,
            r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">x</w:t></w:r></w:p>"#
        );
    }

    #[test]
    fn test_alignment_inserted_in_schema_order() {
        let p = r#"<w:p><w:pPr><w:pStyle w:val="Normal"/><w:spacing w:after="120"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#;
        let out = edit_paragraph(p, &StyleSheet::default(), "x", None, Some("both")).unwrap();
        assert!(out.contains(r#"<w:spacing w:after="120"/><w:jc w:val="both"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r>"#), "{}", out);
    }

    #[test]
    fn test_text_box_paragraphs_do_not_shift_indices() {
        let xml = r#"<w:document><w:body><w:p><w:r><w:t>uno</w:t></w:r><w:r><w:drawing><wps:txbx><w:txbxContent><w:p><w:r><w:t>caja</w:t></w:r></w:p><w:p/></w:txbxContent></wps:txbx></w:drawing></w:r></w:p><w:p/><w:p><w:r><w:t>tres</w:t></w:r></w:p></w:body></w:document>"#;
        let ranges = body_paragraph_ranges(xml).unwrap();
        let parsed = crate::docx_parser::parse_document_elements(xml);
        assert_eq!(ranges.len(), 3);
        assert_eq!(parsed.len(), 3);
        assert_eq!(
            parse_paragraph_fragment(&xml[ranges[0].clone()], &StyleSheet::default()).text,
            "uno"
        );
        assert_eq!(
            parse_paragraph_fragment(&xml[ranges[2].clone()], &StyleSheet::default()).text,
            "tres"
        );
    }

    #[test]
    fn test_edits_compare_against_style_resolved_formatting() {
        let styles = StyleSheet::load(
            Some(
                r#"<w:styles><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:color w:val="2F5496"/></w:rPr></w:style></w:styles>"#,
            ),
            None,
            None,
        );
        let p =
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Título</w:t></w:r></w:p>"#;
        let info = parse_paragraph_fragment(p, &styles);
        assert!(info.runs[0].bold, "bold comes from the style");
        assert_eq!(info.runs[0].color, "2F5496");

        // The editor sends back what it was shown: nothing to write
        let same: Vec<FormatTarget> = vec![FormatTarget::from_run(&info.runs[0]); 6];
        assert_eq!(
            edit_paragraph(p, &styles, "Título", Some(&same), None).unwrap(),
            p
        );

        // Turning bold off must override the style explicitly
        let mut plain = info.runs[0].clone();
        plain.bold = false;
        let formats = vec![FormatTarget::from_run(&plain); 6];
        let out = edit_paragraph(p, &styles, "Título", Some(&formats), None).unwrap();
        assert!(
            out.contains(r#"<w:rPr><w:b w:val="0"/></w:rPr>"#),
            "{}",
            out
        );
        assert!(!parse_paragraph_fragment(&out, &styles).runs[0].bold);
    }

    #[test]
    fn test_range_edits_land_exactly_at_the_caret() {
        let styles = StyleSheet::default();
        // "ba|nana" + "a": a prefix/suffix diff would place the insertion at offset 4
        let p =
            r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>ba</w:t></w:r><w:r><w:t>nana</w:t></w:r></w:p>"#;
        let out = edit_paragraph_range(p, &styles, 2, 2, "a").unwrap();
        let runs = parse_paragraph_fragment(&out, &styles).runs;
        assert_eq!(
            (runs[0].text.as_str(), runs[0].bold),
            ("baa", true),
            "typed text takes the previous character's format"
        );
        assert_eq!(runs[1].text, "nana");

        // Backspace over a run boundary and replacing a selection
        let out = edit_paragraph_range(p, &styles, 1, 3, "").unwrap();
        assert_eq!(parse_paragraph_fragment(&out, &styles).text, "bana");
        let out = edit_paragraph_range(p, &styles, 0, 6, "X").unwrap();
        assert_eq!(parse_paragraph_fragment(&out, &styles).text, "X");

        // Out-of-range offsets are clamped instead of failing
        let out = edit_paragraph_range(p, &styles, 99, 120, "!").unwrap();
        assert_eq!(parse_paragraph_fragment(&out, &styles).text, "banana!");
    }
}
