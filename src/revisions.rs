//! Tracked changes: listing them, and accepting or rejecting them without touching anything
//! else in the file.
//!
//! | Change | Accept | Reject |
//! |---|---|---|
//! | `w:ins`, `w:moveTo` | keep the content, drop the wrapper | drop it with its content |
//! | `w:del`, `w:moveFrom` | drop it with its content | keep the content as text |
//! | deleted paragraph mark | join with the next paragraph | drop the mark |
//! | inserted paragraph mark | drop the mark | join with the next paragraph |
//! | `w:rPrChange`, `w:pPrChange` | drop the record | restore the old properties |
//! | row `w:trPr/w:ins` | drop the mark | drop the row |
//! | row `w:trPr/w:del` | drop the row | drop the mark |

use super::*;
use crate::paragraph_edit::{element_end, element_name, tokenize, Token};
use std::ops::Range;

/// A tracked change as the editor lists it
#[derive(Serialize, Debug, Clone, PartialEq)]
pub struct RevisionInfo {
    /// `"<paragraph>:<w:id>"`: what accept/reject take
    pub id: String,
    /// "insert", "delete", "moveFrom", "moveTo", "format", "paragraphFormat",
    /// "paragraphInsert", "paragraphDelete", "rowInsert" or "rowDelete"
    pub kind: String,
    pub author: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub date: Option<String>,
    /// Paragraph the change is in (for a row, its first paragraph)
    pub paragraph: usize,
    /// Characters of the paragraph text it covers; deletions cover none (`length` 0) and
    /// sit at `offset`
    pub offset: usize,
    pub length: usize,
    /// Inserted or deleted text; empty for formatting, paragraph marks and rows
    pub text: String,
}

/// Which changes a pass resolves
pub(crate) enum Target<'a> {
    /// The change with this `w:id`
    Id(&'a str),
    /// Every change, or every change of one author
    All { author: Option<&'a str> },
}

impl Target<'_> {
    fn matches(&self, e: &BytesStart) -> bool {
        match self {
            Target::Id(id) => get_attr_value(e, "id").as_deref() == Some(*id),
            Target::All { author } => {
                author.is_none_or(|a| get_attr_value(e, "author").as_deref() == Some(a))
            }
        }
    }
}

/// What a pass did to a fragment
pub(crate) struct Resolved {
    pub xml: String,
    pub count: usize,
    /// A paragraph mark was resolved so that the paragraph joins the next one
    pub join_next: bool,
}

fn start_of<'a>(tok: &'a Token) -> Option<&'a BytesStart<'a>> {
    match &tok.ev {
        Event::Start(e) | Event::Empty(e) => Some(e),
        _ => None,
    }
}

/// Direct children of the element at `first..=last`, as token ranges
fn child_elements(tokens: &[Token], first: usize, last: usize) -> Vec<(usize, usize)> {
    let mut out = Vec::new();
    let mut j = first + 1;
    while j < last {
        if element_name(&tokens[j]).is_some() && start_of(&tokens[j]).is_some() {
            let end = element_end(tokens, j);
            out.push((j, end));
            j = end + 1;
        } else {
            j += 1;
        }
    }
    out
}

/// Bytes of the tokens `first..=last`
fn span(tokens: &[Token], first: usize, last: usize) -> Range<usize> {
    tokens[first].span.start..tokens[last].span.end
}

/// Inner XML of the element at `first..=last` (empty for a self-closing one)
fn inner<'x>(xml: &'x str, tokens: &[Token], first: usize, last: usize) -> &'x str {
    if first == last {
        ""
    } else {
        &xml[tokens[first].span.end..tokens[last].span.start]
    }
}

/// Resolves the changes `target` picks in `xml` (a paragraph or a whole part). Paragraph
/// marks are only resolved with `marks`: joining paragraphs is done by the caller.
pub(crate) fn resolve(
    xml: &str,
    target: &Target,
    accept: bool,
    marks: bool,
) -> Result<Resolved, String> {
    let tokens = tokenize(xml)?;
    let mut edits: Vec<(Range<usize>, String)> = Vec::new();
    let mut count = 0;
    let mut join_next = false;
    // Open elements, for context (a paragraph mark is `w:pPr/w:rPr/w:del`)
    let mut stack: Vec<String> = Vec::new();
    // End token of each rejected deletion being walked: its `w:delText` becomes `w:t`
    let mut restoring: Vec<usize> = Vec::new();

    let mut i = 0;
    while i < tokens.len() {
        restoring.retain(|&end| i < end);
        let tok = &tokens[i];
        if let Event::End(_) = tok.ev {
            stack.pop();
            i += 1;
            continue;
        }
        let (Some(name), Some(e)) = (element_name(tok), start_of(tok)) else {
            i += 1;
            continue;
        };
        let local = name.rsplit(':').next().unwrap_or(name).to_string();
        let is_start = matches!(tok.ev, Event::Start(_));
        let end = element_end(&tokens, i);
        let parent = stack.last().map(String::as_str);
        let grandparent = stack.len().checked_sub(2).map(|k| stack[k].as_str());

        // A row inserted or deleted as a whole
        if local == "tr" && is_start {
            let row_mark = child_elements(&tokens, i, end)
                .into_iter()
                .find(|&(j, _)| element_name(&tokens[j]).is_some_and(|n| tag_is(n, "trPr")))
                .and_then(|(j, k)| {
                    child_elements(&tokens, j, k).into_iter().find(|&(m, _)| {
                        let n = element_name(&tokens[m]).unwrap_or("");
                        (tag_is(n, "ins") || tag_is(n, "del"))
                            && start_of(&tokens[m]).is_some_and(|e| target.matches(e))
                    })
                });
            if let Some((m, m_end)) = row_mark {
                count += 1;
                let deleted = tag_is(element_name(&tokens[m]).unwrap_or(""), "del");
                if deleted == accept {
                    edits.push((span(&tokens, i, end), String::new()));
                    i = end + 1;
                    continue;
                }
                edits.push((span(&tokens, m, m_end), String::new()));
            }
        }

        // Property changes: accepting drops the record, rejecting restores what it holds
        if (local == "rPr" || local == "pPr") && is_start {
            let change = if local == "rPr" {
                "rPrChange"
            } else {
                "pPrChange"
            };
            let children = child_elements(&tokens, i, end);
            let found = children.iter().copied().find(|&(j, _)| {
                element_name(&tokens[j]).is_some_and(|n| tag_is(n, change))
                    && start_of(&tokens[j]).is_some_and(|e| target.matches(e))
            });
            if let Some((j, j_end)) = found {
                count += 1;
                if accept {
                    edits.push((span(&tokens, j, j_end), String::new()));
                } else {
                    // The old properties, plus what a change record never holds: revision
                    // marks and the paragraph mark's own properties and section
                    let old = child_elements(&tokens, j, j_end)
                        .into_iter()
                        .find(|&(k, _)| element_name(&tokens[k]).is_some_and(|n| tag_is(n, &local)))
                        .map(|(k, k_end)| inner(xml, &tokens, k, k_end).to_string())
                        .unwrap_or_default();
                    let mut kept_first = String::new();
                    let mut kept_last = String::new();
                    for &(k, k_end) in &children {
                        let n = element_name(&tokens[k]).unwrap_or("");
                        if revision_kind(n).is_some() {
                            kept_first.push_str(&xml[span(&tokens, k, k_end)]);
                        } else if local == "pPr" && (tag_is(n, "rPr") || tag_is(n, "sectPr")) {
                            kept_last.push_str(&xml[span(&tokens, k, k_end)]);
                        }
                    }
                    let rebuilt = format!(
                        "{}{}{}{}{}",
                        &xml[tokens[i].span.clone()],
                        kept_first,
                        old,
                        kept_last,
                        &xml[tokens[end].span.clone()]
                    );
                    edits.push((span(&tokens, i, end), rebuilt));
                    i = end + 1;
                    continue;
                }
            }
        }

        // A property change record only holds old properties: nothing to resolve inside
        if local == "rPrChange" || local == "pPrChange" {
            i = end + 1;
            continue;
        }

        if let Some(kind) = revision_kind(name) {
            let removes = kind == "delete" || kind == "moveFrom";
            if parent == Some("rPr") {
                // A paragraph mark inserted or deleted
                if marks && grandparent == Some("pPr") && target.matches(e) {
                    count += 1;
                    join_next |= removes == accept;
                    edits.push((span(&tokens, i, end), String::new()));
                    i = end + 1;
                    continue;
                }
            } else if parent != Some("trPr") && target.matches(e) {
                count += 1;
                if removes == accept {
                    // Accepted deletion or rejected insertion: the content goes
                    edits.push((span(&tokens, i, end), String::new()));
                    i = end + 1;
                    continue;
                }
                // Accepted insertion or rejected deletion: the content stays
                edits.push((tokens[i].span.clone(), String::new()));
                if is_start {
                    edits.push((tokens[end].span.clone(), String::new()));
                    if removes {
                        restoring.push(end);
                    }
                    // The wrapper is gone: its end tag must not pop the stack
                    i += 1;
                    stack.push(String::new());
                    continue;
                }
                i = end + 1;
                continue;
            }
        }

        // Moved text: the range marks go with the move
        if [
            "moveFromRangeStart",
            "moveFromRangeEnd",
            "moveToRangeStart",
            "moveToRangeEnd",
        ]
        .contains(&local.as_str())
            && matches!(target, Target::All { .. })
            && target.matches(e)
        {
            edits.push((span(&tokens, i, end), String::new()));
            i = end + 1;
            continue;
        }

        // Text of a rejected deletion is text again
        if !restoring.is_empty() && (local == "delText" || local == "delInstrText") {
            let to = if local == "delText" { "t" } else { "instrText" };
            let rename = |raw: &str| raw.replacen(&local, to, 1);
            edits.push((tokens[i].span.clone(), rename(&xml[tokens[i].span.clone()])));
            if is_start {
                edits.push((
                    tokens[end].span.clone(),
                    rename(&xml[tokens[end].span.clone()]),
                ));
                stack.push(local);
            }
            i += 1;
            continue;
        }

        if is_start {
            stack.push(local);
        }
        i += 1;
    }

    // Apply from the end so earlier spans keep their positions
    edits.sort_by_key(|(r, _)| std::cmp::Reverse(r.start));
    let mut out = xml.to_string();
    for (range, text) in edits {
        out.replace_range(range, &text);
    }
    Ok(Resolved {
        xml: out,
        count,
        join_next,
    })
}

/// The changes of one paragraph (and of the text boxes anchored in it), in text order
fn paragraph_revisions(p: &ParagraphInfo, out: &mut Vec<RevisionInfo>) {
    let mut found: Vec<RevisionInfo> = Vec::new();
    let mut add = |rev: &RevisionRef, kind: &str, offset: usize, length: usize, text: &str| {
        let id = format!("{}:{}", p.index, rev.id);
        if let Some(prev) = found.iter_mut().find(|r| r.id == id && r.kind == kind) {
            // The same change split in several runs
            let end = (prev.offset + prev.length).max(offset + length);
            prev.offset = prev.offset.min(offset);
            prev.length = end - prev.offset;
            prev.text.push_str(text);
            return;
        }
        found.push(RevisionInfo {
            id,
            kind: kind.to_string(),
            author: rev.author.clone(),
            date: rev.date.clone(),
            paragraph: p.index,
            offset,
            length,
            text: text.to_string(),
        });
    };
    let text_len = p.text.chars().count();
    if let Some(rev) = &p.format_revision {
        add(rev, "paragraphFormat", 0, text_len, "");
    }
    let mut offset = 0;
    let mut deleted = p.deleted.iter().peekable();
    for r in &p.runs {
        while let Some(d) = deleted.next_if(|d| d.offset <= offset) {
            add(&d.revision, &d.revision.kind, d.offset, 0, &d.run.text);
        }
        let len = r.text.chars().count();
        if let Some(rev) = &r.revision {
            add(rev, &rev.kind, offset, len, &r.text);
        }
        if let Some(rev) = &r.format_revision {
            add(rev, "format", offset, len, "");
        }
        offset += len;
    }
    for d in deleted {
        add(&d.revision, &d.revision.kind, d.offset, 0, &d.run.text);
    }
    if let Some(rev) = &p.mark_revision {
        let kind = if rev.removes() {
            "paragraphDelete"
        } else {
            "paragraphInsert"
        };
        add(rev, kind, text_len, 0, "");
    }
    out.append(&mut found);
    for img in &p.images {
        if let Some(tb) = &img.text_box {
            for inner in &tb.paragraphs {
                paragraph_revisions(inner, out);
            }
        }
    }
}

fn element_revisions(elements: &[DocumentElement], out: &mut Vec<RevisionInfo>) {
    for el in elements {
        match el {
            DocumentElement::Paragraph(p) => paragraph_revisions(p, out),
            DocumentElement::Table(t) => {
                for row in &t.rich_rows {
                    let first = row.cells.iter().flat_map(|c| c.paragraphs.first()).next();
                    if let (Some(rev), Some(p)) = (&row.revision, first) {
                        out.push(RevisionInfo {
                            id: format!("{}:{}", p.index, rev.id),
                            kind: if rev.removes() {
                                "rowDelete"
                            } else {
                                "rowInsert"
                            }
                            .to_string(),
                            author: rev.author.clone(),
                            date: rev.date.clone(),
                            paragraph: p.index,
                            offset: 0,
                            length: 0,
                            text: String::new(),
                        });
                    }
                    for cell in &row.cells {
                        cell.paragraphs
                            .iter()
                            .for_each(|p| paragraph_revisions(p, out));
                    }
                }
            }
        }
    }
}

/// Parts whose content can carry tracked changes
fn content_parts(files: &HashMap<String, Vec<u8>>) -> Vec<String> {
    let mut parts: Vec<String> = files
        .keys()
        .filter(|name| {
            let file = name.strip_prefix("word/").unwrap_or("");
            !file.contains('/')
                && file.ends_with(".xml")
                && (file == "document.xml"
                    || file.starts_with("header")
                    || file.starts_with("footer")
                    || file == "footnotes.xml"
                    || file == "endnotes.xml")
        })
        .cloned()
        .collect();
    parts.sort();
    parts
}

impl DocxModifier {
    /// Every tracked change of the body, its tables and text boxes, and the headers and
    /// footers, in document order
    pub fn revisions(&self) -> Result<Vec<RevisionInfo>, String> {
        let mut out = Vec::new();
        element_revisions(&self.elements_shared()?, &mut out);
        let inputs = self.layout_inputs()?;
        let mut parts = Vec::new();
        for part in inputs.header_footer.all_parts() {
            element_revisions(part, &mut parts);
        }
        // A header shown by several sections is listed once
        for r in parts {
            if !out.iter().any(|o| o.id == r.id && o.kind == r.kind) {
                out.push(r);
            }
        }
        out.sort_by_key(|r| (r.paragraph, r.offset));
        Ok(out)
    }

    /// Accepts or rejects the change `id` (as `revisions` lists it). Returns where the caret
    /// goes: the paragraph and offset where the change was.
    pub fn resolve_revision(&mut self, id: &str, accept: bool) -> Result<(usize, usize), String> {
        if self.tracking.is_some() {
            // Accepting or rejecting is not itself a change to track
            return self.without_tracking(|m| m.resolve_revision(id, accept));
        }
        let unknown = || format!("No existe el cambio {}.", id);
        let (paragraph, w_id) = id
            .split_once(':')
            .and_then(|(p, w)| Some((p.parse::<usize>().ok()?, w)))
            .ok_or_else(unknown)?;
        let caret = self
            .revisions()?
            .into_iter()
            .find(|r| r.id == id)
            .map(|r| (r.paragraph, r.offset))
            .ok_or_else(unknown)?;

        let (part, mut xml, range) = self.paragraph_in_part(paragraph)?;
        let done = resolve(&xml[range.clone()], &Target::Id(w_id), accept, true)?;
        if done.count > 0 {
            xml.replace_range(range, &done.xml);
            self.put_file(part, xml.into_bytes());
            if done.join_next {
                // Without a next paragraph to join (end of a cell or of the document) the
                // mark simply stays a mark
                let _ = self.merge_with_next(paragraph);
            }
            return Ok(caret);
        }
        // Not inside the paragraph: a row change, found in its part
        let (part, _) = self.locate(paragraph)?;
        let xml = self.get_file_string(&part)?;
        let done = resolve(&xml, &Target::Id(w_id), accept, false)?;
        if done.count == 0 {
            return Err(unknown());
        }
        self.put_file(part, done.xml.into_bytes());
        Ok(caret)
    }

    /// Accepts or rejects every change (or every change of `author`) in the document, its
    /// headers, footers and notes. Returns how many were resolved.
    pub fn resolve_all_revisions(
        &mut self,
        accept: bool,
        author: Option<&str>,
    ) -> Result<usize, String> {
        if self.tracking.is_some() {
            return self.without_tracking(|m| m.resolve_all_revisions(accept, author));
        }
        // Paragraph marks first, from the last paragraph back: joining paragraphs renumbers
        // the ones after them
        let mut marks: Vec<RevisionInfo> = self
            .revisions()?
            .into_iter()
            .filter(|r| r.kind == "paragraphInsert" || r.kind == "paragraphDelete")
            .filter(|r| author.is_none_or(|a| r.author == a))
            .collect();
        marks.sort_by_key(|r| std::cmp::Reverse(r.paragraph));
        let mut count = 0;
        for mark in marks {
            if self.resolve_revision(&mark.id, accept).is_ok() {
                count += 1;
            }
        }
        let target = Target::All { author };
        for part in content_parts(self.package.parts()) {
            let xml = self.get_file_string(&part)?;
            let done = resolve(&xml, &target, accept, false)?;
            if done.count > 0 && done.xml != xml {
                count += done.count;
                self.put_file(part, done.xml.into_bytes());
            }
        }
        Ok(count)
    }
}
