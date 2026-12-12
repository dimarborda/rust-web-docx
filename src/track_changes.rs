//! Track changes mode: while it is on, typing, deleting and the editing API record their
//! changes as Word revisions (`w:ins`, `w:del`, paragraph marks) under one author, instead of
//! changing the text silently. Accepting and rejecting them is in `revisions.rs`.

use super::*;
use crate::paragraph_edit::{
    element_end, element_name, mark_revision_element, paragraph_mark_revisions,
    set_paragraph_mark_revision, tokenize, track_edit_range, RevisionStamp,
};

/// Who is writing while track changes is on
#[derive(Debug, Clone)]
pub(crate) struct Tracker {
    author: String,
    /// Fixed date for every change (tests, imports); the current time when `None`
    date: Option<String>,
    /// Next `w:id` to hand out (bookmarks and comments share the numbering)
    next_id: u64,
}

/// The current time as Word writes it in revisions (`2026-11-30T20:51:19Z`)
pub fn now_iso() -> String {
    #[cfg(target_arch = "wasm32")]
    {
        let iso = String::from(js_sys::Date::new_0().to_iso_string());
        match iso.split_once('.') {
            Some((seconds, _)) => format!("{}Z", seconds),
            None => iso,
        }
    }
    #[cfg(not(target_arch = "wasm32"))]
    {
        let secs = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|d| d.as_secs())
            .unwrap_or(0);
        let (days, rest) = ((secs / 86_400) as i64, secs % 86_400);
        // Civil date from days since 1970-01-01 (Howard Hinnant's algorithm)
        let z = days + 719_468;
        let era = z.div_euclid(146_097);
        let doe = z - era * 146_097;
        let yoe = (doe - doe / 1_460 + doe / 36_524 - doe / 146_096) / 365;
        let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
        let mp = (5 * doy + 2) / 153;
        let day = doy - (153 * mp + 2) / 5 + 1;
        let month = if mp < 10 { mp + 3 } else { mp - 9 };
        let year = yoe + era * 400 + i64::from(month <= 2);
        format!(
            "{:04}-{:02}-{:02}T{:02}:{:02}:{:02}Z",
            year,
            month,
            day,
            rest / 3600,
            rest / 60 % 60,
            rest % 60
        )
    }
}

/// Children of `w:settings` that come before `w:trackRevisions` (CT_Settings order)
const BEFORE_TRACK_REVISIONS: &[&str] = &[
    "writeProtection",
    "view",
    "zoom",
    "removePersonalInformation",
    "removeDateAndTime",
    "doNotDisplayPageBoundaries",
    "displayBackgroundShape",
    "printPostScriptOverText",
    "printFractionalCharacterWidth",
    "printFormsData",
    "embedTrueTypeFonts",
    "embedSystemFonts",
    "saveSubsetFonts",
    "saveFormsData",
    "mirrorMargins",
    "alignBordersAndEdges",
    "bordersDoNotSurroundHeader",
    "bordersDoNotSurroundFooter",
    "gutterAtTop",
    "hideSpellingErrors",
    "hideGrammaticalErrors",
    "activeWritingStyle",
    "proofState",
    "formsDesign",
    "attachedTemplate",
    "linkStyles",
    "stylePaneFormatFilter",
    "stylePaneSortMethod",
    "documentType",
    "mailMerge",
    "revisionView",
];

const SETTINGS: &str = "word/settings.xml";

/// Unicode code points to char offsets: `text[..byte]` counted in chars
fn char_offset(text: &str, byte: usize) -> usize {
    text[..byte].chars().count()
}

impl DocxModifier {
    /// Turns track changes on for `author` (`Some`) or off (`None`). `date` fixes the date of
    /// every change; without it each change takes the current time.
    pub fn set_track_changes(&mut self, author: Option<&str>, date: Option<String>) {
        self.tracking = author.map(|author| Tracker {
            author: author.to_string(),
            date,
            next_id: self.max_markup_id() + 1,
        });
    }

    /// The author changes are recorded under, while track changes is on
    pub fn tracking_author(&self) -> Option<&str> {
        self.tracking.as_ref().map(|t| t.author.as_str())
    }

    /// True when settings.xml asks Word to track changes (`w:trackRevisions`)
    pub fn document_tracks_changes(&self) -> bool {
        let Ok(xml) = self.get_file_string(SETTINGS) else {
            return false;
        };
        let Some(i) = xml.find("<w:trackRevisions") else {
            return false;
        };
        let tag = &xml[i..i + xml[i..].find('>').unwrap_or(0)];
        !(tag.contains("w:val=\"0\"")
            || tag.contains("w:val=\"false\"")
            || tag.contains("w:val=\"off\""))
    }

    /// Writes (or removes) `w:trackRevisions` in settings.xml, so Word opens the file with
    /// track changes on. A setting, not an edit: it stays out of the undo history. Documents
    /// without settings.xml are left as they are.
    pub fn set_document_tracks_changes(&mut self, on: bool) -> Result<(), String> {
        if self.document_tracks_changes() == on {
            return Ok(());
        }
        let Ok(mut xml) = self.get_file_string(SETTINGS) else {
            return Ok(());
        };
        let (existing, at) = {
            let tokens = tokenize(&xml)?;
            let Some(root) = tokens.iter().position(
                |t| matches!(&t.ev, Event::Start(e) if tag_is(e.name().as_ref(), "settings")),
            ) else {
                return Ok(());
            };
            let root_end = element_end(&tokens, root);
            let (mut existing, mut at) = (None, None);
            let mut j = root + 1;
            while j < root_end {
                let last = element_end(&tokens, j);
                if let Some(name) = element_name(&tokens[j]) {
                    if tag_is(name, "trackRevisions") {
                        existing = Some(tokens[j].span.start..tokens[last].span.end);
                    } else if at.is_none()
                        && !BEFORE_TRACK_REVISIONS.iter().any(|b| tag_is(name, b))
                    {
                        at = Some(tokens[j].span.start);
                    }
                }
                j = last + 1;
            }
            (existing, at.unwrap_or(tokens[root_end].span.start))
        };
        let element = if on { "<w:trackRevisions/>" } else { "" };
        match existing {
            Some(range) => xml.replace_range(range, element),
            None => xml.insert_str(at, element),
        }
        self.package
            .put_outside_history(SETTINGS.to_string(), xml.into_bytes());
        self.revision += 1;
        self.parts_revision += 1;
        Ok(())
    }

    /// Highest `w:id` of any part: revisions, bookmarks and comments share these numbers
    fn max_markup_id(&self) -> u64 {
        let mut max = 0;
        for (name, bytes) in self.package.parts() {
            if !name.starts_with("word/") || !name.ends_with(".xml") {
                continue;
            }
            let Ok(xml) = std::str::from_utf8(bytes) else {
                continue;
            };
            let mut from = 0;
            while let Some(i) = xml[from..].find(":id=\"").map(|i| i + from + 5) {
                let digits: String = xml[i..]
                    .chars()
                    .take_while(|c| c.is_ascii_digit())
                    .collect();
                if let Ok(n) = digits.parse::<u64>() {
                    max = max.max(n);
                }
                from = i;
            }
        }
        max
    }

    /// Runs `f` with track changes off: accepting a change must not record new ones
    pub(crate) fn without_tracking<R>(&mut self, f: impl FnOnce(&mut Self) -> R) -> R {
        let tracker = self.tracking.take();
        let result = f(self);
        if let Some(mut tracker) = tracker {
            // Ids handed out meanwhile stay taken
            tracker.next_id = tracker.next_id.max(self.max_markup_id() + 1);
            self.tracking = Some(tracker);
        }
        result
    }

    /// Author, date and next id of the change being written
    fn stamp_parts(&self) -> Result<(String, String, u64), String> {
        let t = self
            .tracking
            .as_ref()
            .ok_or("El control de cambios no está activado.")?;
        Ok((
            t.author.clone(),
            t.date.clone().unwrap_or_else(now_iso),
            t.next_id,
        ))
    }

    fn set_next_id(&mut self, id: u64) {
        if let Some(t) = self.tracking.as_mut() {
            t.next_id = t.next_id.max(id);
        }
    }

    /// Replaces characters `start..end` of paragraph `index` with `text` as tracked changes
    pub(crate) fn track_paragraph_range(
        &mut self,
        index: usize,
        start: usize,
        end: usize,
        text: &str,
    ) -> Result<(), String> {
        let (author, date, mut id) = self.stamp_parts()?;
        let stamp = RevisionStamp {
            author: &author,
            date: &date,
        };
        let (part, mut xml, range) = self.paragraph_in_part(index)?;
        let edited = track_edit_range(
            &xml[range.clone()],
            &self.styles,
            start,
            end,
            text,
            &stamp,
            &mut || {
                id += 1;
                id - 1
            },
        )?;
        self.set_next_id(id);
        if edited != xml[range.clone()] {
            xml.replace_range(range, &edited);
            self.put_file(part, xml.into_bytes());
        }
        Ok(())
    }

    /// Paragraph `index` becomes `new_text`: the differing middle is replaced as tracked changes
    pub(crate) fn track_paragraph_text(
        &mut self,
        index: usize,
        new_text: &str,
    ) -> Result<(), String> {
        let old: Vec<char> = {
            let (_, xml, range) = self.paragraph_in_part(index)?;
            parse_paragraph_fragment(&xml[range], &self.styles)
                .text
                .chars()
                .collect()
        };
        let new: Vec<char> = new_text.chars().collect();
        let (prefix, suffix) = common_ends(&old, &new);
        if prefix == old.len() && prefix == new.len() {
            return Ok(());
        }
        let middle: String = new[prefix..new.len() - suffix].iter().collect();
        self.track_paragraph_range(index, prefix, old.len() - suffix, &middle)
    }

    /// The mark ending paragraph `index` (just split off by Enter) is a tracked insertion
    pub(crate) fn track_inserted_mark(&mut self, index: usize) -> Result<(), String> {
        let (author, date, id) = self.stamp_parts()?;
        let stamp = RevisionStamp {
            author: &author,
            date: &date,
        };
        let (part, mut xml, range) = self.paragraph_in_part(index)?;
        let element = mark_revision_element("ins", &stamp, id);
        // The mark the paragraph had now ends the next one, with its changes
        let cleared = set_paragraph_mark_revision(&xml[range.clone()], None)?;
        let edited = set_paragraph_mark_revision(&cleared, Some(("ins", &element)))?;
        self.set_next_id(id + 1);
        xml.replace_range(range, &edited);
        self.put_file(part, xml.into_bytes());
        Ok(())
    }

    /// Deletes the mark ending paragraph `index` as a tracked change: the author's own
    /// inserted mark is removed for good (the paragraphs join); a mark with nothing to join
    /// (the last one of the document or of a cell, or before a table) stays.
    pub(crate) fn track_deleted_mark(&mut self, index: usize) -> Result<(), String> {
        let (author, date, id) = self.stamp_parts()?;
        let (part, local) = self.locate(index)?;
        let mut xml = self.get_file_string(&part)?;
        let (a, b) = match (range_of(&xml, local)?, range_of(&xml, local + 1)?) {
            (Some(a), Some(b)) if a.end <= b.start && is_blank(&xml[a.end..b.start]) => (a, b),
            _ => return Ok(()),
        };
        let marks = paragraph_mark_revisions(&xml[a.clone()])?;
        if marks.iter().any(|(kind, _, _)| kind == "del") {
            return Ok(());
        }
        if marks
            .iter()
            .any(|(kind, who, _)| kind == "ins" && *who == author)
        {
            // The joined paragraph ends with the next paragraph's mark, and its changes
            let mut joined = set_paragraph_mark_revision(&xml[a.clone()], None)?;
            for (kind, _, element) in paragraph_mark_revisions(&xml[b])? {
                joined = set_paragraph_mark_revision(&joined, Some((&kind, &element)))?;
            }
            xml.replace_range(a, &joined);
            self.put_file(part, xml.into_bytes());
            return self.without_tracking(|m| m.merge_with_next(index));
        }
        let stamp = RevisionStamp {
            author: &author,
            date: &date,
        };
        let element = mark_revision_element("del", &stamp, id);
        let edited = set_paragraph_mark_revision(&xml[a.clone()], Some(("del", &element)))?;
        self.set_next_id(id + 1);
        xml.replace_range(a, &edited);
        self.put_file(part, xml.into_bytes());
        Ok(())
    }

    /// Deletes from (`p1`,`o1`) to (`p2`,`o2`) as tracked changes: the text is marked deleted and
    /// the paragraph marks in between too, so the paragraphs stay until the change is accepted.
    /// With `whole`, the mark of `p2` is deleted as well (removing whole paragraphs).
    pub(crate) fn track_delete_range(
        &mut self,
        p1: usize,
        o1: usize,
        p2: usize,
        o2: usize,
        whole: bool,
    ) -> Result<(), String> {
        let ((p1, o1), (p2, o2)) = if (p2, o2) < (p1, o1) {
            ((p2, o2), (p1, o1))
        } else {
            ((p1, o1), (p2, o2))
        };
        if (p1 >= TEXT_BOX_BASE) != (p2 >= TEXT_BOX_BASE) {
            return Err(
                "La selección no puede ir del texto del documento a un cuadro de texto."
                    .to_string(),
            );
        }
        if self.locate(p1)?.0 != self.locate(p2)?.0 {
            return Err("La selección no puede ir de un encabezado o pie de página a otra parte del documento.".to_string());
        }
        // From the end, so that joining the author's own paragraphs does not move the others
        for index in (p1..=p2).rev() {
            let start = if index == p1 { o1 } else { 0 };
            let end = if index == p2 { o2 } else { usize::MAX };
            if start < end {
                self.track_paragraph_range(index, start, end, "")?;
            }
            if index < p2 || whole {
                self.track_deleted_mark(index)?;
            }
        }
        Ok(())
    }

    /// The cell whose paragraphs are `ranges` (byte ranges of document.xml) gets `text` ("\n"
    /// is a line break), as tracked changes on the part that differs
    pub(crate) fn track_cell_text(
        &mut self,
        ranges: &[std::ops::Range<usize>],
        text: &str,
    ) -> Result<(), String> {
        let xml = self.get_file_string("word/document.xml")?;
        let all = body_paragraph_ranges(&xml)?;
        let mut cells: Vec<(usize, Vec<char>)> = Vec::new();
        for range in ranges {
            let index = all
                .iter()
                .position(|r| r.start == range.start)
                .ok_or("No se encontró el párrafo de la celda.")?;
            let text = parse_paragraph_fragment(&xml[range.clone()], &self.styles).text;
            cells.push((index, text.chars().collect()));
        }
        if cells.is_empty() {
            return Ok(());
        }
        let old: Vec<char> = cells
            .iter()
            .map(|(_, t)| t.iter().collect::<String>())
            .collect::<Vec<_>>()
            .join("\n")
            .chars()
            .collect();
        let new: Vec<char> = text.chars().collect();
        let (prefix, suffix) = common_ends(&old, &new);
        if prefix == old.len() && prefix == new.len() {
            return Ok(());
        }
        // Cell text offset → (paragraph, offset)
        let place = |at: usize| {
            let mut left = at;
            for (index, chars) in &cells {
                if left <= chars.len() {
                    return (*index, left);
                }
                left -= chars.len() + 1;
            }
            let (index, chars) = cells.last().expect("celda con párrafos");
            (*index, chars.len())
        };
        let (p1, o1) = place(prefix);
        let (p2, o2) = place(old.len() - suffix);
        let middle: String = new[prefix..new.len() - suffix].iter().collect();
        self.track_replace_range(p1, o1, p2, o2, &middle.replace('\n', "\u{000B}"))?;
        Ok(())
    }

    /// `replace_range` with track changes on
    pub(crate) fn track_replace_range(
        &mut self,
        p1: usize,
        o1: usize,
        p2: usize,
        o2: usize,
        text: &str,
    ) -> Result<(usize, usize), String> {
        let ((p1, o1), (p2, o2)) = if (p2, o2) < (p1, o1) {
            ((p2, o2), (p1, o1))
        } else {
            ((p1, o1), (p2, o2))
        };
        if p1 == p2 && !text.contains('\n') {
            // One change: the new text goes after the deleted one, as in Word
            let line = text.replace('\u{000B}', "\n");
            self.track_paragraph_range(p1, o1, o2, &line)?;
            return Ok((p1, o1 + line.chars().count()));
        }
        if (p1, o1) != (p2, o2) {
            self.track_delete_range(p1, o1, p2, o2, false)?;
        }
        let (mut p, mut o) = (p1, o1);
        for (i, line) in text.split('\n').enumerate() {
            if i > 0 {
                self.split_paragraph(p, o)?;
                p += 1;
                o = 0;
            }
            if !line.is_empty() {
                let line = line.replace('\u{000B}', "\n");
                self.track_paragraph_range(p, o, o, &line)?;
                o += line.chars().count();
            }
        }
        Ok((p, o))
    }

    /// Find and replace with track changes on: each match becomes a deletion and an insertion
    /// in its paragraph. Returns (count, affected parts).
    pub(crate) fn track_replace_rules(
        &mut self,
        rules: &[ReplaceRule],
    ) -> Result<(usize, Vec<String>), String> {
        let (author, date, mut id) = self.stamp_parts()?;
        let stamp = RevisionStamp {
            author: &author,
            date: &date,
        };
        let mut names: Vec<String> = self
            .package
            .parts()
            .keys()
            .filter(|n| n.starts_with("word/") && n.ends_with(".xml"))
            .cloned()
            .collect();
        names.sort();
        let mut total = 0;
        let mut affected = Vec::new();
        for name in names {
            let Ok(mut xml) = self.get_file_string(&name) else {
                continue;
            };
            if !xml.contains(":p>") && !xml.contains(":p ") {
                continue;
            }
            let mut spans: Vec<std::ops::Range<usize>> = {
                let tokens = tokenize(&xml)?;
                tokens
                    .iter()
                    .enumerate()
                    .filter(|(_, t)| element_name(t) == Some("w:p"))
                    .map(|(i, t)| t.span.start..tokens[element_end(&tokens, i)].span.end)
                    .collect()
            };
            // Last first: a paragraph inside a text box comes after the one holding it, whose
            // end then moves by what changed inside
            spans.sort_by_key(|r| std::cmp::Reverse(r.start));
            let mut shifts: Vec<(usize, isize)> = Vec::new();
            let mut count = 0;
            for span in spans {
                let grown: isize = shifts
                    .iter()
                    .filter(|(at, _)| *at > span.start && *at < span.end)
                    .map(|(_, d)| d)
                    .sum();
                let range = span.start..(span.end as isize + grown) as usize;
                let mut fragment = xml[range.clone()].to_string();
                let mut changed = 0;
                for rule in rules {
                    let info = parse_paragraph_fragment(&fragment, &self.styles);
                    let text: String = info.runs.iter().map(|r| r.text.as_str()).collect();
                    let matches = rule.find_matches(&text);
                    for (start, end, replacement) in matches.into_iter().rev() {
                        let (s, e) = (char_offset(&text, start), char_offset(&text, end));
                        match track_edit_range(
                            &fragment,
                            &self.styles,
                            s,
                            e,
                            &replacement,
                            &stamp,
                            &mut || {
                                id += 1;
                                id - 1
                            },
                        ) {
                            Ok(edited) => {
                                fragment = edited;
                                changed += 1;
                            }
                            Err(_) => break,
                        }
                    }
                }
                if changed > 0 {
                    let delta = fragment.len() as isize - range.len() as isize;
                    xml.replace_range(range.clone(), &fragment);
                    shifts.push((range.start, delta));
                    count += changed;
                }
            }
            if count > 0 {
                total += count;
                affected.push(name.clone());
                self.put_file(name, xml.into_bytes());
            }
        }
        self.set_next_id(id);
        Ok((total, affected))
    }
}

/// Lengths of the common prefix and suffix of two texts (not overlapping)
fn common_ends(old: &[char], new: &[char]) -> (usize, usize) {
    let mut prefix = 0;
    while prefix < old.len() && prefix < new.len() && old[prefix] == new[prefix] {
        prefix += 1;
    }
    let mut suffix = 0;
    while suffix < old.len() - prefix
        && suffix < new.len() - prefix
        && old[old.len() - 1 - suffix] == new[new.len() - 1 - suffix]
    {
        suffix += 1;
    }
    (prefix, suffix)
}
