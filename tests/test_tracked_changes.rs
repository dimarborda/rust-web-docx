//! Tracked changes (`w:ins`, `w:del`, moves, property changes): how they are read, drawn,
//! edited around, accepted and rejected.

use rust_web_docx::docx_parser::{DocumentElement, DocxModifier, ParagraphInfo};
use rust_web_docx::layout_engine::{DocumentLayout, LayoutEngine, RenderCommand, TextRun};
use std::io::{Cursor, Write};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;

fn docx(body: &str) -> DocxModifier {
    let document = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>"#
    );
    let mut buf = Cursor::new(Vec::new());
    {
        let mut zip = ZipWriter::new(&mut buf);
        for (name, content) in [
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#,
            ),
            ("word/document.xml", document.as_str()),
        ] {
            zip.start_file(name, SimpleFileOptions::default()).unwrap();
            zip.write_all(content.as_bytes()).unwrap();
        }
        zip.finish().unwrap();
    }
    DocxModifier::from_bytes(&buf.into_inner()).unwrap()
}

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn ins(id: u32, author: &str, text: &str) -> String {
    format!(
        r#"<w:ins w:id="{id}" w:author="{author}" w:date="2026-11-30T10:00:00Z"><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:ins>"#
    )
}

fn del(id: u32, author: &str, text: &str) -> String {
    format!(
        r#"<w:del w:id="{id}" w:author="{author}" w:date="2026-11-30T10:00:00Z"><w:r><w:delText xml:space="preserve">{text}</w:delText></w:r></w:del>"#
    )
}

fn para(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

fn paragraphs(m: &DocxModifier) -> Vec<ParagraphInfo> {
    m.extract_paragraphs().unwrap()
}

fn texts(m: &DocxModifier) -> Vec<String> {
    paragraphs(m).into_iter().map(|p| p.text).collect()
}

fn xml(m: &DocxModifier) -> String {
    m.get_file_string("word/document.xml").unwrap()
}

fn layout_with(m: &DocxModifier, show: bool) -> DocumentLayout {
    let elements: Vec<DocumentElement> = m.extract_elements().unwrap();
    let inputs = m.layout_inputs().unwrap();
    LayoutEngine::new().with_revisions(show).compute_layout(
        &elements,
        "FFFFFF",
        &inputs.page_setup,
        &inputs.header_footer,
        None,
        None,
        0.0,
    )
}

fn layout(m: &DocxModifier) -> DocumentLayout {
    layout_with(m, true)
}

/// Runs of the caret lines of page 0 (what the editor can place the caret in)
fn line_runs(l: &DocumentLayout) -> Vec<TextRun> {
    l.pages[0]
        .items
        .iter()
        .filter_map(|it| match it {
            RenderCommand::Text {
                runs,
                line: Some(_),
                ..
            } => Some(runs.clone()),
            _ => None,
        })
        .flatten()
        .collect()
}

/// Deleted text drawn on page 0: Text items outside the caret lines, struck through
fn drawn_deletions(l: &DocumentLayout) -> Vec<TextRun> {
    l.pages[0]
        .items
        .iter()
        .filter_map(|it| match it {
            RenderCommand::Text {
                runs, line: None, ..
            } => Some(runs.clone()),
            _ => None,
        })
        .flatten()
        .filter(|r| r.strike && r.revised)
        .collect()
}

fn change_bars(l: &DocumentLayout) -> usize {
    l.pages[0]
        .items
        .iter()
        .filter(|it| matches!(it, RenderCommand::Line { x1, x2, .. } if x1 == x2 && *x1 < 96.0))
        .count()
}

#[test]
fn test_deleted_text_is_drawn_but_not_part_of_the_text() {
    let m = docx(&para(&format!(
        "{}{}{}{}",
        run("El plazo es de "),
        del(1, "Ana", "treinta"),
        ins(2, "Luis", "sesenta"),
        run(" días.")
    )));
    let p = &paragraphs(&m)[0];
    assert_eq!(p.text, "El plazo es de sesenta días.");
    assert_eq!(p.deleted.len(), 1);
    assert_eq!(p.deleted[0].offset, 15);
    assert_eq!(p.deleted[0].run.text, "treinta");
    assert_eq!(p.deleted[0].revision.author, "Ana");
    assert_eq!(p.deleted[0].revision.kind, "delete");
    let inserted: Vec<_> = p.runs.iter().filter(|r| r.revision.is_some()).collect();
    assert_eq!(inserted.len(), 1);
    assert_eq!(inserted[0].text, "sesenta");
    assert_eq!(inserted[0].revision.as_ref().unwrap().author, "Luis");

    let l = layout(&m);
    let deleted = drawn_deletions(&l);
    assert_eq!(deleted.len(), 1);
    assert_eq!(deleted[0].text, "treinta");
    // The caret lines never contain the deleted text
    let runs = line_runs(&l);
    let caret_text: String = runs.iter().map(|r| r.text.as_str()).collect();
    assert_eq!(caret_text, "El plazo es de sesenta días.");
    // It sits between "de " and "sesenta", taking room on the line
    let before = runs.iter().find(|r| r.text.contains("de ")).unwrap();
    let after = runs.iter().find(|r| r.text == "sesenta").unwrap();
    assert!(deleted[0].x >= before.x + before.width - 0.01);
    assert!(after.x >= deleted[0].x + deleted[0].width - 0.01);
    // Inserted text is underlined in its author's color, deleted text in another one
    assert!(after.underline && after.revised);
    assert_ne!(after.color, deleted[0].color);
    assert_eq!(change_bars(&l), 1);
}

#[test]
fn test_a_deletion_inside_a_word_splits_it_there() {
    let m = docx(&para(&format!(
        "{}{}{}",
        run("Hel"),
        del(1, "Ana", "lo"),
        run("p")
    )));
    let l = layout(&m);
    let runs = line_runs(&l);
    let deleted = &drawn_deletions(&l)[0];
    let head = runs.iter().find(|r| r.text == "Hel").unwrap();
    let tail = runs.iter().find(|r| r.text == "p").unwrap();
    assert!(deleted.x >= head.x + head.width - 0.01);
    assert!(tail.x >= deleted.x + deleted.width - 0.01);
}

#[test]
fn test_removed_tabs_and_breaks_and_moves_are_not_text() {
    let m = docx(&para(&format!(
        "{}{}{}{}",
        run("A"),
        r#"<w:del w:id="1" w:author="Ana"><w:r><w:tab/><w:br/></w:r></w:del>"#,
        r#"<w:moveFrom w:id="2" w:author="Ana"><w:r><w:t>movido</w:t></w:r></w:moveFrom>"#,
        run("B")
    )));
    let p = &paragraphs(&m)[0];
    assert_eq!(p.text, "AB");
    assert_eq!(p.deleted.len(), 2);
    assert_eq!(p.deleted[1].revision.kind, "moveFrom");
}

#[test]
fn test_paragraph_and_format_revisions_are_recorded() {
    let m = docx(&format!(
        "{}{}",
        r#"<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:del w:id="5" w:author="Ana"/></w:rPr><w:pPrChange w:id="6" w:author="Luis"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>Uno</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="7" w:author="Luis"><w:rPr/></w:rPrChange></w:rPr><w:t>Dos</w:t></w:r></w:p>"#
    ));
    let ps = paragraphs(&m);
    assert_eq!(ps[0].mark_revision.as_ref().unwrap().kind, "delete");
    assert_eq!(ps[0].format_revision.as_ref().unwrap().author, "Luis");
    assert_eq!(ps[0].align, "center");
    let r = &ps[1].runs[0];
    assert!(r.bold);
    assert_eq!(r.format_revision.as_ref().unwrap().id, "7");
    assert_eq!(change_bars(&layout(&m)), 2);
}

#[test]
fn test_final_view_shows_the_text_as_if_accepted() {
    let m = docx(&para(&format!(
        "{}{}{}",
        run("Uno "),
        del(1, "Ana", "dos "),
        ins(2, "Ana", "tres")
    )));
    let l = layout_with(&m, false);
    assert!(drawn_deletions(&l).is_empty());
    assert_eq!(change_bars(&l), 0);
    assert!(line_runs(&l).iter().all(|r| !r.underline && !r.revised));
}

#[test]
fn test_paragraphs_with_changes_stay_editable_and_keep_the_deletion() {
    let mut m = docx(&para(&format!(
        "{}{}{}{}",
        run("Uno "),
        del(1, "Ana", "dos "),
        r#"<w:moveFrom w:id="2" w:author="Ana"><w:r><w:t>tres </w:t></w:r></w:moveFrom>"#,
        run("cuatro")
    )));
    assert_eq!(texts(&m), ["Uno cuatro"]);
    m.replace_range(0, 4, 0, 4, "cinco ").unwrap();
    assert_eq!(texts(&m), ["Uno cinco cuatro"]);
    let x = xml(&m);
    assert!(x.contains("<w:delText xml:space=\"preserve\">dos </w:delText>"));
    assert!(x.contains("<w:t>tres </w:t></w:r></w:moveFrom>"));
}

fn ids(m: &DocxModifier) -> Vec<(String, String)> {
    m.revisions()
        .unwrap()
        .into_iter()
        .map(|r| (r.kind, r.id))
        .collect()
}

#[test]
fn test_revisions_are_listed_with_their_place() {
    let m = docx(&para(&format!(
        "{}{}{}{}",
        run("El plazo es de "),
        del(1, "Ana", "treinta"),
        ins(2, "Luis", "sesenta"),
        run(" días.")
    )));
    let list = m.revisions().unwrap();
    assert_eq!(list.len(), 2);
    assert_eq!(list[0].id, "0:1");
    assert_eq!(list[0].kind, "delete");
    assert_eq!((list[0].offset, list[0].length), (15, 0));
    assert_eq!(list[0].text, "treinta");
    assert_eq!(list[1].id, "0:2");
    assert_eq!(list[1].kind, "insert");
    assert_eq!((list[1].offset, list[1].length), (15, 7));
    assert_eq!(list[1].author, "Luis");
    assert_eq!(list[1].date.as_deref(), Some("2026-11-30T10:00:00Z"));
}

#[test]
fn test_accepting_and_rejecting_insertions_and_deletions() {
    let body = para(&format!(
        "{}{}{}{}",
        run("El plazo es de "),
        del(1, "Ana", "treinta"),
        ins(2, "Luis", "sesenta"),
        run(" días.")
    ));

    // Accept both: the new text stays, the old one goes, no marks remain
    let mut m = docx(&body);
    m.resolve_revision("0:1", true).unwrap();
    m.resolve_revision("0:2", true).unwrap();
    assert_eq!(texts(&m), ["El plazo es de sesenta días."]);
    let x = xml(&m);
    assert!(!x.contains("w:ins") && !x.contains("w:del") && !x.contains("treinta"));
    assert!(m.revisions().unwrap().is_empty());

    // Reject both: the old text comes back as text, the new one goes
    let mut m = docx(&body);
    m.resolve_revision("0:2", false).unwrap();
    m.resolve_revision("0:1", false).unwrap();
    assert_eq!(texts(&m), ["El plazo es de treinta días."]);
    let x = xml(&m);
    assert!(x.contains("<w:t xml:space=\"preserve\">treinta</w:t>"));
    assert!(!x.contains("delText") && !x.contains("sesenta"));
}

#[test]
fn test_each_resolution_is_one_undo_step() {
    let mut m = docx(&para(&format!("{}{}", run("Uno "), ins(4, "Ana", "dos"))));
    let before = xml(&m);
    m.checkpoint(None);
    m.resolve_revision("0:4", false).unwrap();
    assert_eq!(texts(&m), ["Uno "]);
    assert!(m.undo().is_some());
    assert_eq!(xml(&m), before);
}

#[test]
fn test_paragraph_marks_join_paragraphs_when_they_go() {
    let deleted_mark = format!(
        r#"<w:p><w:pPr><w:rPr><w:del w:id="9" w:author="Ana"/></w:rPr></w:pPr>{}</w:p>{}"#,
        run("Uno"),
        para(&run(" dos"))
    );
    let mut m = docx(&deleted_mark);
    assert_eq!(
        ids(&m),
        [("paragraphDelete".to_string(), "0:9".to_string())]
    );
    m.resolve_revision("0:9", true).unwrap();
    assert_eq!(texts(&m), ["Uno dos"]);

    let mut m = docx(&deleted_mark);
    m.resolve_revision("0:9", false).unwrap();
    assert_eq!(texts(&m), ["Uno", " dos"]);
    assert!(!xml(&m).contains("w:del"));

    let inserted_mark = deleted_mark.replace("w:del ", "w:ins ");
    let mut m = docx(&inserted_mark);
    m.resolve_revision("0:9", false).unwrap();
    assert_eq!(texts(&m), ["Uno dos"]);
    let mut m = docx(&inserted_mark);
    m.resolve_revision("0:9", true).unwrap();
    assert_eq!(texts(&m), ["Uno", " dos"]);
}

#[test]
fn test_format_changes_restore_the_old_properties_when_rejected() {
    let body = format!(
        "{}{}",
        r#"<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="6" w:author="Luis"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Uno</w:t></w:r></w:p>"#,
        r#"<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="7" w:author="Luis"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>Dos</w:t></w:r></w:p>"#
    );
    let mut m = docx(&body);
    m.resolve_revision("0:6", false).unwrap();
    m.resolve_revision("1:7", false).unwrap();
    let ps = paragraphs(&m);
    assert_eq!(ps[0].align, "right");
    assert!(!ps[1].runs[0].bold && ps[1].runs[0].italic);
    assert!(!xml(&m).contains("Change"));

    let mut m = docx(&body);
    m.resolve_revision("0:6", true).unwrap();
    m.resolve_revision("1:7", true).unwrap();
    let ps = paragraphs(&m);
    assert_eq!(ps[0].align, "center");
    assert!(ps[1].runs[0].bold && !ps[1].runs[0].italic);
    assert!(!xml(&m).contains("Change"));
}

#[test]
fn test_moves_and_rows() {
    let body = format!(
        "{}{}",
        para(&format!(
            "{}{}{}",
            run("A "),
            r#"<w:moveFrom w:id="2" w:author="Ana"><w:r><w:t>movido </w:t></w:r></w:moveFrom>"#,
            r#"<w:moveTo w:id="3" w:author="Ana"><w:r><w:t>aquí</w:t></w:r></w:moveTo>"#
        )),
        r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>fila 1</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:trPr><w:del w:id="8" w:author="Ana"/></w:trPr><w:tc><w:p><w:r><w:t>fila 2</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>"#
    );
    let mut m = docx(&body);
    let kinds: Vec<String> = ids(&m).into_iter().map(|(k, _)| k).collect();
    assert_eq!(kinds, ["moveFrom", "moveTo", "rowDelete"]);
    let row = m
        .revisions()
        .unwrap()
        .into_iter()
        .find(|r| r.kind == "rowDelete")
        .unwrap();
    m.resolve_revision(&row.id, true).unwrap();
    assert!(!xml(&m).contains("fila 2"));
    assert!(xml(&m).contains("fila 1"));
    m.resolve_revision("0:2", true).unwrap();
    m.resolve_revision("0:3", true).unwrap();
    assert_eq!(texts(&m)[0], "A aquí");
}

#[test]
fn test_accept_or_reject_everything_or_one_author() {
    let body = para(&format!(
        "{}{}{}{}",
        run("Base "),
        ins(1, "Ana", "de Ana "),
        ins(2, "Luis", "de Luis "),
        del(3, "Luis", "borrado ")
    ));
    let mut m = docx(&body);
    assert_eq!(m.resolve_all_revisions(false, Some("Luis")).unwrap(), 2);
    assert_eq!(texts(&m), ["Base de Ana borrado "]);
    let left = m.revisions().unwrap();
    assert_eq!(left.len(), 1);
    assert_eq!(left[0].author, "Ana");

    let mut m = docx(&body);
    assert_eq!(m.resolve_all_revisions(true, None).unwrap(), 3);
    assert_eq!(texts(&m), ["Base de Ana de Luis "]);
    assert!(m.revisions().unwrap().is_empty());
}

#[test]
fn test_unknown_ids_are_an_error() {
    let mut m = docx(&para(&run("Sin cambios")));
    assert!(m.resolve_revision("0:99", true).is_err());
    assert!(m.resolve_revision("nada", true).is_err());
}
