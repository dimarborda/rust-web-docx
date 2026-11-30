//! Track changes mode: typing, deleting and the editing API record revisions of one author
//! instead of changing the text, and accepting or rejecting them gives back the expected text.

use rust_web_docx::docx_parser::{DocxModifier, KeyValuePair, NewParagraph, ParagraphUpdate};
use std::io::{Cursor, Write};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const DATE: &str = "2026-11-30T12:00:00Z";

fn package(body: &str, settings: Option<&str>) -> Vec<u8> {
    let document = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>"#
    );
    let mut buf = Cursor::new(Vec::new());
    {
        let mut zip = ZipWriter::new(&mut buf);
        let mut parts = vec![
            (
                "[Content_Types].xml".to_string(),
                r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#.to_string(),
            ),
            ("word/document.xml".to_string(), document),
        ];
        if let Some(s) = settings {
            parts.push((
                "word/settings.xml".to_string(),
                format!(
                    r#"<?xml version="1.0" encoding="UTF-8"?><w:settings {W}>{s}</w:settings>"#
                ),
            ));
        }
        for (name, content) in parts {
            zip.start_file(name, SimpleFileOptions::default()).unwrap();
            zip.write_all(content.as_bytes()).unwrap();
        }
        zip.finish().unwrap();
    }
    buf.into_inner()
}

fn docx(body: &str) -> DocxModifier {
    DocxModifier::from_bytes(&package(body, None)).unwrap()
}

/// A document with track changes on for "Ana"
fn tracked(body: &str) -> DocxModifier {
    let mut m = docx(body);
    m.set_track_changes(Some("Ana"), Some(DATE.to_string()));
    m
}

fn p(text: &str) -> String {
    format!(r#"<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#)
}

fn texts(m: &DocxModifier) -> Vec<String> {
    m.extract_paragraphs()
        .unwrap()
        .into_iter()
        .map(|p| p.text)
        .collect()
}

fn xml(m: &DocxModifier) -> String {
    m.get_file_string("word/document.xml").unwrap()
}

/// (kind, author, text) of every change
fn changes(m: &DocxModifier) -> Vec<(String, String, String)> {
    m.revisions()
        .unwrap()
        .into_iter()
        .map(|r| (r.kind, r.author, r.text))
        .collect()
}

fn change(kind: &str, author: &str, text: &str) -> (String, String, String) {
    (kind.to_string(), author.to_string(), text.to_string())
}

/// Texts after accepting (or rejecting) every change of a copy of `m`, saved and reopened
fn resolved(m: &DocxModifier, accept: bool) -> Vec<String> {
    let mut copy = DocxModifier::from_bytes(&m.to_bytes().unwrap()).unwrap();
    copy.resolve_all_revisions(accept, None).unwrap();
    let reopened = DocxModifier::from_bytes(&copy.to_bytes().unwrap()).unwrap();
    assert!(
        reopened.revisions().unwrap().is_empty(),
        "no changes may remain: {}",
        xml(&reopened)
    );
    texts(&reopened)
}

#[test]
fn test_typing_is_one_insertion_of_the_author() {
    let mut m = tracked(&p("Hola mundo"));
    m.replace_range(0, 4, 0, 4, " gran").unwrap();
    // Typing on, right after the new text, extends the same insertion
    m.replace_range(0, 9, 0, 9, "!").unwrap();
    assert_eq!(texts(&m), ["Hola gran! mundo"]);
    assert_eq!(changes(&m), [change("insert", "Ana", " gran!")]);
    let x = xml(&m);
    assert!(
        x.contains(&format!(r#"w:author="Ana" w:date="{DATE}""#)),
        "{x}"
    );
    assert_eq!(resolved(&m, true), ["Hola gran! mundo"]);
    assert_eq!(resolved(&m, false), ["Hola mundo"]);
}

#[test]
fn test_typing_at_the_start_and_in_an_empty_paragraph() {
    let mut m = tracked(&(p("mundo") + "<w:p/>"));
    m.replace_range(0, 0, 0, 0, "Hola ").unwrap();
    m.replace_range(1, 0, 1, 0, "Nuevo").unwrap();
    assert_eq!(texts(&m), ["Hola mundo", "Nuevo"]);
    assert_eq!(
        changes(&m),
        [
            change("insert", "Ana", "Hola "),
            change("insert", "Ana", "Nuevo")
        ]
    );
    assert_eq!(resolved(&m, false), ["mundo", ""]);
}

#[test]
fn test_deleting_keeps_the_text_as_a_deletion() {
    let mut m = tracked(&p("Hola gran mundo"));
    m.replace_range(0, 4, 0, 9, "").unwrap();
    assert_eq!(texts(&m), ["Hola mundo"]);
    assert_eq!(changes(&m), [change("delete", "Ana", " gran")]);
    assert!(xml(&m).contains(r#"<w:delText xml:space="preserve"> gran</w:delText>"#));
    assert_eq!(resolved(&m, true), ["Hola mundo"]);
    assert_eq!(resolved(&m, false), ["Hola gran mundo"]);
}

#[test]
fn test_deleting_your_own_insertion_leaves_no_trace() {
    let mut m = tracked(&p("Hola mundo"));
    m.replace_range(0, 4, 0, 4, " gran").unwrap();
    m.replace_range(0, 4, 0, 9, "").unwrap();
    assert_eq!(texts(&m), ["Hola mundo"]);
    assert!(changes(&m).is_empty(), "{}", xml(&m));
    assert!(!xml(&m).contains("<w:ins"), "{}", xml(&m));
}

#[test]
fn test_replacing_a_selection_deletes_then_inserts() {
    let mut m = tracked(&p("Pago en treinta días"));
    m.replace_range(0, 8, 0, 15, "sesenta").unwrap();
    assert_eq!(texts(&m), ["Pago en sesenta días"]);
    assert_eq!(
        changes(&m),
        [
            change("delete", "Ana", "treinta"),
            change("insert", "Ana", "sesenta")
        ]
    );
    // As in Word: the deleted text comes first
    let x = xml(&m);
    assert!(x.find("treinta").unwrap() < x.find("sesenta").unwrap());
    assert_eq!(resolved(&m, true), ["Pago en sesenta días"]);
    assert_eq!(resolved(&m, false), ["Pago en treinta días"]);
}

#[test]
fn test_new_text_takes_the_formatting_of_the_selection() {
    let mut m = tracked(
        r#"<w:p><w:r><w:t xml:space="preserve">Hola </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>mundo</w:t></w:r></w:p>"#,
    );
    m.replace_range(0, 5, 0, 10, "gente").unwrap();
    let para = &m.extract_paragraphs().unwrap()[0];
    assert!(para.runs.iter().any(|r| r.text == "gente" && r.bold));
}

#[test]
fn test_changes_of_another_author_nest_and_split() {
    let body = r#"<w:p><w:ins w:id="1" w:author="Luis" w:date="2026-11-29T10:00:00Z"><w:r><w:t>abcdef</w:t></w:r></w:ins></w:p>"#;
    // Deleting inside Luis's insertion: Ana's deletion goes inside it
    let mut m = tracked(body);
    m.replace_range(0, 2, 0, 4, "").unwrap();
    assert_eq!(texts(&m), ["abef"]);
    // Luis's insertion keeps its id: it is still one change
    assert_eq!(
        changes(&m),
        [
            change("insert", "Luis", "abef"),
            change("delete", "Ana", "cd")
        ]
    );
    assert!(xml(&m).contains(r#"<w:t xml:space="preserve">ab</w:t></w:r><w:del "#));
    assert_eq!(resolved(&m, true), ["abef"]);
    // Typing inside it: Luis's insertion is split around Ana's
    let mut m = tracked(body);
    m.replace_range(0, 3, 0, 3, "X").unwrap();
    assert_eq!(texts(&m), ["abcXdef"]);
    assert_eq!(
        changes(&m),
        [
            change("insert", "Luis", "abcdef"),
            change("insert", "Ana", "X")
        ]
    );
    // Not nested: Luis's insertion is closed before Ana's and opened again after it
    assert!(
        xml(&m).contains(r#"abc</w:t></w:r></w:ins><w:ins w:id="2" w:author="Ana""#),
        "{}",
        xml(&m)
    );
    assert_eq!(resolved(&m, true), ["abcXdef"]);
    assert_eq!(resolved(&m, false), [""]);
}

#[test]
fn test_enter_inserts_a_paragraph_mark_and_backspace_removes_it() {
    let mut m = tracked(&p("Primera segunda"));
    m.replace_range(0, 7, 0, 8, "\n").unwrap();
    assert_eq!(texts(&m), ["Primera", "segunda"]);
    let mut kinds: Vec<String> = changes(&m).into_iter().map(|c| c.0).collect();
    kinds.sort();
    assert_eq!(kinds, ["delete", "paragraphInsert"]);
    assert_eq!(resolved(&m, false), ["Primera segunda"]);
    assert_eq!(resolved(&m, true), ["Primera", "segunda"]);
    // Each half keeps only the changes it holds: no empty wrappers sharing an id
    let x = xml(&m);
    assert_eq!(x.matches("<w:del ").count(), 1, "{x}");
    assert!(
        !x.contains("\"></w:del>") && !x.contains("\"></w:ins>"),
        "{x}"
    );

    // Backspace at the start of the new paragraph takes back your own Enter
    let mut m = tracked(&p("Primera segunda"));
    m.replace_range(0, 7, 0, 7, "\n").unwrap();
    m.replace_range(0, 7, 1, 0, "").unwrap();
    assert_eq!(texts(&m), ["Primera segunda"]);
    assert!(changes(&m).is_empty(), "{}", xml(&m));
}

#[test]
fn test_backspace_between_original_paragraphs_deletes_the_mark() {
    let mut m = tracked(&(p("Uno") + &p("Dos")));
    m.replace_range(0, 3, 1, 0, "").unwrap();
    // The paragraphs stay apart until the change is accepted
    assert_eq!(texts(&m), ["Uno", "Dos"]);
    assert_eq!(changes(&m), [change("paragraphDelete", "Ana", "")]);
    assert_eq!(resolved(&m, true), ["UnoDos"]);
    assert_eq!(resolved(&m, false), ["Uno", "Dos"]);
    // A second Backspace does not add another change
    m.replace_range(0, 3, 1, 0, "").unwrap();
    assert_eq!(changes(&m).len(), 1);
}

#[test]
fn test_deleting_across_paragraphs() {
    let mut m = tracked(&(p("Alfa beta") + &p("Gamma") + &p("Delta épsilon")));
    m.replace_range(0, 5, 2, 6, "").unwrap();
    assert_eq!(texts(&m), ["Alfa ", "", "épsilon"]);
    assert_eq!(resolved(&m, true), ["Alfa épsilon"]);
    assert_eq!(resolved(&m, false), ["Alfa beta", "Gamma", "Delta épsilon"]);
}

#[test]
fn test_typing_several_paragraphs() {
    let mut m = tracked(&p("Inicio fin"));
    let caret = m.replace_range(0, 7, 0, 7, "uno\ndos\n").unwrap();
    assert_eq!(caret, (2, 0));
    assert_eq!(texts(&m), ["Inicio uno", "dos", "fin"]);
    assert_eq!(resolved(&m, false), ["Inicio fin"]);
}

#[test]
fn test_turning_it_off_edits_the_text_again() {
    let mut m = tracked(&p("Hola"));
    assert_eq!(m.tracking_author(), Some("Ana"));
    m.set_track_changes(None, None);
    assert_eq!(m.tracking_author(), None);
    m.replace_range(0, 4, 0, 4, "!").unwrap();
    assert_eq!(texts(&m), ["Hola!"]);
    assert!(changes(&m).is_empty());
}

#[test]
fn test_accepting_while_tracking_records_nothing_new() {
    let body = format!(
        "<w:p>{}{}</w:p>",
        r#"<w:r><w:t xml:space="preserve">Hola </w:t></w:r>"#,
        r#"<w:ins w:id="1" w:author="Luis" w:date="2026-11-29T10:00:00Z"><w:r><w:t>mundo</w:t></w:r></w:ins>"#
    );
    let mut m = tracked(&body);
    m.resolve_all_revisions(false, None).unwrap();
    assert_eq!(texts(&m), ["Hola "]);
    assert!(changes(&m).is_empty(), "{}", xml(&m));
    // and the mode is still on
    m.replace_range(0, 5, 0, 5, "x").unwrap();
    assert_eq!(changes(&m), [change("insert", "Ana", "x")]);
}

#[test]
fn test_new_ids_do_not_reuse_existing_ones() {
    let body = r#"<w:p><w:bookmarkStart w:id="41" w:name="marca"/><w:r><w:t>Hola</w:t></w:r><w:bookmarkEnd w:id="41"/></w:p>"#;
    let mut m = tracked(body);
    m.replace_range(0, 0, 0, 4, "Adiós").unwrap();
    let x = xml(&m);
    assert!(x.contains(r#"<w:del w:id="42""#), "{x}");
    assert!(x.contains(r#"<w:ins w:id="43""#), "{x}");
}

#[test]
fn test_each_change_is_one_undo_step() {
    let mut m = tracked(&p("Hola"));
    m.checkpoint(None);
    m.replace_range(0, 0, 0, 4, "Adiós").unwrap();
    m.undo().unwrap();
    assert_eq!(texts(&m), ["Hola"]);
    assert!(changes(&m).is_empty());
}

#[test]
fn test_the_editing_api_is_tracked_too() {
    // Paragraph updates change only what differs: "trei" → "sese"
    let mut m = tracked(&p("El plazo es de treinta días"));
    m.update_paragraphs(&[ParagraphUpdate {
        index: 0,
        text: "El plazo es de sesenta días".to_string(),
    }])
    .unwrap();
    assert_eq!(
        changes(&m),
        [
            change("delete", "Ana", "trei"),
            change("insert", "Ana", "sese")
        ]
    );

    // Template fields: one deletion and one insertion per field
    let mut m = tracked(&p("Firma {{nombre}} el {{fecha}}"));
    let result = m
        .batch_replace(&[
            KeyValuePair {
                key: "{{nombre}}".to_string(),
                value: "Ana Pérez".to_string(),
            },
            KeyValuePair {
                key: "{{fecha}}".to_string(),
                value: "1 de diciembre".to_string(),
            },
        ])
        .unwrap();
    assert_eq!(result.occurrences_replaced, 2);
    assert_eq!(texts(&m), ["Firma Ana Pérez el 1 de diciembre"]);
    assert_eq!(changes(&m).len(), 4);
    assert_eq!(resolved(&m, false), ["Firma {{nombre}} el {{fecha}}"]);

    // Deleting whole paragraphs marks their text and marks deleted
    let mut m = tracked(&(p("Uno") + &p("Dos") + &p("Tres")));
    m.delete_paragraphs(1, 1).unwrap();
    assert_eq!(texts(&m), ["Uno", "", "Tres"]);
    assert_eq!(resolved(&m, true), ["Uno", "Tres"]);
    assert_eq!(resolved(&m, false), ["Uno", "Dos", "Tres"]);

    // Replacing paragraphs: the new ones are inserted, the old ones deleted
    let mut m = tracked(&(p("Uno") + &p("Dos") + &p("Tres")));
    let new = |text: &str| NewParagraph {
        text: text.to_string(),
        ..serde_json::from_str("{\"text\":\"\"}").unwrap()
    };
    m.replace_paragraphs(1, 1, &[new("Dos bis"), new("Dos ter")])
        .unwrap();
    assert_eq!(resolved(&m, true), ["Uno", "Dos bis", "Dos ter", "Tres"]);
    assert_eq!(resolved(&m, false), ["Uno", "Dos", "Tres"]);
}

#[test]
fn test_table_cells_are_tracked() {
    let cell = |text: &str| format!("<w:tc>{}</w:tc>", p(text));
    let body = format!(
        "<w:tbl><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl>{}",
        cell("Precio"),
        cell("100"),
        p("")
    );
    let mut m = tracked(&body);
    m.set_table_cell(0, 0, 1, "150").unwrap();
    // Only what differs: "0" → "5"
    assert_eq!(
        changes(&m),
        [change("delete", "Ana", "0"), change("insert", "Ana", "5")]
    );
    assert_eq!(m.extract_tables().unwrap()[0].rows[0][1], "150");
    let mut copy = DocxModifier::from_bytes(&m.to_bytes().unwrap()).unwrap();
    copy.resolve_all_revisions(false, None).unwrap();
    assert_eq!(copy.extract_tables().unwrap()[0].rows[0][1], "100");
    assert!(changes(&copy).is_empty());
}

#[test]
fn test_the_setting_is_written_in_order_and_is_not_an_undo_step() {
    let bytes = package(
        &p("Hola"),
        Some(r#"<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>"#),
    );
    let mut m = DocxModifier::from_bytes(&bytes).unwrap();
    assert!(!m.document_tracks_changes());
    m.checkpoint(None);
    m.replace_range(0, 4, 0, 4, "!").unwrap();
    m.set_document_tracks_changes(true).unwrap();
    let settings = m.get_file_string("word/settings.xml").unwrap();
    assert!(
        settings.contains(r#"<w:zoom w:percent="100"/><w:trackRevisions/><w:defaultTabStop"#),
        "{settings}"
    );
    assert!(m.document_tracks_changes());
    m.undo().unwrap();
    assert!(m.document_tracks_changes());
    m.set_document_tracks_changes(false).unwrap();
    assert!(!m
        .get_file_string("word/settings.xml")
        .unwrap()
        .contains("trackRevisions"));
}
