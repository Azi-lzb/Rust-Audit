#[path = "range_import/batches.rs"]
mod batches;

use anyhow::{Context, Result};
use aspose_rea_xlsx::{
    independent_calc::recalculate_copy,
    xlsx_range_import::{
        import_range, set_workbook_calculation_properties, ImportFormulaMode, ImportRangeOptions,
        ImportRangeRequest, ImportStyleMode, RangeImportErrorKind as Kind,
        WorkbookCalculationProperties,
    },
    XlsxEditor,
};
use roxmltree::Document;
use rust_xlsxwriter::{Color, Format, Formula, Note, Workbook};
use sha2::{Digest, Sha256};
use std::{
    collections::BTreeMap,
    fs::{self, File},
    io::{Read, Write},
    path::{Path, PathBuf},
    sync::atomic::{AtomicU64, Ordering},
};
use zip::{write::SimpleFileOptions, ZipArchive, ZipWriter};

const SOURCE: &str = "源 模板";
const TARGET: &str = "目标 审核";
const REFERENCE: &str = "Reference Data";

struct Workspace(PathBuf);
impl Workspace {
    fn new() -> Result<Self> {
        static NEXT: AtomicU64 = AtomicU64::new(0);
        let name = format!(
            "rea-range-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, Ordering::Relaxed)
        );
        let parent = std::env::var_os("REA_RANGE_TEST_OUTPUT")
            .map(PathBuf::from)
            .unwrap_or_else(std::env::temp_dir);
        let path = parent.join(name);
        fs::create_dir_all(&path)?;
        Ok(Self(path))
    }
}
impl Drop for Workspace {
    fn drop(&mut self) {
        if std::env::var_os("REA_RANGE_TEST_OUTPUT").is_none() {
            let _ = fs::remove_dir_all(&self.0);
        }
    }
}

fn sha(path: &Path) -> Result<Vec<u8>> {
    Ok(Sha256::digest(fs::read(path)?).to_vec())
}

fn parts(path: &Path) -> Result<BTreeMap<String, Vec<u8>>> {
    let mut zip = ZipArchive::new(File::open(path)?)?;
    let mut files = BTreeMap::new();
    for i in 0..zip.len() {
        let mut item = zip.by_index(i)?;
        let mut bytes = Vec::new();
        item.read_to_end(&mut bytes)?;
        assert!(files.insert(item.name().to_owned(), bytes).is_none());
    }
    Ok(files)
}

fn write_parts(path: &Path, files: &BTreeMap<String, Vec<u8>>) -> Result<()> {
    let mut zip = ZipWriter::new(File::create(path)?);
    for (name, bytes) in files {
        zip.start_file(name, SimpleFileOptions::default())?;
        zip.write_all(bytes)?;
    }
    zip.finish()?;
    Ok(())
}

fn text<'a>(files: &'a BTreeMap<String, Vec<u8>>, name: &str) -> Result<&'a str> {
    Ok(std::str::from_utf8(
        files.get(name).context("part missing")?,
    )?)
}

fn patch(xml: &str, before: &str, after: &str) -> Vec<u8> {
    assert!(xml.contains(before), "missing fixture token {before}");
    xml.replacen(before, after, 1).into_bytes()
}

fn source(path: &Path) -> Result<()> {
    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(SOURCE)?;
    sheet.write_string(1, 1, "源共享 _x000A_ 和中文")?;
    sheet.insert_note(1, 1, &Note::new("源正文\n含 < > &").set_author("作者甲"))?;
    sheet.write_number_with_format(
        1,
        2,
        123.625,
        &Format::new().set_background_color(Color::Red),
    )?;
    sheet.write_boolean(1, 3, true)?;
    sheet.insert_note(1, 3, &Note::new("第二条").set_author("作者乙"))?;
    sheet.write_formula(
        1,
        4,
        Formula::new("=SUM(B2, 'Reference Data'!$B$2) + 1").set_result("55"),
    )?;
    sheet.write_formula(2, 1, Formula::new("=$B2+C$2").set_result("31"))?;
    sheet.write_number(2, 3, 0)?;
    sheet.insert_note(3, 1, &Note::new("空白格的批注").set_author("作者乙"))?;
    sheet.insert_note(0, 0, &Note::new("源范围外").set_author("不要迁入"))?;
    book.add_worksheet()
        .set_name(REFERENCE)?
        .write_number(1, 1, 1)?;
    book.save(path)?;
    Ok(())
}

fn target(path: &Path) -> Result<()> {
    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(TARGET)?;
    sheet.write_string(0, 0, "目标共享字串")?;
    sheet.write_string_with_format(
        4,
        3,
        "old D5",
        &Format::new().set_background_color(Color::Green),
    )?;
    sheet.insert_note(4, 3, &Note::new("旧批注").set_author("目标作者"))?;
    sheet.write_string(5, 4, "clear me")?;
    sheet.insert_note(5, 4, &Note::new("范围内旧批注").set_author("目标作者"))?;
    sheet.write_formula(4, 6, Formula::new("=10+20").set_result("30"))?;
    sheet.write_formula(10, 10, Formula::new("=3+4").set_result("7"))?;
    sheet.insert_note(10, 10, &Note::new("目标范围外").set_author("原作者"))?;
    let other = book.add_worksheet().set_name(REFERENCE)?;
    other.write_number(1, 1, 7)?;
    other.insert_note(1, 1, &Note::new("另一表").set_author("另一作者"))?;
    book.save(path)?;
    let mut archive = parts(path)?;
    let part = "xl/workbook.xml";
    let xml = patch(
        text(&archive, part)?,
        "<calcPr ",
        "<calcPr calcMode=\"manual\" calcOnSave=\"0\" ",
    );
    archive.insert(part.to_owned(), xml);
    write_parts(path, &archive)
}

fn request() -> ImportRangeRequest<'static> {
    ImportRangeRequest {
        source_sheet: SOURCE,
        source_range: "B2:E4",
        target_sheet: TARGET,
        target_start: "D5",
        options: ImportRangeOptions::default(),
    }
}

fn cell<'a>(doc: &'a Document<'a>, address: &str) -> roxmltree::Node<'a, 'a> {
    doc.descendants()
        .find(|node| node.has_tag_name("c") && node.attribute("r") == Some(address))
        .unwrap()
}

fn content<'a>(node: roxmltree::Node<'a, '_>, tag: &str) -> Option<&'a str> {
    node.descendants()
        .find(|node| node.has_tag_name(tag))
        .and_then(|node| node.text())
}

fn note_map(xml: &str) -> Result<BTreeMap<String, (String, String)>> {
    let doc = Document::parse(xml)?;
    let authors: Vec<_> = doc
        .descendants()
        .filter(|node| node.has_tag_name("author"))
        .map(|node| node.text().unwrap_or_default())
        .collect();
    doc.descendants()
        .filter(|node| node.has_tag_name("comment"))
        .map(|note| {
            let id: usize = note.attribute("authorId").unwrap().parse()?;
            Ok((
                note.attribute("ref").unwrap().to_owned(),
                (
                    authors[id].to_owned(),
                    note.descendants()
                        .filter(|node| node.has_tag_name("t"))
                        .filter_map(|node| node.text())
                        .collect(),
                ),
            ))
        })
        .collect()
}

#[test]
fn s1_f01_candidate_round_trips_contents_and_note_relationships() -> Result<()> {
    let folder = Workspace::new()?;
    let source_path = folder.0.join("template.xlsx");
    let target_path = folder.0.join("audit.xlsx");
    let candidate = folder.0.join("candidate.xlsx");
    source(&source_path)?;
    target(&target_path)?;
    let hashes = (sha(&source_path)?, sha(&target_path)?);
    let source_editor = XlsxEditor::open(&source_path)?;
    let mut editor = XlsxEditor::open(&target_path)?;
    let summary = import_range(&source_editor, &mut editor, request())?;
    assert_eq!(summary.target_range, "D5:G7");
    assert_eq!(
        (
            summary.values_written,
            summary.formulas_written,
            summary.blank_cells_written
        ),
        (4, 2, 6)
    );
    assert_eq!((summary.comments_copied, summary.comments_removed), (3, 1));
    set_workbook_calculation_properties(
        &mut editor,
        WorkbookCalculationProperties {
            full_calc_on_load: Some(true),
            force_full_calc: Some(true),
        },
    )?;
    assert!(!candidate.exists());
    editor.save_new(&candidate)?;
    assert!(editor.save_new(&candidate).is_err());
    assert_eq!(hashes, (sha(&source_path)?, sha(&target_path)?));

    let before = parts(&target_path)?;
    let after = parts(&candidate)?;
    for name in [
        "xl/sharedStrings.xml",
        "xl/styles.xml",
        "xl/worksheets/sheet2.xml",
        "xl/worksheets/_rels/sheet2.xml.rels",
        "xl/comments2.xml",
        "xl/drawings/vmlDrawing2.vml",
    ] {
        assert_eq!(before.get(name), after.get(name), "{name}");
    }
    let old = Document::parse(text(&before, "xl/worksheets/sheet1.xml")?)?;
    let sheet = Document::parse(text(&after, "xl/worksheets/sheet1.xml")?)?;
    assert_eq!(cell(&sheet, "D5").attribute("t"), Some("inlineStr"));
    assert_eq!(
        content(cell(&sheet, "D5"), "t"),
        Some("源共享 _x005F_x000A_ 和中文")
    );
    assert_eq!(
        cell(&sheet, "D5").attribute("s"),
        cell(&old, "D5").attribute("s")
    );
    assert_eq!(content(cell(&sheet, "E5"), "v"), Some("123.625"));
    assert_eq!(cell(&sheet, "F5").attribute("t"), Some("b"));
    assert_eq!(content(cell(&sheet, "F5"), "v"), Some("1"));
    assert_eq!(
        content(cell(&sheet, "G5"), "f"),
        Some("SUM(B2, 'Reference Data'!$B$2) + 1")
    );
    assert!(content(cell(&sheet, "G5"), "v").is_none());
    assert_eq!(content(cell(&sheet, "D6"), "f"), Some("$B2+C$2"));
    assert!(content(cell(&sheet, "E6"), "v").is_none());
    assert!(content(cell(&sheet, "E6"), "t").is_none());
    assert_eq!(content(cell(&sheet, "F6"), "v"), Some("0"));
    assert!(content(cell(&sheet, "D7"), "v").is_none());
    assert_eq!(content(cell(&sheet, "K11"), "v"), Some("7"));

    let notes = note_map(text(&after, "xl/comments1.xml")?)?;
    let from = note_map(text(&parts(&source_path)?, "xl/comments1.xml")?)?;
    let existing = note_map(text(&before, "xl/comments1.xml")?)?;
    assert_eq!(
        notes,
        BTreeMap::from([
            ("D5".to_owned(), from["B2"].clone()),
            ("F5".to_owned(), from["D2"].clone()),
            ("D7".to_owned(), from["B4"].clone()),
            ("K11".to_owned(), existing["K11"].clone()),
        ])
    );
    let vml = Document::parse(text(&after, "xl/drawings/vmlDrawing1.vml")?)?;
    let coords: std::collections::BTreeSet<_> = vml
        .descendants()
        .filter(|node| node.has_tag_name("ClientData"))
        .map(|node| {
            (
                content(node, "Row").unwrap(),
                content(node, "Column").unwrap(),
            )
        })
        .collect();
    assert_eq!(
        coords,
        std::collections::BTreeSet::from([("4", "3"), ("4", "5"), ("6", "3"), ("10", "10")])
    );
    let rels = text(&after, "xl/worksheets/_rels/sheet1.xml.rels")?;
    assert!(rels.contains("comments1.xml") && rels.contains("vmlDrawing1.vml"));
    let content_types = text(&after, "[Content_Types].xml")?;
    assert!(
        content_types.contains("/xl/comments1.xml") && content_types.contains("Extension=\"vml\"")
    );
    let workbook = Document::parse(text(&after, "xl/workbook.xml")?)?;
    let calc = workbook
        .descendants()
        .find(|node| node.has_tag_name("calcPr"))
        .unwrap();
    assert_eq!(calc.attribute("calcMode"), Some("manual"));
    assert_eq!(calc.attribute("calcOnSave"), Some("0"));
    assert_eq!(calc.attribute("fullCalcOnLoad"), Some("1"));
    assert_eq!(calc.attribute("forceFullCalc"), Some("1"));
    Ok(())
}

#[test]
fn explicit_translation_and_sparse_copy_keep_the_default_contract() -> Result<()> {
    let folder = Workspace::new()?;
    let template = folder.0.join("template.xlsx");
    let original = folder.0.join("audit.xlsx");
    let output = folder.0.join("translated.xlsx");
    source(&template)?;
    target(&original)?;
    let source = XlsxEditor::open(&template)?;
    let mut target = XlsxEditor::open(&original)?;
    let options = ImportRangeOptions {
        formula_mode: ImportFormulaMode::TranslateRelativeA1,
        materialize_blank_cells: false,
        copy_comments: false,
        ..Default::default()
    };
    let summary = import_range(
        &source,
        &mut target,
        ImportRangeRequest {
            options,
            ..request()
        },
    )?;
    assert_eq!(
        (summary.formulas_written, summary.blank_cells_written),
        (2, 0)
    );
    target.save_new(&output)?;
    let archive = parts(&output)?;
    let sheet = Document::parse(text(&archive, "xl/worksheets/sheet1.xml")?)?;
    assert_eq!(
        content(cell(&sheet, "G5"), "f"),
        Some("SUM(D5, 'Reference Data'!$B$2) + 1")
    );
    assert_eq!(content(cell(&sheet, "D6"), "f"), Some("$B5+E$2"));
    assert_eq!(cell(&sheet, "E6").attribute("t"), Some("s"));
    assert_eq!(
        text(&archive, "xl/comments1.xml")?,
        text(&parts(&original)?, "xl/comments1.xml")?
    );
    Ok(())
}

#[test]
fn missing_target_note_parts_are_created_without_reusing_other_sheet_ids() -> Result<()> {
    let folder = Workspace::new()?;
    let template = folder.0.join("template.xlsx");
    let original = folder.0.join("audit.xlsx");
    let candidate = folder.0.join("candidate.xlsx");
    source(&template)?;
    let mut source_parts = parts(&template)?;
    // A logical legacy note can be read without the source's drawing.
    for (name, tag) in [
        ("xl/worksheets/sheet1.xml", "legacyDrawing"),
        ("xl/worksheets/_rels/sheet1.xml.rels", "Relationship"),
    ] {
        let xml = text(&source_parts, name)?;
        let document = Document::parse(xml)?;
        let link = document
            .descendants()
            .find(|node| {
                node.has_tag_name(tag)
                    && (tag != "Relationship"
                        || node
                            .attribute("Type")
                            .is_some_and(|value| value.ends_with("/vmlDrawing")))
            })
            .unwrap();
        let mut updated = xml.to_owned();
        updated.replace_range(link.range(), "");
        source_parts.insert(name.to_owned(), updated.into_bytes());
    }
    source_parts.remove("xl/drawings/vmlDrawing1.vml");
    write_parts(&template, &source_parts)?;
    let mut book = Workbook::new();
    book.add_worksheet()
        .set_name(TARGET)?
        .write_string(0, 0, "untouched")?;
    let other = book.add_worksheet().set_name(REFERENCE)?;
    other.insert_note(0, 1, &Note::new("owned by other sheet").set_author("prior"))?;
    book.save(&original)?;
    let source = XlsxEditor::open(&template)?;
    let mut target = XlsxEditor::open(&original)?;
    import_range(&source, &mut target, request())?;
    target.save_new(&candidate)?;
    let before = parts(&original)?;
    let after = parts(&candidate)?;
    assert_eq!(before["xl/comments1.xml"], after["xl/comments1.xml"]);
    assert_eq!(
        before["xl/drawings/vmlDrawing1.vml"],
        after["xl/drawings/vmlDrawing1.vml"]
    );
    assert_eq!(note_map(text(&after, "xl/comments2.xml")?)?.len(), 3);
    let refs = text(&after, "xl/worksheets/_rels/sheet1.xml.rels")?;
    assert!(refs.contains("comments2.xml") && refs.contains("vmlDrawing2.vml"));
    let doc = Document::parse(text(&after, "xl/worksheets/sheet1.xml")?)?;
    let drawing_id = doc
        .descendants()
        .find(|n| n.has_tag_name("legacyDrawing"))
        .unwrap()
        .attributes()
        .find(|a| a.name() == "id")
        .unwrap()
        .value();
    let rels = Document::parse(refs)?;
    assert!(rels
        .descendants()
        .any(|n| n.attribute("Id") == Some(drawing_id)
            && n.attribute("Target")
                .is_some_and(|name| name.ends_with("vmlDrawing2.vml"))));
    assert!(text(&after, "[Content_Types].xml")?.contains("/xl/comments2.xml"));
    Ok(())
}

#[test]
fn rejects_unsupported_options_names_links_and_unresolved_sheets() -> Result<()> {
    let folder = Workspace::new()?;
    let template = folder.0.join("template.xlsx");
    let original = folder.0.join("audit.xlsx");
    source(&template)?;
    target(&original)?;
    let original_sha = sha(&original)?;
    let mut editor = XlsxEditor::open(&original)?;
    let fixture = XlsxEditor::open(&template)?;
    let old = editor.read_cell(TARGET, "D5")?;
    let unsupported = [
        ImportRangeOptions {
            style_mode: ImportStyleMode::Basic,
            ..Default::default()
        },
        ImportRangeOptions {
            style_mode: ImportStyleMode::Full,
            ..Default::default()
        },
        ImportRangeOptions {
            copy_merges: true,
            ..Default::default()
        },
        ImportRangeOptions {
            copy_row_heights: true,
            ..Default::default()
        },
        ImportRangeOptions {
            copy_column_widths: true,
            ..Default::default()
        },
        ImportRangeOptions {
            copy_row_hidden: true,
            ..Default::default()
        },
        ImportRangeOptions {
            copy_column_hidden: true,
            ..Default::default()
        },
        ImportRangeOptions {
            copy_outline_levels: true,
            ..Default::default()
        },
        ImportRangeOptions {
            copy_all_row_dimensions: true,
            ..Default::default()
        },
        ImportRangeOptions {
            copy_all_column_dimensions: true,
            ..Default::default()
        },
        ImportRangeOptions {
            hide_zero: true,
            ..Default::default()
        },
    ];
    for options in unsupported {
        let result = import_range(
            &fixture,
            &mut editor,
            ImportRangeRequest {
                options,
                ..request()
            },
        );
        assert_eq!(result.unwrap_err().kind, Kind::UnsupportedOption);
    }
    assert_eq!(
        import_range(
            &fixture,
            &mut editor,
            ImportRangeRequest {
                target_start: "XFD1048576",
                ..request()
            }
        )
        .unwrap_err()
        .kind,
        Kind::InvalidRange
    );
    assert_eq!(
        import_range(
            &fixture,
            &mut editor,
            ImportRangeRequest {
                target_sheet: "Missing",
                ..request()
            }
        )
        .unwrap_err()
        .kind,
        Kind::WorksheetNotFound
    );
    for (index, (formula, kind)) in [
        ("=AuditDefinition+1", Kind::UnsupportedFormula),
        ("='[Other.xlsx]Reference Data'!A1", Kind::UnsupportedFormula),
        ("=SUM('Sheet1:Sheet2'!A1)", Kind::UnsupportedFormula),
        ("=OFFSET(A1,0,0)", Kind::UnsupportedFormula),
        ("=Table1[Amount]", Kind::UnsupportedFormula),
        ("='Only In Template'!A1", Kind::UnresolvedWorksheetReference),
    ]
    .into_iter()
    .enumerate()
    {
        let input = folder.0.join(format!("references-{index}.xlsx"));
        let mut workbook = Workbook::new();
        workbook
            .add_worksheet()
            .set_name(SOURCE)?
            .write_formula(1, 1, formula)?;
        workbook.add_worksheet().set_name("Only In Template")?;
        workbook.define_name("AuditDefinition", "='Only In Template'!$A$1")?;
        workbook.save(&input)?;
        let hash = sha(&input)?;
        let result = import_range(&XlsxEditor::open(&input)?, &mut editor, request()).unwrap_err();
        assert_eq!(result.kind, kind, "{result}");
        assert_eq!(result.cell.as_deref(), Some("B2"));
        assert_eq!(sha(&input)?, hash);
    }
    assert_eq!(editor.read_cell(TARGET, "D5")?, old);
    assert_eq!(sha(&original)?, original_sha);
    assert!(!folder.0.join("candidate.xlsx").exists());
    Ok(())
}

#[test]
fn imports_shared_followers_and_preserves_survivors_of_target_group() -> Result<()> {
    let folder = Workspace::new()?;
    let source_path = folder.0.join("shared-template.xlsx");
    let target_path = folder.0.join("shared-target.xlsx");
    let candidate = folder.0.join("shared-candidate.xlsx");
    let worksheet = "xl/worksheets/sheet1.xml";
    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(SOURCE)?;
    sheet.write_formula(1, 1, Formula::new("=$A1+C$1"))?;
    sheet.write_formula(2, 1, Formula::new("=$A2+C$1").set_result("12"))?;
    sheet.write_formula(3, 1, Formula::new("=$A3+C$1").set_result("13"))?;
    sheet.write_formula(3, 2, Formula::new("=4+5").set_result("9"))?;
    book.save(&source_path)?;
    let mut archive = parts(&source_path)?;
    let xml = text(&archive, worksheet)?
        .replace(
            "<f>$A1+C$1</f>",
            r#"<f t="shared" ref="B2:B4" si="7">$A1+C$1</f>"#,
        )
        .replace(r#"<f>$A2+C$1</f>"#, r#"<f t="shared" si="7"/>"#)
        .replace(r#"<f>$A3+C$1</f>"#, r#"<f t="shared" si="7"/>"#)
        .replace("<f>4+5</f>", r#"<f t="shared" ref="C4" si="9">4+5</f>"#);
    assert_eq!(xml.matches(r#"si="7""#).count(), 3);
    archive.insert(worksheet.to_owned(), xml.into_bytes());
    write_parts(&source_path, &archive)?;

    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(TARGET)?;
    sheet.write_formula(4, 3, Formula::new("=D$1+C5"))?;
    sheet.write_formula(5, 3, Formula::new("=D$1+C6"))?;
    sheet.write_formula_with_format(
        6,
        3,
        Formula::new("=D$1+C7").set_result("203"),
        &Format::new().set_bold(),
    )?;
    sheet.write_formula(6, 4, Formula::new("=1+2").set_result("3"))?;
    book.save(&target_path)?;
    let mut archive = parts(&target_path)?;
    let xml = text(&archive, worksheet)?
        .replace(
            "<f>D$1+C5</f>",
            r#"<f t="shared" ref="D5:D7" si="7">D$1+C5</f>"#,
        )
        .replace(r#"<f>D$1+C6</f>"#, r#"<f t="shared" si="7"/>"#)
        .replace(r#"<f>D$1+C7</f>"#, r#"<f t="shared" si="7"/>"#)
        .replace("<f>1+2</f>", r#"<f t="shared" ref="E7" si="8">1+2</f>"#);
    assert_eq!(xml.matches(r#"si="7""#).count(), 3);
    assert!(xml.contains(r#"si="8""#));
    archive.insert(worksheet.to_owned(), xml.into_bytes());
    write_parts(&target_path, &archive)?;
    let hashes = (sha(&source_path)?, sha(&target_path)?);

    let template = XlsxEditor::open(&source_path)?;
    let mut editor = XlsxEditor::open(&target_path)?;
    let shared_range = ImportRangeRequest {
        source_range: "B3:B4",
        ..request()
    };
    let summary = import_range(&template, &mut editor, shared_range)?;
    assert_eq!(summary.formulas_written, 2);
    editor.save_new(&candidate)?;
    let before = Document::parse(text(&archive, worksheet)?)?;
    let output = parts(&candidate)?;
    let xml = text(&output, worksheet)?;
    let sheet = Document::parse(xml)?;
    assert_eq!(content(cell(&sheet, "D5"), "f"), Some("$A2+C$1"));
    assert_eq!(content(cell(&sheet, "D6"), "f"), Some("$A3+C$1"));
    assert_eq!(content(cell(&sheet, "D7"), "f"), Some("D$1+C7"));
    assert_eq!(content(cell(&sheet, "D7"), "v"), Some("203"));
    assert_eq!(
        cell(&sheet, "D7").attribute("s"),
        cell(&before, "D7").attribute("s")
    );
    assert!(!xml.contains(r#"si="7""#));
    assert!(xml.contains(r#"<f t="shared" ref="E7" si="8">1+2</f>"#));

    let mut translated = XlsxEditor::open(&target_path)?;
    let mut options = shared_range.options;
    options.formula_mode = ImportFormulaMode::TranslateRelativeA1;
    import_range(
        &template,
        &mut translated,
        ImportRangeRequest {
            options,
            ..shared_range
        },
    )?;
    assert_eq!(
        translated
            .read_cell(TARGET, "D5")?
            .unwrap()
            .formula
            .as_deref(),
        Some("$A4+E$1")
    );

    let summary = import_range(
        &template,
        &mut translated,
        ImportRangeRequest {
            source_range: "B4:C4",
            target_start: "G8",
            options: ImportRangeOptions {
                copy_formulas: false,
                ..shared_range.options
            },
            ..shared_range
        },
    )?;
    assert_eq!((summary.values_written, summary.formulas_written), (2, 0));
    let cached = translated.read_cell(TARGET, "G8")?.unwrap();
    assert_eq!(cached.value.as_deref(), Some("13"));
    assert!(cached.formula.is_none());

    import_range(
        &template,
        &mut translated,
        ImportRangeRequest {
            source_range: "C4",
            target_start: "H8",
            ..shared_range
        },
    )?;
    assert_eq!(
        translated
            .read_cell(TARGET, "H8")?
            .unwrap()
            .formula
            .as_deref(),
        Some("4+5")
    );
    assert_eq!(hashes, (sha(&source_path)?, sha(&target_path)?));
    Ok(())
}

#[test]
fn imports_notes_into_a_drawing_with_inline_shape_types() -> Result<()> {
    let folder = Workspace::new()?;
    let source_path = folder.0.join("template.xlsx");
    let target_path = folder.0.join("inline-note-target.xlsx");
    let candidate = folder.0.join("inline-note-candidate.xlsx");
    source(&source_path)?;
    target(&target_path)?;
    let mut archive = parts(&target_path)?;
    let part = "xl/drawings/vmlDrawing1.vml";
    let xml = text(&archive, part)?;
    let doc = Document::parse(xml)?;
    let shape_type = doc
        .descendants()
        .find(|node| node.has_tag_name("shapetype"))
        .context("fixture note shape definition is missing")?;
    let xml = xml.replace(&xml[shape_type.range()], "").replace(
        r##"type="#_x0000_t202""##,
        r##"type="#_x0000_t202" o:spt="202""##,
    );
    archive.insert(part.to_owned(), xml.into_bytes());
    write_parts(&target_path, &archive)?;
    let hashes = (sha(&source_path)?, sha(&target_path)?);

    let template = XlsxEditor::open(&source_path)?;
    let mut editor = XlsxEditor::open(&target_path)?;
    let summary = import_range(&template, &mut editor, request())?;
    assert_eq!((summary.comments_copied, summary.comments_removed), (3, 1));
    editor.save_new(&candidate)?;
    let output = parts(&candidate)?;
    let doc = Document::parse(text(&output, part)?)?;
    assert!(!doc.descendants().any(|node| node.has_tag_name("shapetype")));
    let shapes: Vec<_> = doc
        .descendants()
        .filter(|node| node.has_tag_name("shape"))
        .collect();
    assert_eq!(shapes.len(), 4);
    assert!(shapes.into_iter().all(|node| {
        node.attribute(("urn:schemas-microsoft-com:office:office", "spt")) == Some("202")
    }));
    let notes = note_map(text(&output, "xl/comments1.xml")?)?;
    let template_notes = note_map(text(&parts(&source_path)?, "xl/comments1.xml")?)?;
    let existing_notes = note_map(text(&archive, "xl/comments1.xml")?)?;
    assert_eq!(notes.len(), 4);
    for (destination, origin) in [("D5", "B2"), ("F5", "D2"), ("D7", "B4")] {
        assert_eq!(notes[destination], template_notes[origin]);
    }
    assert_eq!(notes["K11"], existing_notes["K11"]);
    assert_eq!(hashes, (sha(&source_path)?, sha(&target_path)?));
    Ok(())
}

#[test]
fn preserves_unedited_notes_with_an_unrecognized_drawing_type() -> Result<()> {
    let folder = Workspace::new()?;
    let source_path = folder.0.join("template.xlsx");
    let target_path = folder.0.join("target.xlsx");
    let candidate = folder.0.join("candidate.xlsx");
    source(&source_path)?;
    target(&target_path)?;
    let mut archive = parts(&target_path)?;
    let drawing = "xl/drawings/vmlDrawing1.vml";
    let opaque = text(&archive, drawing)?.replace("_x0000_t202", "custom-note-type");
    archive.insert(drawing.to_owned(), opaque.into_bytes());
    write_parts(&target_path, &archive)?;

    let template = XlsxEditor::open(&source_path)?;
    let mut editor = XlsxEditor::open(&target_path)?;
    let mut request = request();
    request.source_range = "B3";
    request.target_start = "O20";
    let summary = import_range(&template, &mut editor, request)?;
    assert_eq!((summary.comments_copied, summary.comments_removed), (0, 0));
    editor.save_new(&candidate)?;
    let output = parts(&candidate)?;
    for name in [
        drawing,
        "xl/comments1.xml",
        "xl/worksheets/_rels/sheet1.xml.rels",
    ] {
        assert_eq!(output[name], archive[name], "{name}");
    }
    let sheet = Document::parse(text(&output, "xl/worksheets/sheet1.xml")?)?;
    assert_eq!(content(cell(&sheet, "O20"), "f"), Some("$B2+C$2"));
    Ok(())
}

#[test]
fn recalculates_imported_indirect_address_and_cell_formulas() -> Result<()> {
    const BALANCE: &str = "存量数据";
    const DETAILS: &str = "发生额明细";
    const PEERS: &str = "同业信息";

    let folder = Workspace::new()?;
    let source_path = folder.0.join("dynamic-template.xlsx");
    let target_path = folder.0.join("dynamic-input.xlsx");
    let candidate = folder.0.join("dynamic-candidate.xlsx");
    let recalculated = folder.0.join("dynamic-recalculated.xlsx");
    let address = r#"SUM(INDIRECT("发生额明细!"&ADDRESS(ROW(E5),COLUMN(E5))))"#;
    let cell_address = r#"INDIRECT("存量数据!"&CELL("address",C5))"#;
    let range_total = r#"SUM(INDIRECT("发生额明细!E5:E6"))"#;
    let missing = r#"INDIRECT("'[missing.xlsx]发生额明细'!E5")"#;

    let mut book = Workbook::new();
    let balance = book.add_worksheet().set_name(BALANCE)?;
    balance.write_formula(4, 13, Formula::new(address).set_result("999"))?;
    balance.write_formula(5, 13, range_total)?;
    balance.write_formula(6, 13, missing)?;
    book.add_worksheet()
        .set_name(PEERS)?
        .write_formula(4, 6, cell_address)?;
    book.save(&source_path)?;

    let mut book = Workbook::new();
    book.add_worksheet()
        .set_name(BALANCE)?
        .write_number(4, 2, 7)?;
    let details = book.add_worksheet().set_name(DETAILS)?;
    details.write_number(4, 4, 11)?;
    details.write_number(5, 4, 13)?;
    book.add_worksheet().set_name(PEERS)?;
    book.save(&target_path)?;
    let inputs = (sha(&source_path)?, sha(&target_path)?);

    let source = XlsxEditor::open(&source_path)?;
    let mut editor = XlsxEditor::open(&target_path)?;
    for (sheet, range, start) in [(BALANCE, "N5:N7", "N5"), (PEERS, "G5", "G5")] {
        import_range(
            &source,
            &mut editor,
            ImportRangeRequest {
                source_sheet: sheet,
                source_range: range,
                target_sheet: sheet,
                target_start: start,
                options: ImportRangeOptions::default(),
            },
        )?;
    }
    editor.save_new(&candidate)?;
    assert_eq!(recalculate_copy(&candidate, &recalculated)?, 4);

    let result = XlsxEditor::open(&recalculated)?;
    for (sheet, coord, formula, cached) in [
        (BALANCE, "N5", address, "11"),
        (BALANCE, "N6", range_total, "24"),
        (BALANCE, "N7", missing, "#REF!"),
        (PEERS, "G5", cell_address, "7"),
    ] {
        let record = result.read_cell(sheet, coord)?.context("formula cell missing")?;
        assert_eq!(record.formula.as_deref(), Some(formula));
        assert_eq!(record.value.as_deref(), Some(cached));
    }
    assert_eq!(inputs, (sha(&source_path)?, sha(&target_path)?));
    Ok(())
}

#[test]
fn refuses_grouped_regions_merges_and_threaded_comments() -> Result<()> {
    let folder = Workspace::new()?;
    let template = folder.0.join("template.xlsx");
    let original = folder.0.join("audit.xlsx");
    source(&template)?;
    target(&original)?;
    let original_sha = sha(&original)?;
    let mut target = XlsxEditor::open(&original)?;
    let original_value = target.read_cell(TARGET, "D5")?;
    let base = parts(&template)?;
    let path = "xl/worksheets/sheet1.xml";
    for (index, (before, after, kind)) in [
        (
            "<f>$B2+C$2</f>",
            "<f t=\"shared\" si=\"1\"/>",
            Kind::UnsupportedFormula,
        ),
        (
            "<f>$B2+C$2</f>",
            "<f t=\"array\" ref=\"B3:C4\">$B2+C$2</f>",
            Kind::UnsupportedFormula,
        ),
        ("<c r=\"B3\"", "<c cm=\"1\" r=\"B3\"", Kind::UnsupportedCell),
        (
            "</sheetData>",
            "</sheetData><mergeCells count=\"1\"><mergeCell ref=\"A2:B2\"/></mergeCells>",
            Kind::OverlappingMerge,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let mut archive = base.clone();
        archive.insert(path.to_owned(), patch(text(&base, path)?, before, after));
        let input = folder.0.join(format!("grouped-{index}.xlsx"));
        write_parts(&input, &archive)?;
        let hash = sha(&input)?;
        let result = import_range(&XlsxEditor::open(&input)?, &mut target, request()).unwrap_err();
        assert_eq!(result.kind, kind, "{result}");
        assert_eq!(sha(&input)?, hash);
        if index == 1 {
            let result = import_range(
                &XlsxEditor::open(&input)?,
                &mut target,
                ImportRangeRequest {
                    source_range: "C4",
                    ..request()
                },
            )
            .unwrap_err();
            assert_eq!(result.kind, Kind::UnsupportedFormula);
        }
    }
    let mut threaded = base;
    let relationships = "xl/worksheets/_rels/sheet1.xml.rels";
    let result = patch(
        text(&threaded, relationships)?,
        "</Relationships>",
        r#"<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>"#,
    );
    threaded.insert(relationships.to_owned(), result);
    let input = folder.0.join("threaded.xlsx");
    write_parts(&input, &threaded)?;
    let hash = sha(&input)?;
    assert_eq!(
        import_range(&XlsxEditor::open(&input)?, &mut target, request())
            .unwrap_err()
            .kind,
        Kind::UnsupportedComment
    );
    assert_eq!(sha(&input)?, hash);
    assert_eq!(target.read_cell(TARGET, "D5")?, original_value);
    assert_eq!(sha(&original)?, original_sha);
    assert!(!folder.0.join("candidate.xlsx").exists());
    Ok(())
}

#[test]
fn destination_rejects_protection_and_merge_without_editing() -> Result<()> {
    let folder = Workspace::new()?;
    let template = folder.0.join("template.xlsx");
    let original = folder.0.join("audit.xlsx");
    source(&template)?;
    target(&original)?;
    let source = XlsxEditor::open(&template)?;
    let package = parts(&original)?;
    let sheet = "xl/worksheets/sheet1.xml";
    for (index, (markup, expected)) in [
        (
            r#"<sheetProtection sheet="1"/>"#,
            Kind::ProtectedDestination,
        ),
        (
            r#"<mergeCells count="1"><mergeCell ref="C4:D5"/></mergeCells>"#,
            Kind::OverlappingMerge,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let mut data = package.clone();
        let xml = patch(
            text(&package, sheet)?,
            "</sheetData>",
            &format!("</sheetData>{markup}"),
        );
        data.insert(sheet.to_owned(), xml);
        let input = folder.0.join(format!("protected-or-merged-{index}.xlsx"));
        write_parts(&input, &data)?;
        let hash = sha(&input)?;
        let mut editor = XlsxEditor::open(&input)?;
        assert_eq!(
            import_range(&source, &mut editor, request())
                .unwrap_err()
                .kind,
            expected
        );
        assert_eq!(sha(&input)?, hash);
        assert_eq!(
            editor.read_cell(TARGET, "D5")?.unwrap().value.as_deref(),
            Some("old D5")
        );
    }
    assert!(!folder.0.join("candidate.xlsx").exists());
    Ok(())
}

#[test]
fn late_comment_failure_rolls_back_cells_and_existing_notes() -> Result<()> {
    let folder = Workspace::new()?;
    let template = folder.0.join("template.xlsx");
    let invalid = folder.0.join("oversized-note.xlsx");
    let original = folder.0.join("audit.xlsx");
    source(&template)?;
    target(&original)?;
    let mut archive = parts(&template)?;
    let part = "xl/comments1.xml";
    archive.insert(
        part.to_owned(),
        patch(text(&archive, part)?, "第二条", &"z".repeat(32_768)),
    );
    write_parts(&invalid, &archive)?;
    let hashes = (sha(&invalid)?, sha(&original)?);
    let mut target = XlsxEditor::open(&original)?;
    let original_value = target.read_cell(TARGET, "D5")?;
    let failure = import_range(&XlsxEditor::open(&invalid)?, &mut target, request()).unwrap_err();
    assert_eq!(failure.kind, Kind::UnsupportedComment);
    assert_eq!(failure.cell.as_deref(), Some("F5"));
    assert_eq!(target.read_cell(TARGET, "D5")?, original_value);
    assert_eq!(hashes, (sha(&invalid)?, sha(&original)?));
    assert!(!folder.0.join("candidate.xlsx").exists());
    let inspected = folder.0.join("rollback-inspection.xlsx");
    target.save_new(&inspected)?;
    assert_eq!(parts(&inspected)?, parts(&original)?);
    Ok(())
}
