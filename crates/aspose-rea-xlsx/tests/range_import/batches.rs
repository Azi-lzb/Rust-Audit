use super::*;
use aspose_rea_xlsx::{
    xlsx_range_import::{
        import_range_with_references, ExternalLinkOptions, ExternalReferenceDestination,
        ExternalSheetMapping, ImportRangeReferenceOptions, ImportRangeReferenceSummary,
        RangeImportError,
    },
    xlsx_sheet_edit::{create_sheet, replace_sheet_in_place},
};
use rust_xlsxwriter::{Chart, ChartType};

const DEP: &str = "外部维表";
const RULES: &str = "审核规则";
const MAIN_XML: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const OFFICE_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn range<'a>(
    source_sheet: &'a str,
    source_range: &'a str,
    target_sheet: &'a str,
    target_start: &'a str,
) -> ImportRangeRequest<'a> {
    ImportRangeRequest {
        source_sheet,
        source_range,
        target_sheet,
        target_start,
        options: ImportRangeOptions::default(),
    }
}

fn calculate_on_load(editor: &mut XlsxEditor) -> Result<()> {
    Ok(set_workbook_calculation_properties(
        editor,
        WorkbookCalculationProperties {
            full_calc_on_load: Some(true),
            force_full_calc: Some(true),
        },
    )?)
}

fn import_range_with_external_links(
    source: &XlsxEditor,
    target: &mut XlsxEditor,
    request: ImportRangeRequest<'_>,
    external_links: ExternalLinkOptions<'_>,
) -> std::result::Result<ImportRangeReferenceSummary, RangeImportError> {
    import_range_with_references(
        source,
        target,
        request,
        ImportRangeReferenceOptions {
            external_links: Some(external_links),
            ..Default::default()
        },
    )
}

fn assert_hashes(paths: &[&Path], before: &[Vec<u8>]) -> Result<()> {
    assert_eq!(
        paths.iter().map(|p| sha(p)).collect::<Result<Vec<_>>>()?,
        before
    );
    Ok(())
}

fn assert_related_parts_exist(files: &BTreeMap<String, Vec<u8>>) -> Result<()> {
    for name in files.keys().filter(|p| p.ends_with(".rels")) {
        let rels = Document::parse(text(files, name)?)?;
        let scope = name.rsplit_once('/').unwrap().0;
        let parent = scope.strip_suffix("/_rels").unwrap_or("");
        for rel in rels.root_element().children().filter(|n| {
            n.has_tag_name((PACKAGE_REL, "Relationship"))
                && n.attribute("TargetMode") != Some("External")
        }) {
            let target = rel.attribute("Target").unwrap();
            let start = if target.starts_with('/') || parent.is_empty() {
                target.trim_start_matches('/').to_owned()
            } else {
                format!("{parent}/{target}")
            };
            let mut path = Vec::new();
            for component in start.split('/') {
                if component == ".." {
                    assert!(path.pop().is_some());
                } else if !component.is_empty() && component != "." {
                    path.push(component);
                }
            }
            assert!(
                files.contains_key(&path.join("/")),
                "dangling link {name} to {target}"
            );
        }
    }
    Ok(())
}

fn dependency_inputs(folder: &Workspace) -> Result<(PathBuf, PathBuf, PathBuf)> {
    let dependency = folder.0.join("dependency.xlsx");
    let template = folder.0.join("validation-template.xlsx");
    let audit = folder.0.join("audit.xlsx");
    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(DEP)?;
    sheet.write_number(3, 2, 19)?;
    sheet.write_string(3, 3, "维表文本")?;
    book.save(&dependency)?;

    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(SOURCE)?;
    sheet.write_number(1, 1, 7)?;
    sheet.write_formula(1, 2, Formula::new("='外部维表'!$C$4+B2").set_result("26"))?;
    sheet.insert_note(
        1,
        2,
        &Note::new("依赖外部维表\n本地引用").set_author("模板监制"),
    )?;
    book.save(&template)?;
    target(&audit)?;
    Ok((dependency, template, audit))
}

#[test]
fn dependency_batch_creates_sheet_and_keeps_source_coordinates() -> Result<()> {
    let folder = Workspace::new()?;
    let (dependency, template, audit) = dependency_inputs(&folder)?;
    let output = folder.0.join("dependency-candidate.xlsx");
    let inputs = [dependency.as_path(), template.as_path(), audit.as_path()];
    let hashes = inputs.iter().map(|p| sha(p)).collect::<Result<Vec<_>>>()?;
    let mut editor = XlsxEditor::open(&audit)?;
    let old_sheets = editor.sheets().to_vec();
    let created = create_sheet(&mut editor, DEP)?;
    let first = import_range(
        &XlsxEditor::open(&dependency)?,
        &mut editor,
        range(DEP, "C4:D4", DEP, "C4"),
    )?;
    let template_editor = XlsxEditor::open(&template)?;
    let request = range(SOURCE, "B2:C2", TARGET, "D5");
    let references = ImportRangeReferenceOptions {
        staged_worksheets: &[DEP],
        ..Default::default()
    };
    let absent = import_range_with_references(
        &template_editor,
        &mut XlsxEditor::open(&audit)?,
        request,
        references,
    )
    .unwrap_err();
    assert_eq!(
        (absent.kind, absent.cell.as_deref()),
        (Kind::UnresolvedWorksheetReference, Some("C2"))
    );
    let undeclared = import_range(&template_editor, &mut editor, request).unwrap_err();
    assert_eq!(undeclared.kind, Kind::UnresolvedWorksheetReference);
    let second =
        import_range_with_references(&template_editor, &mut editor, request, references)?.range;
    assert_eq!(
        (first.target_range.as_str(), first.values_written),
        ("C4:D4", 2)
    );
    assert_eq!((second.formulas_written, second.comments_copied), (1, 1));
    calculate_on_load(&mut editor)?;
    editor.save_new(&output)?;
    assert_hashes(&inputs, &hashes)?;

    let reopened = XlsxEditor::open(&output)?;
    assert_eq!(&reopened.sheets()[..2], old_sheets);
    assert_eq!(reopened.sheets()[2], created);
    let original = parts(&audit)?;
    let candidate = parts(&output)?;
    assert_related_parts_exist(&candidate)?;
    let book = Document::parse(text(&candidate, "xl/workbook.xml")?)?;
    let flags = book
        .descendants()
        .find(|n| n.has_tag_name("calcPr"))
        .unwrap();
    assert_eq!(flags.attribute("fullCalcOnLoad"), Some("1"));
    assert_eq!(flags.attribute("forceFullCalc"), Some("1"));
    assert_eq!(flags.attribute("calcMode"), Some("manual"));
    assert_eq!(flags.attribute("calcOnSave"), Some("0"));
    let dep = Document::parse(text(&candidate, &created.part)?)?;
    assert_eq!(content(cell(&dep, "C4"), "v"), Some("19"));
    assert_eq!(content(cell(&dep, "D4"), "t"), Some("维表文本"));
    assert!(!dep.descendants().any(|n| n.attribute("r") == Some("A1")));
    let first = Document::parse(text(&candidate, &old_sheets[0].part)?)?;
    let before = Document::parse(text(&original, &old_sheets[0].part)?)?;
    assert_eq!(content(cell(&first, "E5"), "f"), Some("'外部维表'!$C$4+B2"));
    assert_eq!(content(cell(&first, "E5"), "v"), None);
    assert_eq!(
        cell(&first, "D5").attribute("s"),
        cell(&before, "D5").attribute("s")
    );
    assert_eq!(content(cell(&first, "K11"), "v"), Some("7"));
    let notes = note_map(text(&candidate, "xl/comments1.xml")?)?;
    let template_notes = parts(&template)?;
    assert_eq!(
        notes["E5"],
        note_map(text(&template_notes, "xl/comments1.xml")?)?["C2"]
    );
    assert_eq!(
        notes["K11"],
        note_map(text(&original, "xl/comments1.xml")?)?["K11"]
    );
    for name in [
        "xl/styles.xml",
        "xl/sharedStrings.xml",
        "xl/worksheets/sheet2.xml",
        "xl/comments2.xml",
        "xl/drawings/vmlDrawing2.vml",
        "xl/worksheets/_rels/sheet2.xml.rels",
    ] {
        assert_eq!(candidate[name], original[name], "{name}");
    }
    assert!(editor.save_new(&audit).is_err());
    assert!(editor.save_new(&output).is_err());
    let blocked = folder.0.join("not-a-directory");
    fs::write(&blocked, b"unchanged")?;
    assert!(editor.save_new(blocked.join("unwritable.xlsx")).is_err());
    assert_eq!(fs::read(blocked)?, b"unchanged");
    assert_hashes(&inputs, &hashes)
}

#[test]
fn same_name_replacement_keeps_sheet_identity_names_and_inbound_references() -> Result<()> {
    let folder = Workspace::new()?;
    let template = folder.0.join("rules-template.xlsx");
    let audit = folder.0.join("rules-audit.xlsx");
    let blank = folder.0.join("rules-empty-stage.xlsx");
    let output = folder.0.join("rules-candidate.xlsx");
    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(RULES)?;
    sheet.write_number(0, 0, 44)?;
    sheet.insert_note(0, 0, &Note::new("新规则").set_author("模板作者"))?;
    book.save(&template)?;
    let mut book = Workbook::new();
    let report = book.add_worksheet().set_name("报告")?;
    report.write_formula(0, 0, Formula::new("='审核规则'!A1").set_result("13"))?;
    report.insert_note(0, 0, &Note::new("保留的批注").set_author("报告"))?;
    let mut chart = Chart::new(ChartType::Column);
    chart.add_series().set_values((RULES, 0, 0, 0, 0));
    report.insert_chart(3, 3, &chart)?;
    let old_rules = book.add_worksheet().set_name(RULES)?;
    old_rules.write_number(0, 0, 13)?;
    old_rules.insert_note(6, 3, &Note::new("旧规则").set_author("旧作者"))?;
    old_rules.write_string(10, 5, "要删除")?;
    book.add_worksheet()
        .set_name("尾表")?
        .write_number(0, 0, 29)?;
    book.save(&audit)?;
    let mut files = parts(&audit)?;
    let wb = "xl/workbook.xml";
    let names = r#"<definedNames><definedName name="GlobalRule">'审核规则'!$A$1</definedName><definedName name="LocalRule" localSheetId="1">'审核规则'!$A$1</definedName></definedNames>"#;
    files.insert(
        wb.to_owned(),
        patch(text(&files, wb)?, "</sheets>", &format!("</sheets>{names}")),
    );
    write_parts(&audit, &files)?;
    let inputs = [template.as_path(), audit.as_path()];
    let hashes = inputs.iter().map(|p| sha(p)).collect::<Result<Vec<_>>>()?;
    let mut editor = XlsxEditor::open(&audit)?;
    let original_info = editor.sheets().to_vec();
    assert_eq!(
        replace_sheet_in_place(&mut editor, RULES)?,
        original_info[1]
    );
    assert_eq!(editor.sheets(), original_info);
    editor.save_new(&blank)?;
    let cleared = parts(&blank)?;
    assert_related_parts_exist(&cleared)?;
    for name in [
        "xl/comments2.xml",
        "xl/drawings/vmlDrawing2.vml",
        "xl/worksheets/_rels/sheet2.xml.rels",
    ] {
        assert!(
            files.contains_key(name) && !cleared.contains_key(name),
            "{name}"
        );
    }
    assert!(!text(&cleared, "[Content_Types].xml")?.contains("/xl/comments2.xml"));
    let summary = import_range(
        &XlsxEditor::open(&template)?,
        &mut editor,
        range(RULES, "A1", RULES, "A1"),
    )?;
    assert_eq!((summary.values_written, summary.comments_copied), (1, 1));
    editor.save_new(&output)?;
    let after = parts(&output)?;
    assert_related_parts_exist(&after)?;
    for (name, original) in &files {
        if !matches!(
            name.as_str(),
            "[Content_Types].xml"
                | "xl/worksheets/sheet2.xml"
                | "xl/comments2.xml"
                | "xl/drawings/vmlDrawing2.vml"
                | "xl/worksheets/_rels/sheet2.xml.rels"
        ) {
            assert_eq!(&after[name], original, "{name}");
        }
    }
    let sheet = Document::parse(text(&after, "xl/worksheets/sheet2.xml")?)?;
    assert_eq!(content(cell(&sheet, "A1"), "v"), Some("44"));
    assert!(!sheet.descendants().any(|n| n.attribute("r") == Some("F11")));
    let notes = note_map(text(&after, "xl/comments2.xml")?)?;
    let template_notes = parts(&template)?;
    assert_eq!(notes, note_map(text(&template_notes, "xl/comments1.xml")?)?);
    assert_eq!(XlsxEditor::open(&output)?.sheets(), original_info);
    assert_hashes(&inputs, &hashes)
}

#[test]
fn worksheet_changes_reject_protection_names_and_non_note_objects_without_mutation() -> Result<()> {
    let folder = Workspace::new()?;
    let source = folder.0.join("worksheet-bounds.xlsx");
    let mut book = Workbook::new();
    let charted = book.add_worksheet().set_name("Charted")?;
    charted.write_number(0, 0, 5)?;
    let mut chart = Chart::new(ChartType::Column);
    chart.add_series().set_values(("Charted", 0, 0, 0, 0));
    charted.insert_chart(3, 3, &chart)?;
    let protected = book.add_worksheet().set_name("Protected")?;
    protected.protect();
    book.save(&source)?;
    let mut editor = XlsxEditor::open(&source)?;
    assert_eq!(
        create_sheet(&mut editor, "cHaRTeD").unwrap_err().kind,
        Kind::DuplicateWorksheet
    );
    for name in [
        "",
        "A/B",
        "'bad",
        "bad'",
        "x\ny",
        "History",
        "abcdefghijklmnopqrstuvwxyzabcdef",
    ] {
        assert_eq!(
            create_sheet(&mut editor, name).unwrap_err().kind,
            Kind::InvalidWorksheetName
        );
    }
    assert_eq!(
        replace_sheet_in_place(&mut editor, "missing")
            .unwrap_err()
            .kind,
        Kind::WorksheetNotFound
    );
    assert_eq!(
        replace_sheet_in_place(&mut editor, "Charted")
            .unwrap_err()
            .kind,
        Kind::UnsupportedWorksheetFeature
    );
    assert_eq!(
        replace_sheet_in_place(&mut editor, "Protected")
            .unwrap_err()
            .kind,
        Kind::ProtectedDestination
    );
    let unchanged = folder.0.join("worksheet-unchanged.xlsx");
    editor.save_new(&unchanged)?;
    assert_eq!(parts(&source)?, parts(&unchanged)?);
    let mut files = parts(&source)?;
    let wb = "xl/workbook.xml";
    files.insert(
        wb.to_owned(),
        patch(
            text(&files, wb)?,
            "<bookViews",
            "<workbookProtection lockStructure=\"1\"/><bookViews",
        ),
    );
    let locked = folder.0.join("structure-protected.xlsx");
    write_parts(&locked, &files)?;
    let mut editor = XlsxEditor::open(&locked)?;
    assert_eq!(
        create_sheet(&mut editor, "New").unwrap_err().kind,
        Kind::ProtectedDestination
    );
    assert_eq!(
        replace_sheet_in_place(&mut editor, "Charted")
            .unwrap_err()
            .kind,
        Kind::ProtectedDestination
    );

    let only_path = folder.0.join("only-sheet.xlsx");
    let mut only = Workbook::new();
    only.add_worksheet()
        .set_name(RULES)?
        .write_number(0, 0, 1)?;
    only.save(&only_path)?;
    let mut editor = XlsxEditor::open(&only_path)?;
    let identity = replace_sheet_in_place(&mut editor, RULES)?;
    assert_eq!(editor.sheets(), &[identity]);
    assert!(editor.read_cell(RULES, "A1")?.is_none());
    Ok(())
}

fn install_external_links(path: &Path, targets: &[&str]) -> Result<()> {
    let mut files = parts(path)?;
    let mut references = String::new();
    let mut relationships = String::new();
    let mut types = String::new();
    for (offset, target) in targets.iter().enumerate() {
        let index = offset + 1;
        let part = format!("xl/externalLinks/externalLink{index}.xml");
        references.push_str(&format!(
            r#"<externalReference r:id="rIdExternal{index}"/>"#
        ));
        relationships.push_str(&format!(r#"<Relationship Id="rIdExternal{index}" Type="{OFFICE_REL}/externalLink" Target="externalLinks/externalLink{index}.xml"/>"#));
        types.push_str(&format!(r#"<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>"#));
        files.insert(part, format!(r#"<externalLink xmlns="{MAIN_XML}" xmlns:r="{OFFICE_REL}"><externalBook r:id="rId1"><sheetNames><sheetName val="集中系统数据"/><sheetName val="参照表"/></sheetNames></externalBook></externalLink>"#).into_bytes());
        files.insert(format!("xl/externalLinks/_rels/externalLink{index}.xml.rels"),
            format!(r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{OFFICE_REL}/externalLinkPath" Target="{target}" TargetMode="External"/></Relationships>"#).into_bytes());
    }
    for (part, end, value) in [
        (
            "xl/workbook.xml",
            "</sheets>",
            format!("</sheets><externalReferences>{references}</externalReferences>"),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            "</Relationships>",
            format!("{relationships}</Relationships>"),
        ),
        (
            "[Content_Types].xml",
            "</Types>",
            format!("{types}</Types>"),
        ),
    ] {
        files.insert(part.to_owned(), patch(text(&files, part)?, end, &value));
    }
    write_parts(path, &files)
}

#[test]
fn range_import_and_sheet_replacement_reject_an_existing_calculation_chain() -> Result<()> {
    let folder = Workspace::new()?;
    let source_path = folder.0.join("template.xlsx");
    let target_path = folder.0.join("audit.xlsx");
    let snapshot_path = folder.0.join("unchanged.xlsx");
    source(&source_path)?;
    target(&target_path)?;
    let mut archive = parts(&target_path)?;
    archive.insert(
        "xl/calcChain.xml".to_owned(),
        format!(r#"<calcChain xmlns="{MAIN_XML}"><c r="G5" i="1"/></calcChain>"#).into_bytes(),
    );
    for (part, end, declaration) in [
        (
            "xl/_rels/workbook.xml.rels",
            "</Relationships>",
            format!(r#"<Relationship Id="rIdCalcChain" Type="{OFFICE_REL}/calcChain" Target="calcChain.xml"/>"#),
        ),
        (
            "[Content_Types].xml",
            "</Types>",
            r#"<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>"#.to_owned(),
        ),
    ] {
        let updated = patch(text(&archive, part)?, end, &format!("{declaration}{end}"));
        archive.insert(part.to_owned(), updated);
    }
    write_parts(&target_path, &archive)?;
    let hashes = (sha(&source_path)?, sha(&target_path)?);

    let template = XlsxEditor::open(&source_path)?;
    let mut editor = XlsxEditor::open(&target_path)?;
    let import_error = import_range(&template, &mut editor, request()).unwrap_err();
    assert_eq!(import_error.kind, Kind::CalculationChainPresent);
    let replacement_error = replace_sheet_in_place(&mut editor, TARGET).unwrap_err();
    assert_eq!(replacement_error.kind, Kind::CalculationChainPresent);

    editor.save_new(&snapshot_path)?;
    assert_eq!(parts(&snapshot_path)?, archive);
    assert_eq!(hashes, (sha(&source_path)?, sha(&target_path)?));
    Ok(())
}

fn external_template(path: &Path, targets: &[&str]) -> Result<()> {
    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(SOURCE)?;
    sheet.write_formula(
        3,
        1,
        Formula::new("=SUM('[1]集中系统数据'!$C$4:$C$5,1)").set_result("17"),
    )?;
    sheet.write_formula(3, 2, Formula::new("=[1]参照表!B2").set_result("19"))?;
    sheet.write_formula(
        3,
        3,
        Formula::new("=IF(1, '[1]参照表'!C2, \"[1]参照表!C2\")").set_result("23"),
    )?;
    sheet.write_formula(3, 4, Formula::new("='参照表'!$A$1+3").set_result("9"))?;
    book.add_worksheet().set_name("集中系统数据")?;
    book.add_worksheet().set_name("参照表")?;
    book.save(path)?;
    install_external_links(path, targets)
}

fn external_target(path: &Path, targets: &[&str]) -> Result<()> {
    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(TARGET)?;
    sheet.write_formula(20, 2, Formula::new("='[1]参照表'!B2").set_result("77"))?;
    book.add_worksheet().set_name("集中系统数据")?;
    book.add_worksheet().set_name("参照表")?;
    book.add_worksheet().set_name("本地'数据")?;
    book.save(path)?;
    install_external_links(path, targets)
}

#[test]
fn external_link_policy_checks_identity_and_rewrites_only_specified_qualifiers() -> Result<()> {
    let folder = Workspace::new()?;
    let source = folder.0.join("external-template.xlsx");
    let target = folder.0.join("external-audit.xlsx");
    let output = folder.0.join("external-candidate.xlsx");
    let uri = "file:///C:/External/approved.xlsx";
    external_template(&source, &[uri])?;
    external_target(&target, &["file:///C:/External/different.xlsx"])?;
    let inputs = [source.as_path(), target.as_path()];
    let hashes = inputs.iter().map(|p| sha(p)).collect::<Result<Vec<_>>>()?;
    let template = XlsxEditor::open(&source)?;
    let mut editor = XlsxEditor::open(&target)?;
    let request = range(SOURCE, "B4:E4", TARGET, "H6");
    assert_eq!(
        import_range(&template, &mut editor, request)
            .unwrap_err()
            .kind,
        Kind::UnsupportedFormula
    );
    let missing = import_range_with_external_links(
        &template,
        &mut editor,
        request,
        ExternalLinkOptions::default(),
    )
    .unwrap_err();
    assert_eq!(
        (
            missing.kind,
            missing.worksheet.as_deref(),
            missing.cell.as_deref()
        ),
        (Kind::ExternalLinkMappingRequired, Some(SOURCE), Some("B4"))
    );
    let identity = import_range_with_external_links(
        &template,
        &mut editor,
        request,
        ExternalLinkOptions {
            preserve_matching: true,
            ..Default::default()
        },
    )
    .unwrap_err();
    assert_eq!(identity.kind, Kind::ExternalLinkIdentityMismatch);
    let mut mappings = [
        ExternalSheetMapping {
            source_index: 1,
            source_target: uri,
            source_sheet: "集中系统数据",
            target_sheet: "本地'数据",
        },
        ExternalSheetMapping {
            source_index: 1,
            source_target: uri,
            source_sheet: "参照表",
            target_sheet: "参照表",
        },
    ];
    mappings[0].source_target = "wrong identity";
    assert_eq!(
        import_range_with_external_links(
            &template,
            &mut editor,
            request,
            ExternalLinkOptions {
                local_mappings: &mappings,
                ..Default::default()
            }
        )
        .unwrap_err()
        .kind,
        Kind::ExternalLinkIdentityMismatch
    );
    mappings[0].source_target = uri;
    mappings[1].target_sheet = "no such sheet";
    let absent = import_range_with_external_links(
        &template,
        &mut editor,
        request,
        ExternalLinkOptions {
            local_mappings: &mappings,
            ..Default::default()
        },
    )
    .unwrap_err();
    assert_eq!(
        (absent.kind, absent.cell.as_deref()),
        (Kind::UnresolvedWorksheetReference, Some("C4"))
    );
    assert!(editor.read_cell(TARGET, "H6")?.is_none());
    assert!(!output.exists());
    mappings[1].target_sheet = "参照表";
    let summary = import_range_with_external_links(
        &template,
        &mut editor,
        request,
        ExternalLinkOptions {
            local_mappings: &mappings,
            ..Default::default()
        },
    )?;
    assert_eq!(summary.range.formulas_written, 4);
    assert_eq!(
        summary
            .external_rewrites
            .iter()
            .map(|r| (r.source_cell.as_str(), r.target_cell.as_str()))
            .collect::<Vec<_>>(),
        [("B4", "H6"), ("C4", "I6"), ("D4", "J6")]
    );
    assert_eq!(summary.external_rewrites[0].source_target, uri);
    assert_eq!(
        summary.external_rewrites[0].destination,
        ExternalReferenceDestination::Local {
            sheet: "本地'数据".to_owned()
        }
    );
    editor.save_new(&output)?;
    let original = parts(&target)?;
    let candidate = parts(&output)?;
    assert_related_parts_exist(&candidate)?;
    for (name, bytes) in &original {
        if name != "xl/worksheets/sheet1.xml" {
            assert_eq!(&candidate[name], bytes, "{name}");
        }
    }
    let doc = Document::parse(text(&candidate, "xl/worksheets/sheet1.xml")?)?;
    assert_eq!(
        content(cell(&doc, "H6"), "f"),
        Some("SUM('本地''数据'!$C$4:$C$5,1)")
    );
    assert_eq!(content(cell(&doc, "I6"), "f"), Some("'参照表'!B2"));
    assert_eq!(
        content(cell(&doc, "J6"), "f"),
        Some("IF(1, '参照表'!C2, \"[1]参照表!C2\")")
    );
    assert_eq!(content(cell(&doc, "K6"), "f"), Some("'参照表'!$A$1+3"));
    assert_eq!(content(cell(&doc, "C21"), "f"), Some("'[1]参照表'!B2"));
    assert_eq!(content(cell(&doc, "C21"), "v"), Some("77"));
    assert_hashes(&inputs, &hashes)
}

#[test]
fn identity_can_remap_an_index_and_relative_translation_is_explicit() -> Result<()> {
    let folder = Workspace::new()?;
    let source = folder.0.join("remap-template.xlsx");
    let target = folder.0.join("remap-audit.xlsx");
    let output = folder.0.join("remap-candidate.xlsx");
    let uri = "file:///C:/External/approved.xlsx";
    external_template(&source, &[uri])?;
    external_target(&target, &["file:///C:/External/different.xlsx", uri])?;
    let inputs = [source.as_path(), target.as_path()];
    let hashes = inputs.iter().map(|p| sha(p)).collect::<Result<Vec<_>>>()?;
    let template = XlsxEditor::open(&source)?;
    let mut editor = XlsxEditor::open(&target)?;
    let external = ExternalLinkOptions {
        preserve_matching: true,
        ..Default::default()
    };
    let mut request = range(SOURCE, "C4:D4", TARGET, "I6");
    let first = import_range_with_external_links(&template, &mut editor, request, external)?;
    assert_eq!(
        first.external_rewrites[0].destination,
        ExternalReferenceDestination::External { index: 2 }
    );
    assert_eq!(
        editor.read_cell(TARGET, "I6")?.unwrap().formula.as_deref(),
        Some("'[2]参照表'!B2")
    );
    request.options.formula_mode = ImportFormulaMode::TranslateRelativeA1;
    import_range_with_external_links(&template, &mut editor, request, external)?;
    assert_eq!(
        editor.read_cell(TARGET, "I6")?.unwrap().formula.as_deref(),
        Some("'[2]参照表'!H4")
    );
    let mapped = [ExternalSheetMapping {
        source_index: 1,
        source_target: uri,
        source_sheet: "参照表",
        target_sheet: "本地'数据",
    }];
    import_range_with_external_links(
        &template,
        &mut editor,
        request,
        ExternalLinkOptions {
            local_mappings: &mapped,
            ..Default::default()
        },
    )?;
    assert_eq!(
        editor.read_cell(TARGET, "I6")?.unwrap().formula.as_deref(),
        Some("'本地''数据'!H4")
    );
    editor.save_new(&output)?;
    let archive = parts(&output)?;
    assert_related_parts_exist(&archive)?;
    let mut broken = parts(&source)?;
    broken
        .remove("xl/externalLinks/_rels/externalLink1.xml.rels")
        .unwrap();
    let broken_path = folder.0.join("broken-link.xlsx");
    write_parts(&broken_path, &broken)?;
    let error = import_range_with_external_links(
        &XlsxEditor::open(&broken_path)?,
        &mut editor,
        request,
        external,
    )
    .unwrap_err();
    assert_eq!(
        (error.kind, error.cell.as_deref()),
        (Kind::InvalidExternalLink, Some("C4"))
    );
    assert_eq!(
        editor.read_cell(TARGET, "I6")?.unwrap().formula.as_deref(),
        Some("'本地''数据'!H4")
    );
    assert_hashes(&inputs, &hashes)
}

#[test]
fn second_import_failure_never_creates_a_candidate_or_mutates_the_failed_operation() -> Result<()> {
    let folder = Workspace::new()?;
    let (dependency, template, audit) = dependency_inputs(&folder)?;
    let inputs = [dependency.as_path(), template.as_path(), audit.as_path()];
    let hashes = inputs.iter().map(|p| sha(p)).collect::<Result<Vec<_>>>()?;
    let template = XlsxEditor::open(&template)?;
    let original = XlsxEditor::open(&audit)?;
    let mut staged = original.clone();
    let output = folder.0.join("failed-candidate.xlsx");
    let before_second = folder.0.join("before-second.xlsx");
    let after_second = folder.0.join("after-second.xlsx");
    create_sheet(&mut staged, DEP)?;
    import_range(
        &XlsxEditor::open(&dependency)?,
        &mut staged,
        range(DEP, "C4:D4", DEP, "C4"),
    )?;
    staged.save_new(&before_second)?;
    let mut request = range(SOURCE, "B2:C2", TARGET, "D5");
    request.options.style_mode = ImportStyleMode::Basic;
    assert_eq!(
        import_range(&template, &mut staged, request)
            .unwrap_err()
            .kind,
        Kind::UnsupportedOption
    );
    assert!(!output.exists());
    assert!(!original.sheets().iter().any(|sheet| sheet.name == DEP));
    staged.save_new(&after_second)?;
    assert_eq!(parts(&before_second)?, parts(&after_second)?);
    assert_hashes(&inputs, &hashes)
}

#[test]
fn replacement_refuses_to_remove_a_note_part_with_another_package_owner() -> Result<()> {
    let folder = Workspace::new()?;
    let input = folder.0.join("shared-rule-notes.xlsx");
    let mut book = Workbook::new();
    book.add_worksheet().set_name(RULES)?.insert_note(
        0,
        0,
        &Note::new("shared part").set_author("规则作者"),
    )?;
    book.add_worksheet().set_name("另一张表")?;
    book.save(&input)?;
    let mut files = parts(&input)?;
    let workbook_rels = "xl/_rels/workbook.xml.rels";
    let shared = format!(
        r#"<Relationship Id="rIdExtra" Type="{OFFICE_REL}/comments" Target="comments1.xml"/></Relationships>"#
    );
    files.insert(
        workbook_rels.to_owned(),
        patch(text(&files, workbook_rels)?, "</Relationships>", &shared),
    );
    write_parts(&input, &files)?;
    let before = sha(&input)?;
    let mut editor = XlsxEditor::open(&input)?;
    let error = replace_sheet_in_place(&mut editor, RULES).unwrap_err();
    assert_eq!(error.kind, Kind::UnsupportedWorksheetFeature);
    assert!(error.to_string().contains("also used"));
    let output = folder.0.join("shared-rule-notes-unchanged.xlsx");
    editor.save_new(&output)?;
    assert_eq!(parts(&output)?, files);
    assert_eq!(sha(&input)?, before);
    Ok(())
}

#[test]
fn shared_follower_keeps_verified_external_link_and_rejects_mismatched_identity() -> Result<()> {
    let folder = Workspace::new()?;
    let source = folder.0.join("shared-link-template.xlsx");
    let target = folder.0.join("shared-link-target.xlsx");
    let different = folder.0.join("different-link-target.xlsx");
    let candidate = folder.0.join("shared-link-candidate.xlsx");
    let uri = "file:///C:/External/approved.xlsx";
    let mut book = Workbook::new();
    let sheet = book.add_worksheet().set_name(SOURCE)?;
    sheet.write_formula(3, 2, Formula::new("=[1]参照表!B$2+B4"))?;
    sheet.write_formula(4, 2, Formula::new("=[1]参照表!B$2+B5"))?;
    book.save(&source)?;
    install_external_links(&source, &[uri])?;
    let worksheet = "xl/worksheets/sheet1.xml";
    let mut archive = parts(&source)?;
    let xml = text(&archive, worksheet)?
        .replace(
            "<f>[1]参照表!B$2+B4</f>",
            r#"<f t="shared" ref="C4:C5" si="3">[1]参照表!B$2+B4</f>"#,
        )
        .replace("<f>[1]参照表!B$2+B5</f>", r#"<f t="shared" si="3"/>"#);
    assert_eq!(xml.matches(r#"si="3""#).count(), 2);
    archive.insert(worksheet.to_owned(), xml.into_bytes());
    write_parts(&source, &archive)?;
    external_target(&target, &[uri])?;
    external_target(&different, &["file:///C:/External/different.xlsx"])?;
    let hashes = (sha(&source)?, sha(&target)?, sha(&different)?);

    let template = XlsxEditor::open(&source)?;
    let request = range(SOURCE, "C5", TARGET, "G6");
    let policy = ExternalLinkOptions {
        preserve_matching: true,
        ..Default::default()
    };
    let mut editor = XlsxEditor::open(&different)?;
    let error =
        import_range_with_external_links(&template, &mut editor, request, policy).unwrap_err();
    assert_eq!(error.kind, Kind::ExternalLinkIdentityMismatch);
    assert_eq!(error.cell.as_deref(), Some("C5"));
    assert!(editor.read_cell(TARGET, "G6")?.is_none());
    assert!(!candidate.exists());

    let mut editor = XlsxEditor::open(&target)?;
    let summary = import_range_with_external_links(&template, &mut editor, request, policy)?;
    assert!(summary.external_rewrites.is_empty());
    assert_eq!(summary.range.formulas_written, 1);
    editor.save_new(&candidate)?;
    assert_eq!(
        XlsxEditor::open(&candidate)?
            .read_cell(TARGET, "G6")?
            .unwrap()
            .formula
            .as_deref(),
        Some("[1]参照表!B$2+B5")
    );
    let before = parts(&target)?;
    let after = parts(&candidate)?;
    for (part, bytes) in &before {
        if part.starts_with("xl/externalLinks/")
            || matches!(
                part.as_str(),
                "xl/workbook.xml" | "xl/_rels/workbook.xml.rels" | "[Content_Types].xml"
            )
        {
            assert_eq!(after.get(part), Some(bytes), "{part}");
        }
    }
    assert_eq!(hashes, (sha(&source)?, sha(&target)?, sha(&different)?));
    Ok(())
}

#[test]
fn verified_same_index_keeps_formula_bytes_and_relative_targets_need_mapping() -> Result<()> {
    let folder = Workspace::new()?;
    let source = folder.0.join("same-link-template.xlsx");
    let target = folder.0.join("same-link-target.xlsx");
    let uri = "file:///C:/External/approved.xlsx";
    external_template(&source, &[uri])?;
    external_target(&target, &[uri])?;
    let mut editor = XlsxEditor::open(&target)?;
    let request = range(SOURCE, "C4", TARGET, "G6");
    let policy = ExternalLinkOptions {
        preserve_matching: true,
        ..Default::default()
    };
    let summary = import_range_with_external_links(
        &XlsxEditor::open(&source)?,
        &mut editor,
        request,
        policy,
    )?;
    assert!(summary.external_rewrites.is_empty());
    assert_eq!(
        editor.read_cell(TARGET, "G6")?.unwrap().formula.as_deref(),
        Some("[1]参照表!B2")
    );

    let relative_source = folder.0.join("relative-link-template.xlsx");
    let relative_target = folder.0.join("relative-link-target.xlsx");
    external_template(&relative_source, &["../relative.xlsx"])?;
    external_target(&relative_target, &["../relative.xlsx"])?;
    let mut editor = XlsxEditor::open(&relative_target)?;
    let template = XlsxEditor::open(&relative_source)?;
    assert_eq!(
        import_range_with_external_links(&template, &mut editor, request, policy)
            .unwrap_err()
            .kind,
        Kind::ExternalLinkIdentityMismatch
    );
    let mapping = [ExternalSheetMapping {
        source_index: 1,
        source_target: "../relative.xlsx",
        source_sheet: "参照表",
        target_sheet: "参照表",
    }];
    let summary = import_range_with_external_links(
        &template,
        &mut editor,
        request,
        ExternalLinkOptions {
            local_mappings: &mapping,
            ..Default::default()
        },
    )?;
    assert_eq!(summary.external_rewrites.len(), 1);
    assert_eq!(
        editor.read_cell(TARGET, "G6")?.unwrap().formula.as_deref(),
        Some("'参照表'!B2")
    );
    Ok(())
}
