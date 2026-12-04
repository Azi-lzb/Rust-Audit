//! In-place worksheet registration for XLSX editing batches.
use crate::{
    apply_xml_edits, element_prefix, escape_attr, insert_child_ordered, part_text,
    relationships_part_path, resolve_part_target,
    xlsx_range_import::{
        ensure_unsigned, reject_calculation_chain, validate_workbook, RangeImportError,
        RangeImportErrorKind as Kind,
    },
    Part, SheetInfo, XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{anyhow, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::collections::BTreeSet;
use zip::CompressionMethod;

pub(crate) const REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
pub(crate) const TYPE_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
pub(crate) const TYPES: &str = "[Content_Types].xml";
const WORKSHEET_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const COMMENTS_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const VML_TYPE: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";

type EditResult<T> = std::result::Result<T, RangeImportError>;

/// Append an empty, visible worksheet. Existing worksheets keep their position and identity.
pub fn create_sheet(editor: &mut XlsxEditor, name: &str) -> EditResult<SheetInfo> {
    check_name(name)?;
    validate_workbook(editor)?;
    let package = |error| RangeImportError::new(Kind::InvalidPackage, error).at(name, None);
    let old_book = part_text(&editor.parts, &editor.workbook_part).map_err(package)?;
    let book = Document::parse(&old_book).map_err(|e| package(e.into()))?;
    check_structure(editor, &book, name)?;
    if editor
        .sheets()
        .iter()
        .any(|sheet| same_name(&sheet.name, name))
    {
        return Err(RangeImportError::new(
            Kind::DuplicateWorksheet,
            anyhow!("worksheet already exists"),
        )
        .at(name, None));
    }
    let (info, replacements) = plan_create(editor, name, &old_book, &book).map_err(package)?;
    apply_replacements(editor, replacements).map_err(package)?;
    editor.parts.push(Part {
        name: info.part.clone(),
        bytes: empty_worksheet().into_bytes(),
        compression: CompressionMethod::Deflated,
        is_dir: false,
    });
    editor.sheets.push(info.clone());
    Ok(info)
}

/// Clear a worksheet for a same-name replacement without unregistering its identity.
pub fn replace_sheet_in_place(editor: &mut XlsxEditor, name: &str) -> EditResult<SheetInfo> {
    check_name(name)?;
    validate_workbook(editor)?;
    let pack = |error| RangeImportError::new(Kind::InvalidPackage, error).at(name, None);
    let support =
        |error| RangeImportError::new(Kind::UnsupportedWorksheetFeature, error).at(name, None);
    let old_book = part_text(&editor.parts, &editor.workbook_part).map_err(pack)?;
    let book = Document::parse(&old_book).map_err(|error| pack(error.into()))?;
    check_structure(editor, &book, name)?;
    let mut matched = editor
        .sheets()
        .iter()
        .filter(|sheet| same_name(&sheet.name, name));
    let sheet = matched.next().cloned().ok_or_else(|| {
        RangeImportError::new(Kind::WorksheetNotFound, anyhow!("worksheet is absent"))
            .at(name, None)
    })?;
    if matched.next().is_some() {
        return Err(RangeImportError::new(
            Kind::DuplicateWorksheet,
            anyhow!("worksheet name is ambiguous"),
        )
        .at(name, None));
    }
    let xml = part_text(&editor.parts, &sheet.part).map_err(pack)?;
    let worksheet = Document::parse(&xml).map_err(|error| pack(error.into()))?;
    let root = worksheet.root_element();
    if root
        .children()
        .any(|node| node.has_tag_name((MAIN_NS, "sheetProtection")))
    {
        return Err(RangeImportError::new(
            Kind::ProtectedDestination,
            anyhow!("worksheet is protected"),
        )
        .at(name, None));
    }
    ensure_replaceable(editor, &sheet, root).map_err(support)?;
    reject_calculation_chain(editor, name)?;
    let mut replacements = vec![(sheet.part.clone(), empty_worksheet())];
    let removed = exclusive_note_parts(editor, &sheet).map_err(support)?;
    remove_note_declarations(editor, &removed, &mut replacements).map_err(pack)?;
    apply_replacements(editor, replacements).map_err(pack)?;
    editor.parts.retain(|part| !removed.contains(&part.name));
    editor.dimension_bounds.remove(&sheet.part);
    Ok(sheet)
}

fn apply_replacements(editor: &mut XlsxEditor, replacements: Vec<(String, String)>) -> Result<()> {
    let updates = replacements
        .into_iter()
        .map(|(path, xml)| {
            let index = editor
                .parts
                .iter()
                .position(|part| part.name == path)
                .with_context(|| format!("missing staged worksheet package part {path:?}"))?;
            Ok((index, xml.into_bytes()))
        })
        .collect::<Result<Vec<_>>>()?;
    for (index, bytes) in updates {
        editor.parts[index].bytes = bytes;
    }
    Ok(())
}

pub(crate) fn same_name(left: &str, right: &str) -> bool {
    left.eq_ignore_ascii_case(right) || left.to_lowercase() == right.to_lowercase()
}

fn check_name(name: &str) -> EditResult<()> {
    if name.trim().is_empty()
        || name.encode_utf16().count() > 31
        || name.starts_with('\'')
        || name.ends_with('\'')
        || name.chars().any(|ch| {
            ch.is_control() || "[]:*?/\\".contains(ch) || matches!(ch, '\u{fffe}' | '\u{ffff}')
        })
        || name.eq_ignore_ascii_case("History")
    {
        return Err(RangeImportError::new(
            Kind::InvalidWorksheetName,
            anyhow!("invalid Excel worksheet name"),
        )
        .at(name, None));
    }
    Ok(())
}

fn check_structure(editor: &XlsxEditor, book: &Document<'_>, sheet: &str) -> EditResult<()> {
    let root = book.root_element();
    if !root.has_tag_name((MAIN_NS, "workbook")) {
        return Err(RangeImportError::new(
            Kind::InvalidPackage,
            anyhow!("unexpected workbook root"),
        )
        .at(sheet, None));
    }
    ensure_unsigned(editor).map_err(|error| {
        RangeImportError::new(Kind::ProtectedDestination, error).at(sheet, None)
    })?;
    if root.children().filter(|n| n.has_tag_name((MAIN_NS, "workbookProtection"))).any(|n| {
        matches!(n.attribute("lockStructure"), Some(value) if !matches!(value, "0" | "false"))
    }) {
        return Err(RangeImportError::new(Kind::ProtectedDestination, anyhow!("workbook structure is protected")).at(sheet, None));
    }
    Ok(())
}

fn empty_worksheet() -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{MAIN_NS}"><dimension ref="A1"/><sheetData/></worksheet>"#
    )
}

fn plan_create(
    editor: &XlsxEditor,
    name: &str,
    old_book: &str,
    book: &Document<'_>,
) -> Result<(SheetInfo, Vec<(String, String)>)> {
    let rel_part = relationships_part_path(&editor.workbook_part);
    let rel_xml = part_text(&editor.parts, &rel_part)?;
    let rel_doc = Document::parse(&rel_xml)?;
    let ids = relationship_ids(&rel_doc)?;
    let types = part_text(&editor.parts, TYPES)?;
    let type_doc = Document::parse(&types)?;
    let type_root = type_doc.root_element();
    ensure!(
        type_root.has_tag_name((TYPE_NS, "Types")),
        "unexpected content types root"
    );

    let sheet_list = book
        .root_element()
        .children()
        .find(|n| n.has_tag_name((MAIN_NS, "sheets")))
        .context("workbook has no worksheet list")?;
    let mut numeric_ids = BTreeSet::new();
    let mut targets = BTreeSet::new();
    for sheet in editor.sheets() {
        let id = sheet.sheet_id.parse::<u32>().context("invalid sheetId")?;
        ensure!(
            id > 0 && numeric_ids.insert(id),
            "invalid or duplicate sheetId"
        );
        ensure!(
            targets.insert(sheet.part.to_ascii_lowercase()),
            "worksheet part has multiple registrations"
        );
    }
    let sheet_id = numeric_ids
        .last()
        .copied()
        .unwrap_or(0)
        .checked_add(1)
        .context("sheetId exhausted")?;
    let referenced_ids: BTreeSet<_> = book
        .root_element()
        .descendants()
        .filter(Node::is_element)
        .flat_map(|n| n.attributes())
        .filter(|a| a.namespace() == Some(OFFICE_REL_NS))
        .map(|a| a.value())
        .collect();
    let rel_id = (1..=ids.len() + referenced_ids.len() + 1)
        .map(|n| format!("rId{n}"))
        .find(|id| !ids.contains(id.as_str()) && !referenced_ids.contains(id.as_str()))
        .context("relationship ID exhausted")?;
    let reserved: BTreeSet<_> = rel_doc
        .root_element()
        .children()
        .filter(|node| node.has_tag_name((REL_NS, "Relationship")))
        .filter(|node| is_internal(*node))
        .map(|node| {
            internal_target(&editor.workbook_part, node).map(|path| path.to_ascii_lowercase())
        })
        .collect::<Result<_>>()?;
    let directory = editor
        .workbook_part
        .rsplit_once('/')
        .map_or("", |(parent, _)| parent);
    let override_parts: BTreeSet<_> = type_root
        .children()
        .filter(|node| node.has_tag_name((TYPE_NS, "Override")))
        .filter_map(|node| node.attribute("PartName"))
        .map(str::to_ascii_lowercase)
        .collect();
    let part = (1..=editor.parts.len() + reserved.len() + override_parts.len() + 1)
        .map(|n| {
            format!("{directory}/worksheets/sheet{n}.xml")
                .trim_start_matches('/')
                .to_owned()
        })
        .find(|part| {
            let rel_path = relationships_part_path(part);
            !editor.parts.iter().any(|p| {
                p.name.eq_ignore_ascii_case(part) || p.name.eq_ignore_ascii_case(&rel_path)
            }) && !reserved.contains(&part.to_ascii_lowercase())
                && !override_parts.contains(&format!("/{}", part.to_ascii_lowercase()))
        })
        .context("cannot allocate a new worksheet part")?;

    let prefix = element_prefix(old_book, sheet_list)?;
    let book_markup = format!(
        r#"<{prefix}sheet xmlns:r="{OFFICE_REL_NS}" name="{}" sheetId="{sheet_id}" r:id="{rel_id}"/>"#,
        escape_attr(name)
    );
    let rel_prefix = element_prefix(&rel_xml, rel_doc.root_element())?;
    let rel_markup = format!(
        r#"<{rel_prefix}Relationship Id="{rel_id}" Type="{OFFICE_REL_NS}/worksheet" Target="/{}"/>"#,
        escape_attr(&part)
    );
    let type_prefix = element_prefix(&types, type_root)?;
    let type_markup = format!(
        r#"<{type_prefix}Override PartName="/{}" ContentType="{WORKSHEET_TYPE}"/>"#,
        escape_attr(&part)
    );
    let replacements = vec![
        (
            editor.workbook_part.clone(),
            insert_child_ordered(old_book, "sheets", &book_markup, None, &["sheet"])?,
        ),
        (
            rel_part,
            insert_child_ordered(
                &rel_xml,
                "Relationships",
                &rel_markup,
                None,
                &["Relationship"],
            )?,
        ),
        (
            TYPES.to_owned(),
            insert_child_ordered(
                &types,
                "Types",
                &type_markup,
                None,
                &["Default", "Override"],
            )?,
        ),
    ];
    Ok((
        SheetInfo {
            name: name.to_owned(),
            part,
            sheet_id: sheet_id.to_string(),
        },
        replacements,
    ))
}

fn ensure_replaceable(editor: &XlsxEditor, sheet: &SheetInfo, root: Node<'_, '_>) -> Result<()> {
    const NORMAL: &[&str] = &[
        "sheetPr",
        "dimension",
        "sheetViews",
        "sheetFormatPr",
        "cols",
        "sheetData",
        "sheetCalcPr",
        "autoFilter",
        "sortState",
        "mergeCells",
        "phoneticPr",
        "conditionalFormatting",
        "dataValidations",
        "hyperlinks",
        "printOptions",
        "pageMargins",
        "pageSetup",
        "headerFooter",
        "rowBreaks",
        "colBreaks",
        "ignoredErrors",
        "legacyDrawing",
    ];
    ensure!(
        root.has_tag_name((MAIN_NS, "worksheet")),
        "unexpected worksheet root"
    );
    ensure!(
        editor
            .sheets()
            .iter()
            .filter(|s| s.part.eq_ignore_ascii_case(&sheet.part))
            .count()
            == 1,
        "worksheet part has multiple registrations"
    );
    for node in root.children().filter(Node::is_element) {
        let tag = node.tag_name();
        ensure!(
            tag.namespace() == Some(MAIN_NS) && NORMAL.contains(&tag.name()),
            "cannot replace worksheet containing <{}>",
            tag.name()
        );
    }
    for node in root.descendants().filter(Node::is_element) {
        ensure!(
            node.has_tag_name((MAIN_NS, "legacyDrawing"))
                || !node
                    .attributes()
                    .any(|a| a.namespace() == Some(OFFICE_REL_NS)),
            "cannot replace worksheet containing a related object <{}>",
            node.tag_name().name()
        );
    }
    Ok(())
}

fn exclusive_note_parts(editor: &XlsxEditor, sheet: &SheetInfo) -> Result<BTreeSet<String>> {
    let rel_path = relationships_part_path(&sheet.part);
    editor
        .read_legacy_notes(&sheet.name)
        .context("validate existing legacy notes and VML")?;
    let Some(rel) = editor.parts.iter().find(|p| p.name == rel_path) else {
        return Ok(BTreeSet::new());
    };
    let xml = std::str::from_utf8(&rel.bytes)?;
    let doc = Document::parse(xml)?;
    relationship_ids(&doc)?;
    let mut removed = BTreeSet::new();
    let allowed = BTreeSet::from([rel_path.as_str()]);
    for link in doc.root_element().children().filter(Node::is_element) {
        let kind = link
            .attribute("Type")
            .context("worksheet relationship type missing")?;
        ensure!(
            kind == format!("{OFFICE_REL_NS}/comments")
                || kind == format!("{OFFICE_REL_NS}/vmlDrawing"),
            "worksheet relationship {kind:?} is not a legacy note"
        );
        let path = internal_target(&sheet.part, link)?;
        ensure_exclusive_part(editor, &path, &allowed)?;
        ensure!(removed.insert(path), "duplicate note part relationship");
    }
    // A lone comments or VML relationship is not a complete legacy note pair.
    ensure!(
        removed.is_empty() || removed.len() == 2,
        "unexpected legacy note relationships"
    );
    removed.insert(rel_path);
    Ok(removed)
}

fn ensure_exclusive_part(editor: &XlsxEditor, path: &str, owners: &BTreeSet<&str>) -> Result<()> {
    ensure!(
        !editor.parts.iter().any(|part| part
            .name
            .eq_ignore_ascii_case(&relationships_part_path(path))),
        "part {path:?} has its own relationships"
    );
    for rel in editor
        .parts
        .iter()
        .filter(|part| !part.is_dir && part.name.to_ascii_lowercase().ends_with(".rels"))
    {
        if owners.contains(rel.name.as_str()) {
            continue;
        }
        let source =
            relationship_source(&rel.name).context("unrecognized package relationship path")?;
        let doc = Document::parse(std::str::from_utf8(&rel.bytes)?)?;
        relationship_ids(&doc)?;
        for link in doc
            .root_element()
            .children()
            .filter(Node::is_element)
            .filter(|n| is_internal(*n))
        {
            let target = internal_target(&source, link)?;
            ensure!(
                !target.eq_ignore_ascii_case(path),
                "part {path:?} is also used by {:?}",
                rel.name
            );
        }
    }
    Ok(())
}

fn relationship_source(path: &str) -> Option<String> {
    if path == "_rels/.rels" {
        return Some(String::new());
    }
    let (dir, leaf) = path.rsplit_once('/')?;
    let parent = if dir == "_rels" {
        ""
    } else {
        dir.strip_suffix("/_rels")?
    };
    let leaf = leaf.strip_suffix(".rels")?;
    Some(if parent.is_empty() {
        leaf.to_owned()
    } else {
        format!("{parent}/{leaf}")
    })
}

pub(crate) fn relationship_ids<'doc, 'xml>(
    doc: &'doc Document<'xml>,
) -> Result<BTreeSet<&'doc str>> {
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((REL_NS, "Relationships")),
        "unexpected relationship root"
    );
    let mut ids = BTreeSet::new();
    for link in root.children().filter(Node::is_element) {
        ensure!(
            link.has_tag_name((REL_NS, "Relationship")),
            "unexpected relationship element"
        );
        let id = link
            .attribute("Id")
            .filter(|id| !id.is_empty())
            .context("missing relationship ID")?;
        ensure!(ids.insert(id), "duplicate relationship ID {id:?}");
        ensure!(
            matches!(
                link.attribute("TargetMode"),
                None | Some("Internal") | Some("External")
            ),
            "unknown relationship target mode"
        );
    }
    Ok(ids)
}

fn is_internal(link: Node<'_, '_>) -> bool {
    matches!(link.attribute("TargetMode"), None | Some("Internal"))
}

pub(crate) fn internal_target(source: &str, link: Node<'_, '_>) -> Result<String> {
    ensure!(is_internal(link), "relationship is external");
    let path = link
        .attribute("Target")
        .filter(|value| !value.is_empty())
        .context("missing relationship target")?;
    ensure!(
        !path.contains(['%', '#', '?', '\\', ':']),
        "ambiguous or unsupported package target {path:?}"
    );
    resolve_part_target(source, path)
}

fn remove_note_declarations(
    editor: &XlsxEditor,
    removed: &BTreeSet<String>,
    replacements: &mut Vec<(String, String)>,
) -> Result<()> {
    if !removed.iter().any(|path| !path.ends_with(".rels")) {
        return Ok(());
    }
    let xml = part_text(&editor.parts, TYPES)?;
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((TYPE_NS, "Types")),
        "unexpected content types root"
    );
    let mut declarations = Vec::new();
    for path in removed.iter().filter(|path| !path.ends_with(".rels")) {
        let qualified = format!("/{path}");
        let expected = if path.to_ascii_lowercase().ends_with(".vml") {
            VML_TYPE
        } else {
            COMMENTS_TYPE
        };
        let mut entries = root.children().filter(|node| {
            node.has_tag_name((TYPE_NS, "Override"))
                && node.attribute("PartName") == Some(qualified.as_str())
        });
        if let Some(entry) = entries.next() {
            ensure!(
                entries.next().is_none() && entry.attribute("ContentType") == Some(expected),
                "unexpected note content type declaration"
            );
            declarations.push((entry.range(), String::new()));
        } else {
            ensure!(
                expected == VML_TYPE
                    && root
                        .children()
                        .any(|node| node.has_tag_name((TYPE_NS, "Default"))
                            && node
                                .attribute("Extension")
                                .is_some_and(|ext| ext.eq_ignore_ascii_case("vml"))
                            && node.attribute("ContentType") == Some(VML_TYPE)),
                "missing note content type declaration"
            );
        }
    }
    if !declarations.is_empty() {
        replacements.push((TYPES.to_owned(), apply_xml_edits(&xml, declarations)));
    }
    Ok(())
}
