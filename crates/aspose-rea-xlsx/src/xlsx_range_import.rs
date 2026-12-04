//! In-process XLSX range import for an existing workbook.
use crate::xlsx_external_links::ExternalScope;
pub use crate::xlsx_external_links::{
    ExternalLinkOptions, ExternalReferenceDestination, ExternalReferenceRewrite,
    ExternalSheetMapping,
};
use crate::{
    cell_range_reference, formula_refs, parse_cell_range, part_text, read_cell_record,
    relationships_part_path, rich_string_payload,
    shared_formula_edit::{expand_overwritten_groups, MemberFormulaIndex},
    string_items, upsert_root_child, workbook_order,
    xlsx_append_batch::{XlsxBatchCell, XlsxWriteMode},
    CellCoord, CellRecord, CellValue, SheetInfo, WorksheetAxis, XlsxAppendCell, XlsxAppendValue,
    XlsxEditor, MAIN_NS,
};
use anyhow::{anyhow, ensure, Context, Result};
use roxmltree::{Document, Node};
use std::{
    collections::{BTreeMap, BTreeSet},
    fmt,
};

const MAX_CELLS: u64 = 2_000_000;
type Position = (u32, u32);
type LegacyNotes = BTreeMap<String, (String, String)>;

#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum ImportFormulaMode {
    /// Keep the source cell's effective formula, expanding shared followers at
    /// their source coordinates.
    #[default]
    PreserveText,
    TranslateRelativeA1,
}

#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub enum ImportStyleMode {
    #[default]
    None,
    Basic,
    Full,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct ImportRangeOptions {
    pub copy_values: bool,
    pub copy_formulas: bool,
    pub formula_mode: ImportFormulaMode,
    pub copy_comments: bool,
    pub materialize_blank_cells: bool,
    pub style_mode: ImportStyleMode,
    pub copy_merges: bool,
    pub copy_row_heights: bool,
    pub copy_column_widths: bool,
    pub copy_row_hidden: bool,
    pub copy_column_hidden: bool,
    pub copy_outline_levels: bool,
    pub copy_all_row_dimensions: bool,
    pub copy_all_column_dimensions: bool,
    pub hide_zero: bool,
}

impl Default for ImportRangeOptions {
    fn default() -> Self {
        Self {
            copy_values: true,
            copy_formulas: true,
            formula_mode: ImportFormulaMode::PreserveText,
            copy_comments: true,
            materialize_blank_cells: true,
            style_mode: ImportStyleMode::None,
            copy_merges: false,
            copy_row_heights: false,
            copy_column_widths: false,
            copy_row_hidden: false,
            copy_column_hidden: false,
            copy_outline_levels: false,
            copy_all_row_dimensions: false,
            copy_all_column_dimensions: false,
            hide_zero: false,
        }
    }
}

#[derive(Clone, Copy, Debug)]
pub struct ImportRangeRequest<'a> {
    pub source_sheet: &'a str,
    pub source_range: &'a str,
    pub target_sheet: &'a str,
    pub target_start: &'a str,
    pub options: ImportRangeOptions,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ImportSummary {
    pub source_range: String,
    pub target_range: String,
    pub values_written: usize,
    pub formulas_written: usize,
    pub blank_cells_written: usize,
    pub comments_copied: usize,
    pub comments_removed: usize,
}

/// Opt-ins for references whose destination was established by the caller's edit batch.
#[derive(Clone, Copy, Debug, Default)]
pub struct ImportRangeReferenceOptions<'a> {
    /// Ordinary worksheet qualifiers named here may refer to an existing target sheet
    /// even when the template has no such sheet. The formula text is retained.
    pub staged_worksheets: &'a [&'a str],
    pub external_links: Option<ExternalLinkOptions<'a>>,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ImportRangeReferenceSummary {
    pub range: ImportSummary,
    pub external_rewrites: Vec<ExternalReferenceRewrite>,
}

#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct WorkbookCalculationProperties {
    pub full_calc_on_load: Option<bool>,
    pub force_full_calc: Option<bool>,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum RangeImportErrorKind {
    InvalidRange,
    WorksheetNotFound,
    UnsupportedOption,
    UnsupportedWorkbook,
    ProtectedDestination,
    OverlappingMerge,
    UnsupportedCell,
    UnsupportedFormula,
    UnresolvedWorksheetReference,
    UnsupportedComment,
    InvalidPackage,
    InvalidWorksheetName,
    DuplicateWorksheet,
    UnsupportedWorksheetFeature,
    ExternalLinkMappingRequired,
    InvalidExternalLink,
    ExternalLinkIdentityMismatch,
    CalculationChainPresent,
}

#[derive(Debug)]
pub struct RangeImportError {
    pub kind: RangeImportErrorKind,
    pub worksheet: Option<String>,
    pub cell: Option<String>,
    cause: anyhow::Error,
}

impl RangeImportError {
    pub(crate) fn new(kind: RangeImportErrorKind, cause: anyhow::Error) -> Self {
        Self {
            kind,
            worksheet: None,
            cell: None,
            cause,
        }
    }

    pub(crate) fn at(mut self, sheet: &str, cell: Option<CellCoord>) -> Self {
        self.worksheet = Some(sheet.to_owned());
        self.cell = cell.map(CellCoord::reference);
        self
    }
}

impl fmt::Display for RangeImportError {
    fn fmt(&self, out: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(out, "{:?}", self.kind)?;
        if let Some(sheet) = &self.worksheet {
            write!(out, " at {sheet:?}")?;
        }
        if let Some(cell) = &self.cell {
            write!(out, "!{cell}")?;
        }
        write!(out, ": {:#}", self.cause)
    }
}

impl std::error::Error for RangeImportError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        Some(self.cause.as_ref())
    }
}

type ImportResult<T> = std::result::Result<T, RangeImportError>;
use RangeImportErrorKind as Kind;

#[derive(Clone, Copy)]
struct Region {
    first: CellCoord,
    last: CellCoord,
}

impl Region {
    fn contains(self, cell: CellCoord) -> bool {
        self.overlaps((cell, cell))
    }

    fn overlaps(self, (first, last): (CellCoord, CellCoord)) -> bool {
        self.first.row <= last.row
            && first.row <= self.last.row
            && self.first.col <= last.col
            && first.col <= self.last.col
    }

    fn reference(self) -> String {
        cell_range_reference(self.first, self.last)
    }

    fn map_to(self, target: Region, cell: CellCoord) -> CellCoord {
        CellCoord {
            row: target.first.row + cell.row - self.first.row,
            col: target.first.col + cell.col - self.first.col,
        }
    }
}

/// Import into the in-memory target. An error leaves both editors unchanged.
/// Use XlsxEditor::save_new after completing the caller's edit batch.
pub fn import_range(
    source: &XlsxEditor,
    target: &mut XlsxEditor,
    request: ImportRangeRequest<'_>,
) -> ImportResult<ImportSummary> {
    import_range_impl(
        source,
        target,
        request,
        ImportRangeReferenceOptions::default(),
    )
    .map(|result| result.range)
}

/// Import with explicitly staged worksheet references or an external-link policy.
/// External workbooks are never opened.
pub fn import_range_with_references(
    source: &XlsxEditor,
    target: &mut XlsxEditor,
    request: ImportRangeRequest<'_>,
    references: ImportRangeReferenceOptions<'_>,
) -> ImportResult<ImportRangeReferenceSummary> {
    if !request.options.copy_formulas
        && (!references.staged_worksheets.is_empty() || references.external_links.is_some())
    {
        return Err(RangeImportError::new(
            Kind::UnsupportedOption,
            anyhow!("reference options require copy_formulas"),
        ));
    }
    import_range_impl(source, target, request, references)
}

fn import_range_impl(
    source: &XlsxEditor,
    target: &mut XlsxEditor,
    request: ImportRangeRequest<'_>,
    references: ImportRangeReferenceOptions<'_>,
) -> ImportResult<ImportRangeReferenceSummary> {
    let options = request.options;
    validate_options(options)?;
    let source_1904 = validate_workbook(source)?;
    let target_1904 = validate_workbook(target)?;
    if options.copy_values && source_1904 != target_1904 {
        return Err(RangeImportError::new(
            Kind::UnsupportedWorkbook,
            anyhow!("range value import requires matching workbook date systems"),
        ));
    }
    ensure_unsigned(target)
        .map_err(|error| RangeImportError::new(Kind::ProtectedDestination, error))?;
    let source_sheet = find_sheet(source, request.source_sheet)?;
    let target_sheet = find_sheet(target, request.target_sheet)?;
    let (selection, destination) = regions(request.source_range, request.target_start)?;
    let source_xml = sheet_text(source, source_sheet)?;
    let target_xml = sheet_text(target, target_sheet)?;
    let source_document = parse_sheet(&source_xml, source_sheet)?;
    let target_document = parse_sheet(&target_xml, target_sheet)?;
    let source_cells = inspect_region(&source_document, source_sheet, selection, false)?;
    inspect_region(&target_document, target_sheet, destination, true)?;
    reject_threaded_comments(source, source_sheet)?;
    reject_threaded_comments(target, target_sheet)?;
    let mut summary = ImportSummary {
        source_range: selection.reference(),
        target_range: destination.reference(),
        values_written: 0,
        formulas_written: 0,
        blank_cells_written: 0,
        comments_copied: 0,
        comments_removed: 0,
    };
    let layout = Transfer {
        source_sheet,
        target_sheet,
        selection,
        destination,
        options,
    };
    let mut scope =
        FormulaScope::new(source, target, options.copy_formulas, references).map_err(|error| {
            RangeImportError::new(Kind::InvalidPackage, error).at(&source_sheet.name, None)
        })?;
    let cells = layout.plan_cells(&source_document, source_cells, &mut scope, &mut summary)?;
    if !cells.is_empty() {
        reject_calculation_chain(target, &target_sheet.name)?;
    }
    let rewrites = scope.rewrites;
    let notes = if options.copy_comments {
        layout.transfer_notes(source, target)?
    } else {
        NoteEdits::default()
    };
    if cells.is_empty() && notes.imported.is_empty() && notes.removed.is_empty() {
        return Ok(ImportRangeReferenceSummary {
            range: summary,
            external_rewrites: rewrites,
        });
    }
    // Cell and comment edits touch separate parts. Commit them together.
    let mut staged = target.clone();
    if !cells.is_empty() {
        let updated = expand_overwritten_groups(
            &target_xml,
            &target_document,
            cells.iter().map(|cell| cell.edit.address.as_str()),
        )
        .map_err(|error| {
            RangeImportError::new(Kind::UnsupportedFormula, error).at(&target_sheet.name, None)
        })?;
        if let Some(updated) = updated {
            staged
                .set_part_text(&target_sheet.part, &updated)
                .map_err(|error| {
                    RangeImportError::new(Kind::InvalidPackage, error).at(&target_sheet.name, None)
                })?;
        }
    }
    staged.apply_cell_batch(&cells).map_err(|error| {
        RangeImportError::new(Kind::InvalidPackage, error).at(&target_sheet.name, None)
    })?;
    let note_error = |cell: &str, error| {
        RangeImportError::new(Kind::UnsupportedComment, error)
            .at(&target_sheet.name, CellCoord::parse(cell).ok())
    };
    for (cell, (body, author)) in &notes.imported {
        staged
            .set_legacy_note(&target_sheet.name, cell, Some(body), Some(author))
            .map_err(|error| note_error(cell, error))?;
    }
    for cell in &notes.removed {
        staged
            .set_legacy_note(&target_sheet.name, cell, None, None)
            .map_err(|error| note_error(cell, error))?;
    }
    summary.comments_copied = notes.imported.len();
    summary.comments_removed = notes.removed.len();
    *target = staged;
    Ok(ImportRangeReferenceSummary {
        range: summary,
        external_rewrites: rewrites,
    })
}

/// These edits can invalidate the calculation order. Reject them when the
/// package already records one, since the range API preserves that part.
pub(crate) fn reject_calculation_chain(editor: &XlsxEditor, sheet: &str) -> ImportResult<()> {
    let package = |error| RangeImportError::new(Kind::InvalidPackage, error).at(sheet, None);
    let relationships = relationships_part_path(&editor.workbook_part);
    let xml = part_text(&editor.parts, &relationships).map_err(package)?;
    let document = Document::parse(&xml).map_err(|error| package(error.into()))?;
    if document.root_element().children().any(|node| {
        node.has_tag_name((crate::xlsx_sheet_edit::REL_NS, "Relationship"))
            && node.attribute("Type") == Some(concat!(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
                "calcChain"
            ))
    }) {
        return Err(RangeImportError::new(
            Kind::CalculationChainPresent,
            anyhow!("the destination contains a calculation chain that this edit must preserve"),
        )
        .at(sheet, None));
    }
    Ok(())
}

/// Update the supplied flags without calculating or clearing formula caches.
pub fn set_workbook_calculation_properties(
    target: &mut XlsxEditor,
    properties: WorkbookCalculationProperties,
) -> ImportResult<()> {
    let attributes: BTreeMap<_, _> = [
        ("fullCalcOnLoad", properties.full_calc_on_load),
        ("forceFullCalc", properties.force_full_calc),
    ]
    .into_iter()
    .filter_map(|(name, value)| value.map(|value| (name.to_owned(), u8::from(value).to_string())))
    .collect();
    if attributes.is_empty() {
        return Ok(());
    }
    let package = |error| RangeImportError::new(Kind::InvalidPackage, error);
    validate_workbook(target)?;
    ensure_unsigned(target)
        .map_err(|error| RangeImportError::new(Kind::ProtectedDestination, error))?;
    let part = target.workbook_part.clone();
    let xml = part_text(&target.parts, &part).map_err(package)?;
    let updated = upsert_root_child(
        &xml,
        "calcPr",
        &attributes,
        &BTreeSet::new(),
        "",
        workbook_order(),
    )
    .map_err(package)?;
    target.set_part_text(&part, &updated).map_err(package)
}

fn validate_options(options: ImportRangeOptions) -> ImportResult<()> {
    let unsupported = [
        (options.style_mode != ImportStyleMode::None, "style_mode"),
        (options.copy_merges, "copy_merges"),
        (options.copy_row_heights, "copy_row_heights"),
        (options.copy_column_widths, "copy_column_widths"),
        (options.copy_row_hidden, "copy_row_hidden"),
        (options.copy_column_hidden, "copy_column_hidden"),
        (options.copy_outline_levels, "copy_outline_levels"),
        (options.copy_all_row_dimensions, "copy_all_row_dimensions"),
        (
            options.copy_all_column_dimensions,
            "copy_all_column_dimensions",
        ),
        (options.hide_zero, "hide_zero"),
        (
            options.formula_mode == ImportFormulaMode::TranslateRelativeA1
                && !options.copy_formulas,
            "formula translation without copy_formulas",
        ),
    ];
    if let Some((_, option)) = unsupported.into_iter().find(|(set, _)| *set) {
        return Err(RangeImportError::new(
            Kind::UnsupportedOption,
            anyhow!("range import does not support {option}"),
        ));
    }
    Ok(())
}

pub(crate) fn validate_workbook(editor: &XlsxEditor) -> ImportResult<bool> {
    let package = |error| RangeImportError::new(Kind::InvalidPackage, error);
    let types = part_text(&editor.parts, "[Content_Types].xml").map_err(package)?;
    let doc = Document::parse(&types).map_err(|error| package(error.into()))?;
    let path = format!("/{}", editor.workbook_part);
    let content_type = doc
        .root_element()
        .children()
        .find(|tag| {
            tag.has_tag_name("Override") && tag.attribute("PartName") == Some(path.as_str())
        })
        .and_then(|tag| tag.attribute("ContentType"));
    if content_type
        != Some("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
    {
        return Err(RangeImportError::new(
            Kind::UnsupportedWorkbook,
            anyhow!("range import requires an ordinary XLSX workbook"),
        ));
    }
    let workbook = part_text(&editor.parts, &editor.workbook_part).map_err(package)?;
    let doc = Document::parse(&workbook).map_err(|error| package(error.into()))?;
    Ok(doc
        .root_element()
        .children()
        .find(|node| node.has_tag_name((MAIN_NS, "workbookPr")))
        .and_then(|node| node.attribute("date1904"))
        .is_some_and(|value| matches!(value, "1" | "true")))
}

pub(crate) fn ensure_unsigned(editor: &XlsxEditor) -> Result<()> {
    let relationships = part_text(&editor.parts, "_rels/.rels")?;
    let doc = Document::parse(&relationships)?;
    ensure!(
        !editor.parts.iter().any(|part| part
            .name
            .split('/')
            .next()
            .is_some_and(|name| name.eq_ignore_ascii_case("_xmlsignatures")))
            && !doc.root_element().children().any(|node| node
                .attribute("Type")
                .is_some_and(|kind| kind.ends_with("/digital-signature/origin"))),
        "editing a signed workbook is unsupported"
    );
    Ok(())
}

fn find_sheet<'a>(editor: &'a XlsxEditor, name: &str) -> ImportResult<&'a SheetInfo> {
    editor
        .sheets()
        .iter()
        .find(|sheet| sheet.name.eq_ignore_ascii_case(name))
        .ok_or_else(|| {
            RangeImportError::new(Kind::WorksheetNotFound, anyhow!("worksheet is absent"))
                .at(name, None)
        })
}

fn regions(source: &str, start: &str) -> ImportResult<(Region, Region)> {
    let invalid = |error| RangeImportError::new(Kind::InvalidRange, error);
    let (first, last) = parse_cell_range(source).map_err(invalid)?;
    let origin = CellCoord::parse(start).map_err(invalid)?;
    let width = last.col - first.col + 1;
    let height = last.row - first.row + 1;
    let end = CellCoord {
        row: origin.row + height - 1,
        col: origin.col + width - 1,
    };
    if end.row > WorksheetAxis::Rows.limit() || end.col > WorksheetAxis::Columns.limit() {
        return Err(invalid(anyhow!(
            "mapped rectangle is outside the worksheet grid"
        )));
    }
    if u64::from(width) * u64::from(height) > MAX_CELLS {
        return Err(invalid(anyhow!("import exceeds {MAX_CELLS} cells")));
    }
    Ok((
        Region { first, last },
        Region {
            first: origin,
            last: end,
        },
    ))
}

fn sheet_text(editor: &XlsxEditor, sheet: &SheetInfo) -> ImportResult<String> {
    part_text(&editor.parts, &sheet.part)
        .map_err(|error| RangeImportError::new(Kind::InvalidPackage, error).at(&sheet.name, None))
}

fn parse_sheet<'i>(xml: &'i str, sheet: &SheetInfo) -> ImportResult<Document<'i>> {
    let doc = Document::parse(xml).map_err(|error| {
        RangeImportError::new(Kind::InvalidPackage, error.into()).at(&sheet.name, None)
    })?;
    if !doc.root_element().has_tag_name((MAIN_NS, "worksheet")) {
        return Err(RangeImportError::new(
            Kind::InvalidPackage,
            anyhow!("expected a transitional OOXML worksheet"),
        )
        .at(&sheet.name, None));
    }
    Ok(doc)
}

fn inspect_region<'a, 'i>(
    doc: &'a Document<'i>,
    sheet: &SheetInfo,
    region: Region,
    writable: bool,
) -> ImportResult<BTreeMap<Position, Node<'a, 'i>>> {
    let fail = |kind, error, coord| RangeImportError::new(kind, error).at(&sheet.name, coord);
    let root = doc.root_element();
    if writable
        && root
            .children()
            .any(|node| node.has_tag_name((MAIN_NS, "sheetProtection")))
    {
        return Err(fail(
            Kind::ProtectedDestination,
            anyhow!("target worksheet is protected"),
            None,
        ));
    }
    for merge in root
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "mergeCells")))
        .flat_map(|node| {
            node.children()
                .filter(|child| child.has_tag_name((MAIN_NS, "mergeCell")))
        })
    {
        let span = merge.attribute("ref").unwrap_or_default();
        if region.overlaps(
            parse_cell_range(span).map_err(|error| fail(Kind::InvalidPackage, error, None))?,
        ) {
            return Err(fail(
                Kind::OverlappingMerge,
                anyhow!("import intersects merge {span}"),
                None,
            ));
        }
    }
    let mut grids = root
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "sheetData")));
    let grid = grids.next().ok_or_else(|| {
        fail(
            Kind::InvalidPackage,
            anyhow!("worksheet has no sheetData"),
            None,
        )
    })?;
    if grids.next().is_some() {
        return Err(fail(
            Kind::InvalidPackage,
            anyhow!("worksheet has multiple sheetData elements"),
            None,
        ));
    }
    let mut cells = BTreeMap::new();
    for row in grid
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "row")))
    {
        for cell in row
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, "c")))
        {
            let coord = CellCoord::parse(cell.attribute("r").unwrap_or_default())
                .map_err(|error| fail(Kind::InvalidPackage, error, None))?;
            check_cell(cell, coord, region)
                .map_err(|(kind, error)| fail(kind, error, Some(coord)))?;
            if region.contains(coord) && cells.insert((coord.row, coord.col), cell).is_some() {
                return Err(fail(
                    Kind::InvalidPackage,
                    anyhow!("duplicate cell address"),
                    Some(coord),
                ));
            }
        }
    }
    Ok(cells)
}

fn check_cell(
    cell: Node<'_, '_>,
    coord: CellCoord,
    region: Region,
) -> std::result::Result<(), (Kind, anyhow::Error)> {
    let inside = region.contains(coord);
    for formula in cell
        .children()
        .filter(|node| node.has_tag_name((MAIN_NS, "f")))
    {
        let kind = formula.attribute("t").unwrap_or("normal");
        if kind == "shared" {
            continue;
        }
        let footprint = formula
            .attribute("ref")
            .map(parse_cell_range)
            .transpose()
            .map_err(|error| (Kind::InvalidPackage, error))?;
        if (kind != "normal" || footprint.is_some())
            && (inside || footprint.is_some_and(|bounds| region.overlaps(bounds)))
        {
            return Err((
                Kind::UnsupportedFormula,
                anyhow!("grouped formula {kind:?} intersects the selected range"),
            ));
        }
    }
    if !inside {
        return Ok(());
    }
    if cell
        .attributes()
        .any(|attr| attr.namespace().is_some() || !matches!(attr.name(), "r" | "s" | "t" | "ph"))
        || cell.children().filter(Node::is_element).any(|node| {
            node.tag_name().namespace() != Some(MAIN_NS)
                || !matches!(node.tag_name().name(), "f" | "v" | "is")
        })
    {
        return Err((
            Kind::UnsupportedCell,
            anyhow!("unsupported cell metadata or payload"),
        ));
    }
    for tag in ["f", "v", "is"] {
        if cell
            .children()
            .filter(|node| node.has_tag_name((MAIN_NS, tag)))
            .count()
            > 1
        {
            return Err((
                Kind::InvalidPackage,
                anyhow!("duplicate cell payload {tag}"),
            ));
        }
    }
    Ok(())
}

fn shared_formula<'a, 'input>(cell: Node<'a, 'input>) -> Option<Node<'a, 'input>> {
    cell.children()
        .find(|node| node.has_tag_name((MAIN_NS, "f")) && node.attribute("t") == Some("shared"))
}

fn reject_threaded_comments(editor: &XlsxEditor, sheet: &SheetInfo) -> ImportResult<()> {
    let part = relationships_part_path(&sheet.part);
    let Some(raw) = editor.parts.iter().find(|item| item.name == part) else {
        return Ok(());
    };
    let package = |error| RangeImportError::new(Kind::InvalidPackage, error).at(&sheet.name, None);
    let text = std::str::from_utf8(&raw.bytes).map_err(|error| package(error.into()))?;
    let doc = Document::parse(text).map_err(|error| package(error.into()))?;
    if doc
        .root_element()
        .children()
        .filter_map(|node| node.attribute("Type"))
        .any(|kind| {
            kind.rsplit('/')
                .next()
                .is_some_and(|name| name.to_ascii_lowercase().contains("threadedcomment"))
        })
    {
        return Err(RangeImportError::new(
            Kind::UnsupportedComment,
            anyhow!("threaded comments are unsupported"),
        )
        .at(&sheet.name, None));
    }
    Ok(())
}

struct Transfer<'a> {
    source_sheet: &'a SheetInfo,
    target_sheet: &'a SheetInfo,
    selection: Region,
    destination: Region,
    options: ImportRangeOptions,
}

struct FormulaScope<'a> {
    source: &'a XlsxEditor,
    target: &'a XlsxEditor,
    names: BTreeSet<String>,
    staged: &'a [&'a str],
    external: Option<ExternalScope<'a>>,
    rewrites: Vec<ExternalReferenceRewrite>,
}

impl<'a> FormulaScope<'a> {
    fn new(
        source: &'a XlsxEditor,
        target: &'a XlsxEditor,
        copy: bool,
        references: ImportRangeReferenceOptions<'a>,
    ) -> Result<Self> {
        let mut names = BTreeSet::new();
        if copy {
            for editor in [source, target] {
                let xml = part_text(&editor.parts, &editor.workbook_part)?;
                let book = Document::parse(&xml)?;
                names.extend(
                    book.descendants()
                        .filter(|node| node.has_tag_name((MAIN_NS, "definedName")))
                        .filter_map(|node| node.attribute("name"))
                        .map(str::to_ascii_uppercase),
                );
            }
        }
        Ok(Self {
            source,
            target,
            names,
            staged: references.staged_worksheets,
            external: references
                .external_links
                .map(|options| ExternalScope::new(source, target, options)),
            rewrites: Vec::new(),
        })
    }
}

#[derive(Default)]
struct NoteEdits {
    imported: LegacyNotes,
    removed: Vec<String>,
}

impl Transfer<'_> {
    fn plan_cells(
        &self,
        document: &Document<'_>,
        cells: BTreeMap<Position, Node<'_, '_>>,
        scope: &mut FormulaScope<'_>,
        summary: &mut ImportSummary,
    ) -> ImportResult<Vec<XlsxBatchCell>> {
        if !self.options.copy_values && !self.options.copy_formulas {
            return Ok(Vec::new());
        }
        let package = |error| {
            RangeImportError::new(Kind::InvalidPackage, error).at(&self.source_sheet.name, None)
        };
        let unsupported_formula = |coord, error| {
            RangeImportError::new(Kind::UnsupportedFormula, error)
                .at(&self.source_sheet.name, Some(coord))
        };
        let shared = cells
            .iter()
            .find_map(|(&(row, col), &cell)| shared_formula(cell).map(|_| CellCoord { row, col }))
            .map(|coord| {
                MemberFormulaIndex::from_worksheet(document)
                    .map_err(|error| unsupported_formula(coord, error))
            })
            .transpose()?;
        let strings = scope
            .source
            .shared_strings_part
            .as_deref()
            .map(|part| part_text(&scope.source.parts, part))
            .transpose()
            .map_err(package)?;
        let strings = strings
            .as_deref()
            .map(Document::parse)
            .transpose()
            .map_err(|error| package(error.into()))?;
        let strings = strings
            .as_ref()
            .map(|doc| string_items(doc).collect::<Vec<_>>());
        let mut writes = Vec::new();
        for row in self.selection.first.row..=self.selection.last.row {
            for col in self.selection.first.col..=self.selection.last.col {
                let origin = CellCoord { row, col };
                let end = self.selection.map_to(self.destination, origin);
                let node = cells.get(&(row, col)).copied();
                let expanded = node
                    .and_then(shared_formula)
                    .filter(|formula| formula.attribute("ref").is_none())
                    .and_then(|_| shared.as_ref())
                    .map(|index| {
                        if self.options.copy_formulas {
                            index.formula_for_import(origin)
                        } else {
                            // The value-only path reads the cached value.
                            Ok(String::new())
                        }
                    })
                    .transpose()
                    .map_err(|error| unsupported_formula(origin, error))?;
                let record = node
                    .map(|node| read_record(node, strings.as_deref(), expanded))
                    .transpose()
                    .map_err(|error| {
                        RangeImportError::new(Kind::InvalidPackage, error)
                            .at(&self.source_sheet.name, Some(origin))
                    })?;
                let formula = record.as_ref().and_then(|record| record.formula.as_deref());
                let value = if let Some(formula) = formula.filter(|_| self.options.copy_formulas) {
                    let formula = self.formula(scope, formula, origin, end)?;
                    summary.formulas_written += 1;
                    XlsxAppendValue::Formula(formula)
                } else {
                    let value = record
                        .filter(|_| self.options.copy_values)
                        .map(literal)
                        .transpose()
                        .map_err(|error| {
                            RangeImportError::new(Kind::UnsupportedCell, error)
                                .at(&self.source_sheet.name, Some(origin))
                        })?
                        .unwrap_or(CellValue::Blank);
                    if value == CellValue::Blank {
                        if !self.options.materialize_blank_cells {
                            continue;
                        }
                        summary.blank_cells_written += 1;
                    } else {
                        summary.values_written += 1;
                    }
                    XlsxAppendValue::Literal(value)
                };
                writes.push(XlsxBatchCell {
                    edit: XlsxAppendCell {
                        sheet: self.target_sheet.name.clone(),
                        address: end.reference(),
                        value,
                    },
                    mode: XlsxWriteMode::ReplaceRange,
                });
            }
        }
        Ok(writes)
    }

    fn formula(
        &self,
        scope: &mut FormulaScope<'_>,
        formula: &str,
        origin: CellCoord,
        end: CellCoord,
    ) -> ImportResult<String> {
        let fail = |kind, error| {
            RangeImportError::new(kind, error).at(&self.source_sheet.name, Some(origin))
        };
        if formula.trim().is_empty() || formula.starts_with('=') {
            return Err(fail(
                Kind::UnsupportedFormula,
                anyhow!("invalid stored formula text"),
            ));
        }
        let is_defined = |token: &str| scope.names.contains(&token.to_ascii_uppercase());
        let external_enabled = scope.external.is_some();
        let references = formula_refs::transfer_references(
            formula,
            external_enabled,
            self.options.formula_mode == ImportFormulaMode::PreserveText,
            is_defined,
        )
        .map_err(|error| fail(Kind::UnsupportedFormula, error))?;
        for name in references.local_sheets {
            let present = |editor: &XlsxEditor| {
                editor
                    .sheets()
                    .iter()
                    .any(|sheet| sheet.name.eq_ignore_ascii_case(&name))
            };
            let staged = scope
                .staged
                .iter()
                .any(|sheet| sheet.eq_ignore_ascii_case(&name));
            if !present(scope.target) || !(present(scope.source) || staged) {
                return Err(fail(
                    Kind::UnresolvedWorksheetReference,
                    anyhow!("worksheet {name:?} must exist in the target and be present in the source or explicitly declared as staged"),
                ));
            }
        }
        let mut formula_text = formula.to_owned();
        if let Some(policy) = scope.external.as_mut() {
            let mut edits = Vec::new();
            for reference in references.external {
                let resolved = policy
                    .resolve(&reference)
                    .map_err(|(kind, error)| fail(kind, error))?;
                if resolved.destination
                    != (ExternalReferenceDestination::External {
                        index: reference.index,
                    })
                {
                    edits.push((reference.range, resolved.qualifier));
                    scope.rewrites.push(ExternalReferenceRewrite {
                        source_worksheet: self.source_sheet.name.clone(),
                        source_cell: origin.reference(),
                        target_worksheet: self.target_sheet.name.clone(),
                        target_cell: end.reference(),
                        source_index: reference.index,
                        source_target: resolved.source_target,
                        source_sheet: reference.sheet,
                        destination: resolved.destination,
                    });
                }
            }
            formula_text = crate::apply_xml_edits(&formula_text, edits);
        }
        match self.options.formula_mode {
            ImportFormulaMode::PreserveText => Ok(formula_text),
            ImportFormulaMode::TranslateRelativeA1 => {
                let rebase = if external_enabled {
                    formula_refs::rebase_external_formula
                } else {
                    formula_refs::rebase_formula
                };
                rebase(
                    &formula_text,
                    i64::from(end.row) - i64::from(origin.row),
                    i64::from(end.col) - i64::from(origin.col),
                )
                .map_err(|error| fail(Kind::UnsupportedFormula, error))
            }
        }
    }

    fn transfer_notes(&self, source: &XlsxEditor, target: &XlsxEditor) -> ImportResult<NoteEdits> {
        let payloads = |editor: &XlsxEditor, sheet: &SheetInfo| {
            editor
                .read_legacy_note_payloads(&sheet.name)
                .map_err(|error| {
                    RangeImportError::new(Kind::UnsupportedComment, error).at(&sheet.name, None)
                })
        };
        let coord = |cell: &str, sheet: &SheetInfo| {
            CellCoord::parse(cell).map_err(|error| {
                RangeImportError::new(Kind::UnsupportedComment, error).at(&sheet.name, None)
            })
        };
        let mut edits = NoteEdits::default();
        let source_notes = payloads(source, self.source_sheet)?;
        for (cell, note) in source_notes {
            let origin = coord(&cell, self.source_sheet)?;
            if self.selection.contains(origin) {
                let target = self.selection.map_to(self.destination, origin);
                edits.imported.insert(target.reference(), note);
            }
        }
        // Only traverse the destination drawing if a note will be edited.
        // Unrelated VML stays opaque and is preserved with its relationships.
        for cell in payloads(target, self.target_sheet)?.into_keys() {
            if self.destination.contains(coord(&cell, self.target_sheet)?)
                && !edits.imported.contains_key(&cell)
            {
                edits.removed.push(cell);
            }
        }
        Ok(edits)
    }
}

fn read_record(
    node: Node<'_, '_>,
    strings: Option<&[Node<'_, '_>]>,
    expanded: Option<String>,
) -> Result<CellRecord> {
    if node.attribute("t") == Some("s") {
        let index = node
            .children()
            .find(|node| node.has_tag_name((MAIN_NS, "v")))
            .and_then(|value| value.text())
            .and_then(|value| value.parse::<usize>().ok());
        ensure!(index.is_some(), "malformed shared string index");
    }
    read_cell_record(
        node,
        || expanded.context("shared formula member is not indexed"),
        |index, _| {
            Ok(Some(rich_string_payload(
                *strings
                    .and_then(|items| items.get(index))
                    .context("source shared string index is out of range")?,
            )?))
        },
    )
}

fn literal(record: CellRecord) -> Result<CellValue> {
    let kind = record.value_type.as_deref().unwrap_or("n");
    let Some(text) = record.value else {
        return Ok(CellValue::Blank);
    };
    if text.is_empty() && !matches!(kind, "s" | "inlineStr" | "str") {
        return Ok(CellValue::Blank);
    }
    Ok(match kind {
        "n" => {
            ensure!(
                text.parse::<f64>().is_ok_and(f64::is_finite),
                "invalid numeric value"
            );
            CellValue::Number(text)
        }
        "s" | "str" | "inlineStr" => CellValue::Text(text),
        "b" => match text.as_str() {
            "0" | "false" => CellValue::Boolean(false),
            "1" | "true" => CellValue::Boolean(true),
            _ => anyhow::bail!("invalid boolean value"),
        },
        "e" => {
            crate::validate_error_token(&text)?;
            CellValue::Error(text)
        }
        _ => anyhow::bail!("unsupported stored cell type {kind:?}"),
    })
}
