//! Resolve and rewrite external worksheet qualifiers without opening external workbooks.
use crate::{
    formula_refs::ExternalQualifier,
    part_text, quoted_sheet_name, relationships_part_path,
    xlsx_range_import::RangeImportErrorKind as Kind,
    xlsx_sheet_edit::{internal_target, relationship_ids, same_name, REL_NS, TYPES, TYPE_NS},
    XlsxEditor, MAIN_NS, OFFICE_REL_NS,
};
use anyhow::{anyhow, ensure, Context, Result};
use roxmltree::{Document, Node};

/// Exact identity from the source package. The target is the decoded XML
/// Target attribute of its externalLinkPath relationship, with no URI rewriting.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct ExternalSheetMapping<'a> {
    pub source_index: u32,
    pub source_target: &'a str,
    pub source_sheet: &'a str,
    pub target_sheet: &'a str,
}

#[derive(Clone, Copy, Debug, Default)]
pub struct ExternalLinkOptions<'a> {
    pub preserve_matching: bool,
    pub local_mappings: &'a [ExternalSheetMapping<'a>],
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub enum ExternalReferenceDestination {
    External { index: u32 },
    Local { sheet: String },
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ExternalReferenceRewrite {
    pub source_worksheet: String,
    pub source_cell: String,
    pub target_worksheet: String,
    pub target_cell: String,
    pub source_index: u32,
    pub source_target: String,
    pub source_sheet: String,
    pub destination: ExternalReferenceDestination,
}

const LINK_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";

struct ExternalBook {
    target: String,
    sheets: Vec<String>,
}

pub(super) struct ExternalScope<'a> {
    source: &'a XlsxEditor,
    target: &'a XlsxEditor,
    options: ExternalLinkOptions<'a>,
    source_books: Option<Vec<ExternalBook>>,
    target_books: Option<Vec<ExternalBook>>,
}

pub(super) struct ResolvedReference {
    pub qualifier: String,
    pub source_target: String,
    pub destination: ExternalReferenceDestination,
}

impl<'a> ExternalScope<'a> {
    pub(super) fn new(
        source: &'a XlsxEditor,
        target: &'a XlsxEditor,
        options: ExternalLinkOptions<'a>,
    ) -> Self {
        Self {
            source,
            target,
            options,
            source_books: None,
            target_books: None,
        }
    }

    pub(super) fn resolve(
        &mut self,
        reference: &ExternalQualifier,
    ) -> std::result::Result<ResolvedReference, (Kind, anyhow::Error)> {
        use Kind::{
            ExternalLinkIdentityMismatch as Mismatch, ExternalLinkMappingRequired as Missing,
            InvalidExternalLink as Broken,
        };
        let source_books = load_links(&mut self.source_books, self.source)
            .map_err(|error| (Broken, error.context("source external links")))?;
        let source = source_books
            .get((reference.index - 1) as usize)
            .ok_or_else(|| {
                (
                    Broken,
                    anyhow!(
                        "source external index [{}] does not resolve",
                        reference.index
                    ),
                )
            })?;
        if !source
            .sheets
            .iter()
            .any(|name| same_name(name, &reference.sheet))
        {
            return Err((
                Broken,
                anyhow!(
                    "source external index [{}] does not declare worksheet {:?}",
                    reference.index,
                    reference.sheet
                ),
            ));
        }
        let mut mappings = self.options.local_mappings.iter().filter(|mapping| {
            mapping.source_index == reference.index
                && same_name(mapping.source_sheet, &reference.sheet)
        });
        let (qualifier, destination) = if let Some(mapping) = mappings.next() {
            if mappings.next().is_some() {
                return Err((
                    Kind::UnsupportedOption,
                    anyhow!(
                        "multiple local mappings match external index [{}] and {:?}",
                        reference.index,
                        reference.sheet
                    ),
                ));
            }
            if mapping.source_target != source.target {
                return Err((
                    Mismatch,
                    anyhow!(
                        "mapping identity does not match source external index [{}] and {:?}",
                        reference.index,
                        reference.sheet
                    ),
                ));
            }
            let mut sheets = self
                .target
                .sheets()
                .iter()
                .filter(|sheet| same_name(&sheet.name, mapping.target_sheet));
            let sheet = sheets
                .next()
                .filter(|_| sheets.next().is_none())
                .ok_or_else(|| {
                    (
                        Kind::UnresolvedWorksheetReference,
                        anyhow!(
                            "local mapping target {:?} is missing or ambiguous",
                            mapping.target_sheet
                        ),
                    )
                })?;
            (
                format!("{}!", quoted_sheet_name(&sheet.name)),
                ExternalReferenceDestination::Local {
                    sheet: sheet.name.clone(),
                },
            )
        } else {
            if !self.options.preserve_matching {
                return Err((Missing, anyhow!("external index [{}] and worksheet {:?} require an explicit mapping or verified preservation", reference.index, reference.sheet)));
            }
            if !absolute_identity(&source.target) {
                return Err((Mismatch, anyhow!("relative external target at source index [{}] requires an explicit local mapping", reference.index)));
            }
            let books = load_links(&mut self.target_books, self.target)
                .map_err(|error| (Broken, error.context("target external links")))?;
            let mut matches = books
                .iter()
                .enumerate()
                .filter(|(_, book)| book.target == source.target);
            let (offset, book) = matches
                .next()
                .filter(|_| matches.next().is_none())
                .ok_or_else(|| {
                    (
                        Mismatch,
                        anyhow!(
                            "source external index [{}] has no unique matching target identity",
                            reference.index
                        ),
                    )
                })?;
            if !book
                .sheets
                .iter()
                .any(|sheet| same_name(sheet, &reference.sheet))
            {
                return Err((
                    Mismatch,
                    anyhow!(
                        "target external workbook does not declare worksheet {:?}",
                        reference.sheet
                    ),
                ));
            }
            let index = u32::try_from(offset + 1).map_err(|error| (Broken, error.into()))?;
            let qualified = format!("[{index}]{}", reference.sheet);
            (
                format!("{}!", quoted_sheet_name(&qualified)),
                ExternalReferenceDestination::External { index },
            )
        };
        Ok(ResolvedReference {
            qualifier,
            source_target: source.target.clone(),
            destination,
        })
    }
}

fn absolute_identity(target: &str) -> bool {
    let lower = target.to_ascii_lowercase();
    lower.strip_prefix("file://").is_some_and(|path| {
        path.strip_prefix('/').is_some_and(|tail| {
            let p = tail.as_bytes();
            p.first().is_some_and(u8::is_ascii_alphabetic) && p.get(1..3) == Some(b":/")
        }) || !path.starts_with('/')
            && path
                .split_once('/')
                .is_some_and(|(host, rest)| !host.is_empty() && !rest.is_empty())
    }) || ["http://", "https://"].iter().any(|prefix| {
        lower
            .strip_prefix(prefix)
            .is_some_and(|rest| !rest.split('/').next().unwrap_or_default().is_empty())
    }) || target
        .as_bytes()
        .first()
        .is_some_and(u8::is_ascii_alphabetic)
        && matches!(target.as_bytes().get(1..3), Some(b":/" | b":\\"))
        || target.strip_prefix("\\\\").is_some_and(|path| {
            path.split_once('\\')
                .is_some_and(|(host, rest)| !host.is_empty() && !rest.is_empty())
        })
}

fn load_links<'a>(
    cache: &'a mut Option<Vec<ExternalBook>>,
    editor: &XlsxEditor,
) -> Result<&'a [ExternalBook]> {
    if cache.is_none() {
        *cache = Some(read_links(editor)?);
    }
    Ok(cache.as_deref().expect("external books loaded"))
}

fn read_links(editor: &XlsxEditor) -> Result<Vec<ExternalBook>> {
    let workbook = part_text(&editor.parts, &editor.workbook_part)?;
    let workbook = Document::parse(&workbook)?;
    let refs = only_child(workbook.root_element(), "externalReferences")?;
    let Some(refs) = refs else {
        return Ok(Vec::new());
    };
    let rel_path = relationships_part_path(&editor.workbook_part);
    let rel = part_text(&editor.parts, &rel_path)?;
    let rel = Document::parse(&rel)?;
    relationship_ids(&rel)?;
    let types = part_text(&editor.parts, TYPES)?;
    let types = Document::parse(&types)?;
    ensure!(
        types.root_element().has_tag_name((TYPE_NS, "Types")),
        "unexpected content types root"
    );
    let mut used_parts = std::collections::BTreeSet::new();
    refs.children()
        .filter(Node::is_element)
        .map(|reference| {
            ensure!(
                reference.has_tag_name((MAIN_NS, "externalReference")),
                "unknown externalReferences element"
            );
            let relationship = link(&rel, reference, "externalLink")?;
            let path = internal_target(&editor.workbook_part, relationship)?;
            ensure!(
                used_parts.insert(path.to_ascii_lowercase()),
                "an external link part is registered more than once"
            );
            let part_name = format!("/{path}");
            let mut types = types.root_element().children().filter(|n| {
                n.has_tag_name((TYPE_NS, "Override"))
                    && n.attribute("PartName") == Some(part_name.as_str())
            });
            ensure!(
                types.next().and_then(|n| n.attribute("ContentType")) == Some(LINK_TYPE)
                    && types.next().is_none(),
                "external link part has no unique externalLink content type"
            );
            read_external_book(editor, &path)
        })
        .collect()
}

fn read_external_book(editor: &XlsxEditor, path: &str) -> Result<ExternalBook> {
    let xml = part_text(&editor.parts, path)?;
    let doc = Document::parse(&xml)?;
    let root = doc.root_element();
    ensure!(
        root.has_tag_name((MAIN_NS, "externalLink")),
        "unexpected external link root"
    );
    ensure!(
        root.children()
            .filter(Node::is_element)
            .all(|node| node.has_tag_name((MAIN_NS, "externalBook"))
                || node.has_tag_name((MAIN_NS, "extLst"))),
        "external link has a non-workbook or unsupported payload"
    );
    let book =
        only_child(root, "externalBook")?.context("external link is not an ordinary workbook")?;
    let relationships = part_text(&editor.parts, &relationships_part_path(path))?;
    let rels = Document::parse(&relationships)?;
    relationship_ids(&rels)?;
    let relation = link(&rels, book, "externalLinkPath")?;
    ensure!(
        relation.attribute("TargetMode") == Some("External"),
        "external workbook relationship must have TargetMode=External"
    );
    let target = relation
        .attribute("Target")
        .filter(|target| !target.trim().is_empty() && !target.chars().any(char::is_control))
        .context("missing external workbook target")?
        .to_owned();
    let names =
        only_child(book, "sheetNames")?.context("external workbook does not declare sheetNames")?;
    let mut sheets: Vec<String> = Vec::new();
    for name in names.children().filter(Node::is_element) {
        ensure!(
            name.has_tag_name((MAIN_NS, "sheetName")),
            "unexpected external sheet name element"
        );
        let name = name
            .attribute("val")
            .filter(|value| !value.is_empty())
            .context("missing external worksheet name")?;
        ensure!(
            !sheets.iter().any(|used| same_name(used, name)),
            "duplicate external worksheet name"
        );
        sheets.push(name.to_owned());
    }
    Ok(ExternalBook { target, sheets })
}

fn only_child<'a, 'input>(
    parent: Node<'a, 'input>,
    name: &str,
) -> Result<Option<Node<'a, 'input>>> {
    let mut children = parent
        .children()
        .filter(|n| n.has_tag_name((MAIN_NS, name)));
    let first = children.next();
    ensure!(
        children.next().is_none(),
        "duplicate external link element <{name}>"
    );
    Ok(first)
}

fn link<'a, 'input>(
    relationships: &'a Document<'input>,
    owner: Node<'_, '_>,
    expected: &str,
) -> Result<Node<'a, 'input>> {
    let id = owner
        .attribute((OFFICE_REL_NS, "id"))
        .context("external link relationship ID missing")?;
    let rel = relationships
        .root_element()
        .children()
        .find(|n| n.has_tag_name((REL_NS, "Relationship")) && n.attribute("Id") == Some(id))
        .with_context(|| format!("external relationship {id:?} is absent"))?;
    ensure!(
        rel.attribute("Type") == Some(&format!("{OFFICE_REL_NS}/{expected}")),
        "unexpected type for external relationship {id:?}"
    );
    Ok(rel)
}
