use super::{
    dynamic, iteration::DisabledIterationCycle, Address, Calculation, CellCoord, Position, Sheet,
    Value, MAX_DEPTH, MAX_VISITS,
};
use crate::parse_cell_range;
use anyhow::{bail, ensure, Context, Result};
use roxmltree::Node;
use std::{
    collections::{BTreeMap, BTreeSet},
    sync::Arc,
};

mod sibling;

#[derive(Clone, Copy)]
pub(super) struct Inputs {
    pub(super) first: CellCoord,
    pub(super) second: Option<CellCoord>,
    pub(super) horizontal_first: bool,
    pub(super) first_deleted: bool,
    pub(super) second_deleted: bool,
}

impl Inputs {
    pub(super) fn from_formula(formula: Node<'_, '_>) -> Result<Self> {
        let two_variables = flag(formula, "dt2D")?;
        let first_deleted = flag(formula, "del1")?;
        let second_deleted = flag(formula, "del2")?;
        let input = |attribute| {
            let reference = formula
                .attribute(attribute)
                .context("data table has no input cell")?;
            recover_input(reference)
        };
        Ok(Self {
            first: input("r1")?,
            second: two_variables.then(|| input("r2")).transpose()?,
            horizontal_first: two_variables || flag(formula, "dtr")?,
            first_deleted,
            second_deleted,
        })
    }
}

struct Scenario {
    formula: Address,
    overrides: [Option<(Position, Address)>; 2],
}

#[derive(Default)]
pub(super) struct Tables {
    definitions: BTreeMap<Address, TableDefinition>,
    pub(super) members: BTreeMap<Address, Address>,
}

struct TableDefinition {
    inputs: Inputs,
    last: Position,
}

struct ScenarioMembers {
    anchor: Address,
    published: Option<Arc<BTreeMap<Address, Value>>>,
    previous: Arc<BTreeMap<Address, Value>>,
}

#[derive(Default)]
pub(super) struct TableOrder {
    active: BTreeSet<Address>,
    completed: BTreeSet<Address>,
    self_reading: Option<Address>,
    published_members: Option<Arc<BTreeMap<Address, Value>>>,
    previous_members: Arc<BTreeMap<Address, Value>>,
    scenario_members: Option<ScenarioMembers>,
    reading_member_selector: bool,
    used_iteration_seed: bool,
    evaluated_nested_table: bool,
    seeded_results: BTreeSet<Address>,
    siblings: Option<sibling::Pass>,
    sibling_seeds: Option<sibling::Seeds>,
    cross_worksheet_siblings: bool,
}

#[derive(Clone, Copy, Debug)]
struct ResolveTable {
    anchor: Address,
    publish_members: bool,
}

impl std::fmt::Display for ResolveTable {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(formatter, "resolve data table at {:?}", self.anchor)
    }
}

impl std::error::Error for ResolveTable {}

impl Tables {
    fn result_cells(&self, anchor: Address) -> impl Iterator<Item = Address> {
        let (sheet, (first_row, first_col)) = anchor;
        let (last_row, last_col) = self.definitions[&anchor].last;
        (first_row..=last_row)
            .flat_map(move |row| (first_col..=last_col).map(move |col| (sheet, (row, col))))
    }

    fn scenario(&self, anchor: Address, (sheet, (row, col)): Address) -> Scenario {
        let (first_row, first_col) = anchor.1;
        let horizontal = (sheet, (first_row - 1, col));
        let vertical = (sheet, (row, first_col - 1));
        let inputs = self.definitions[&anchor].inputs;
        let first = (inputs.first.row, inputs.first.col);
        match inputs.second {
            None if inputs.horizontal_first => Scenario {
                formula: vertical,
                overrides: [Some((first, horizontal)), None],
            },
            None => Scenario {
                formula: horizontal,
                overrides: [Some((first, vertical)), None],
            },
            Some(second) => {
                let second = (second.row, second.col);
                let row = (!inputs.first_deleted).then_some((first, horizontal));
                // The horizontal selector wins for a repeated local input.
                // Drop the losing selector before reading it or its dependencies.
                let column = (!inputs.second_deleted && (inputs.first_deleted || first != second))
                    .then_some((second, vertical));
                Scenario {
                    formula: (sheet, (first_row - 1, first_col - 1)),
                    overrides: [row, column],
                }
            }
        }
    }

    pub(super) fn references(
        &self,
        anchor: Address,
        address: Address,
    ) -> impl Iterator<Item = Address> {
        let scenario = self.scenario(anchor, address);
        std::iter::once(scenario.formula).chain(
            scenario
                .overrides
                .into_iter()
                .flatten()
                .map(|(_, header)| header),
        )
    }

    pub(super) fn record(
        &mut self,
        sheet: usize,
        anchor: Position,
        formula: Node<'_, '_>,
    ) -> Result<bool> {
        let (first, last) = parse_cell_range(
            formula
                .attribute("ref")
                .context("data table has no result range")?,
        )?;
        ensure!(
            (first.row, first.col) == anchor && first.row > 1 && first.col > 1,
            "data table anchor or headers are outside its expected worksheet layout"
        );
        let inputs = Inputs::from_formula(formula)?;
        let size = u64::from(last.row - first.row + 1) * u64::from(last.col - first.col + 1);
        ensure!(
            size <= (MAX_VISITS - self.members.len()) as u64,
            "data table result ranges exceed calculation budget"
        );
        let owner = (sheet, anchor);
        self.definitions.insert(
            owner,
            TableDefinition {
                inputs,
                last: (last.row, last.col),
            },
        );
        for row in first.row..=last.row {
            for col in first.col..=last.col {
                ensure!(
                    self.members.insert((sheet, (row, col)), owner).is_none(),
                    "overlapping data table result ranges"
                );
            }
        }
        Ok(true)
    }

    pub(super) fn verify_sheet(
        &self,
        index: usize,
        sheet: &Sheet,
        arrays: &dynamic::Arrays,
    ) -> Result<()> {
        for (&address, _) in self
            .members
            .range((index, (1, 1))..=(index, (1_048_576, 16_384)))
        {
            ensure!(
                !sheet.formulas.contains_key(&address.1)
                    && !sheet.is_grouped(address.1)
                    && !arrays.members.contains_key(&address)
                    && !arrays.legacy.members.contains_key(&address),
                "data table result overlaps another formula on worksheet {:?}",
                sheet.name
            );
        }
        Ok(())
    }
}

fn recover_input(reference: &str) -> Result<CellCoord> {
    let fallback = CellCoord { row: 1, col: 1 };
    let reference = reference.trim_start_matches('$');
    let column_len = reference
        .bytes()
        .take_while(u8::is_ascii_alphabetic)
        .count();
    let (column, row) = reference.split_at(column_len);
    let row = row.trim_start_matches('$');
    if column.len() > 3 || !row.bytes().all(|byte| byte.is_ascii_digit()) {
        return Ok(fallback);
    }

    let col = column.bytes().fold(0_u32, |value, byte| {
        value * 26 + u32::from(byte.to_ascii_uppercase() - b'A' + 1)
    });
    if col > 16_384 {
        return Ok(fallback);
    }

    // The reference wraps decimal row accumulation before checking the grid.
    // An absent or zero row denotes row one.
    let row = row.bytes().fold(0_u32, |value, byte| {
        value.wrapping_mul(10).wrapping_add(u32::from(byte - b'0'))
    });
    let row_index = (row.max(1) - 1) as i32;
    ensure!(
        row_index >= 0,
        "data table input row wraps below the worksheet"
    );
    if row_index >= 1_048_576 {
        return Ok(fallback);
    }
    Ok(CellCoord {
        row: row_index as u32 + 1,
        col: col.max(1),
    })
}

fn flag(node: Node<'_, '_>, name: &str) -> Result<bool> {
    match node.attribute(name) {
        None | Some("0" | "false") => Ok(false),
        Some("1" | "true") => Ok(true),
        Some(value) => anyhow::bail!("invalid data table {name}={value:?}"),
    }
}

impl Calculation {
    pub(super) fn workbook_cell(&mut self, address: Address) -> Result<Value> {
        if !self.dynamic.anchors.is_empty() {
            if let Some(anchor) = self.tables.members.get(&address).copied() {
                if !self.table_order.completed.contains(&anchor) {
                    let preceding = self
                        .tables
                        .definitions
                        .range(..=anchor)
                        .map(|(&owner, _)| owner)
                        .filter(|owner| !self.table_order.completed.contains(owner))
                        .collect::<Vec<_>>();
                    for owner in preceding {
                        self.resolve_whole_table(ResolveTable {
                            anchor: owner,
                            publish_members: false,
                        })?;
                    }
                }
            }
        }
        self.cell_after_tables(address).or_else(|error| {
            let Some(cycle) = error.downcast_ref::<DisabledIterationCycle>() else {
                return Err(error);
            };
            self.record_sibling_cycle(cycle.0);
            if !self.sheets[address.0].formulas.contains_key(&address.1) {
                return Err(error);
            }
            // Leave the cache out of the evaluation memo. A dependent formula
            // must keep its own cache when the same cycle interrupts it.
            let value = self
                .table_iteration_seed(address)?
                .context("missing disabled iteration cache source")?;
            Ok(if cycle.0 == address && value == Value::Blank {
                Value::Number(0.0)
            } else {
                value
            })
        })
    }

    fn cell_after_tables(&mut self, address: Address) -> Result<Value> {
        loop {
            let error = match self.cell(address, 0) {
                Ok(value) => return Ok(value),
                Err(error) => error,
            };
            let Some(&request) = error.downcast_ref::<ResolveTable>() else {
                return Err(error);
            };
            // A formula requesting a table result starts that whole table.
            // Run it after unwinding the formula so its other models may safely
            // read the workbook without an artificial cycle on that stack.
            self.resolve_whole_table(request)?;
        }
    }

    fn resolve_whole_table(&mut self, request: ResolveTable) -> Result<()> {
        let ResolveTable {
            anchor,
            publish_members,
        } = request;
        if !publish_members && self.table_order.completed.contains(&anchor) {
            return Ok(());
        }
        ensure!(
            self.table_order.active.len() < MAX_DEPTH,
            "nested data table calculation exceeds depth limit"
        );
        ensure!(
            self.table_order.active.insert(anchor),
            "circular data table dependency"
        );
        if let Some(pass) = &self.table_order.siblings {
            pass.begin(anchor)?;
        }
        if publish_members {
            if self.table_order.self_reading.replace(anchor).is_none() {
                // Some cells may have entered the memo before the model first
                // attempted a read of its own table. Restart at the anchor.
                let mut pending = self.invalidate_member_table(anchor);
                let mut invalidated = pending.iter().copied().collect();
                self.invalidate_dependents(&mut pending, &mut invalidated);
                self.read_history.discard(&invalidated);
            }
            self.table_order.published_members = Some(Arc::default());
        }
        let tables = Arc::clone(&self.tables);
        let result = tables.result_cells(anchor).try_for_each(|address| {
            let value = self.cell_after_tables(address)?;
            if let Some(pass) = &self.table_order.siblings {
                pass.publish(anchor, address, value.clone());
            }
            if let Some(published) = &mut self.table_order.published_members {
                Arc::make_mut(published).insert(address, value);
            }
            Ok::<_, anyhow::Error>(())
        });
        self.table_order.published_members = None;
        self.table_order.active.remove(&anchor);
        result?;
        self.table_order.completed.insert(anchor);
        Ok(())
    }

    pub(super) fn read_scenario_member(&self, address: Address) -> Result<Option<Value>> {
        ensure!(
            !(self.table_order.reading_member_selector
                && self.tables.members.contains_key(&address)),
            "data table input selector depends on its own result cells"
        );
        let Some(members) = &self.table_order.scenario_members else {
            return Ok(None);
        };
        if self.tables.members.get(&address) != Some(&members.anchor) {
            return Ok(None);
        }
        let Some(published) = &members.published else {
            return Err(ResolveTable {
                anchor: members.anchor,
                publish_members: true,
            }
            .into());
        };
        if let Some(value) = published
            .get(&address)
            .or_else(|| members.previous.get(&address))
        {
            return Ok(Some(value.clone()));
        }
        // The current table pass has not reached this member. Read its saved
        // value, including when the model reads its own cell.
        super::read_value(self.sheets[address.0].values.get(&address.1)).map(Some)
    }

    fn invalidate_member_table(&mut self, anchor: Address) -> Vec<Address> {
        self.table_order.completed.remove(&anchor);
        self.tables
            .result_cells(anchor)
            .filter(|address| self.memo.remove(address).is_some())
            .collect()
    }

    fn supports_own_member_reads(&self) -> bool {
        self.tables.definitions.len() == 1
            && self.iteration.is_none()
            && self.table_iteration_seeds.is_some()
    }

    pub(super) fn start_edited_table_member_pass(&mut self) -> Vec<Address> {
        if self.uses_sibling_pass() {
            self.reset_table_order();
            self.enable_sibling_pass();
            let members = self.tables.members.keys().copied();
            // Some nested results live in the pass and never enter the memo.
            // Invalidate their consumers as well as those of memoized members.
            return members
                .inspect(|address| {
                    self.memo.remove(address);
                })
                .collect();
        }
        if !self.supports_own_member_reads() {
            return Vec::new();
        }
        // Pending members in a new pass use the last published cache, even
        // when the edit is unrelated to the table's selectors or models.
        let previous = Arc::make_mut(&mut self.table_order.previous_members);
        previous.extend(self.tables.members.keys().filter_map(|address| {
            self.memo
                .get(address)
                .map(|value| (*address, value.clone()))
        }));
        self.table_order
            .self_reading
            .map(|anchor| self.invalidate_member_table(anchor))
            .unwrap_or_default()
    }

    pub(super) fn reset_table_order(&mut self) {
        self.table_order = TableOrder::default();
        self.dynamic.clear_scenario_reads();
    }

    pub(super) fn scenario_cycle_seed(&mut self, address: Address) -> Result<Option<Value>> {
        let inherited = self
            .table_order
            .sibling_seeds
            .as_ref()
            .and_then(|seeds| seeds.caller.get(&address));
        let value = match inherited {
            Some(value) => Some(value.clone()),
            None => self.table_iteration_seed(address)?,
        };
        if value.is_some() {
            self.table_order.used_iteration_seed = true;
            if let Some(seeds) = &mut self.table_order.sibling_seeds {
                seeds.cycles.insert(address);
            }
        }
        Ok(value)
    }

    pub(super) fn ordered_sibling_operands(&self) -> bool {
        self.table_order.siblings.is_some() && self.active_tables.len() == 1
    }

    pub(super) fn take_seeded_table_results(&mut self) -> BTreeSet<Address> {
        std::mem::take(&mut self.table_order.seeded_results)
    }

    pub(super) fn evaluate_data_table(
        &mut self,
        anchor: Address,
        address: Address,
        depth: usize,
    ) -> Result<Value> {
        self.read_table_model = true;
        if self.table_order.cross_worksheet_siblings
            && self.active_tables.iter().any(|owner| owner.0 != anchor.0)
        {
            // Resolve the other sheet's members as a group, isolating its
            // selectors from the calling scenario.
            return Err(sibling::CrossWorksheetTable.into());
        }
        if self.active_tables.contains(&anchor) {
            return Err(sibling::CircularTableDependency.into());
        }
        ensure!(
            self.active_tables.len() < MAX_DEPTH,
            "nested data table calculation exceeds depth limit"
        );
        let publish_members = self.table_order.self_reading == Some(anchor);
        if self.active_tables.is_empty()
            && (publish_members || !self.dynamic.anchors.is_empty())
            && !self.table_order.active.contains(&anchor)
        {
            return Err(ResolveTable {
                anchor,
                publish_members,
            }
            .into());
        }
        let scenario_model = self.tables.scenario(anchor, address);
        let guard_members =
            self.table_order.published_members.is_some() || self.table_order.siblings.is_some();
        let overrides = self.table_inputs(&scenario_model, depth, guard_members)?;

        let mut scenario = self.new_table_scope(anchor);
        scenario.scenario_inputs = overrides;
        if self.active_tables.is_empty() && self.supports_own_member_reads() {
            scenario.table_order.scenario_members = Some(ScenarioMembers {
                anchor,
                published: self.table_order.published_members.clone(),
                previous: Arc::clone(&self.table_order.previous_members),
            });
        }

        let result = scenario.cell(scenario_model.formula, depth);
        self.visits_left = scenario.visits_left;
        let value = result?;
        if !self.active_tables.is_empty() {
            self.table_order.evaluated_nested_table = true;
            self.table_order.used_iteration_seed |= scenario.table_order.used_iteration_seed;
        } else if self.iteration.is_none() && scenario.table_order.used_iteration_seed {
            if scenario.table_order.evaluated_nested_table {
                return Err(sibling::NestedIterationDisabled.into());
            }
            self.table_order.seeded_results.insert(address);
        }
        self.dynamic.finish_scenario(scenario.dynamic);
        self.record_table_model_reads(
            scenario_model.formula,
            scenario.dependencies,
            scenario.range_reads,
            !scenario.volatile.is_empty(),
        );
        Ok(value)
    }

    fn table_inputs(
        &mut self,
        model: &Scenario,
        depth: usize,
        guard_members: bool,
    ) -> Result<BTreeMap<Address, Value>> {
        let mut overrides = self.scenario_inputs.clone();
        for (input, header) in model.overrides.into_iter().flatten() {
            self.table_order.reading_member_selector = guard_members;
            let value = self.cell(header, depth);
            self.table_order.reading_member_selector = false;
            let value = match value {
                Err(error) if error.is::<DisabledIterationCycle>() => {
                    bail!("data table input selector depends on a circular formula with iteration disabled");
                }
                result => result?,
            };
            overrides.insert((header.0, input), value);
        }
        Ok(overrides)
    }

    fn new_table_scope(&self, anchor: Address) -> Self {
        // Model and scenario caches are independent of the workbook memo.
        let mut scenario = Self::from_sheets(Arc::clone(&self.sheets));
        scenario.cell_order = self.cell_order.clone();
        scenario.names = Arc::clone(&self.names);
        scenario.date_system = self.date_system;
        scenario.table_iteration_seeds = self.table_iteration_seeds.clone();
        scenario.inputs = self.inputs.clone();
        scenario.visits_left = self.visits_left;
        scenario.dynamic = self.dynamic.for_scenario(anchor, &self.memo);
        scenario.structured_tables = Arc::clone(&self.structured_tables);
        scenario.tables = Arc::clone(&self.tables);
        scenario.active_tables = self.active_tables.clone();
        scenario.active_tables.insert(anchor);
        scenario.table_order.siblings = self.table_order.siblings.clone();
        scenario.table_order.cross_worksheet_siblings = self.table_order.siblings.is_none()
            && (self.table_order.cross_worksheet_siblings
                || (self.active_tables.is_empty() && self.supports_sibling_pass()));
        scenario
    }

    fn record_table_model_reads(
        &mut self,
        formula: Address,
        dependencies: BTreeMap<Address, BTreeSet<Address>>,
        ranges: BTreeMap<Address, BTreeSet<super::Area>>,
        volatile: bool,
    ) {
        if let Some(frame) = self.reads.last_mut() {
            frame.dependencies.insert(formula);
            frame
                .dependencies
                .extend(dependencies.into_values().flatten());
            frame.ranges.extend(ranges.into_values().flatten());
            frame.volatile_dependency |= volatile;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::independent_calc::{read_formulas_with_groups, CellOrder, NumericEdit, MAIN_NS};
    use calamine::Data;
    use std::collections::BTreeSet;

    #[test]
    fn data_table_inputs_recover_coordinates_without_widening_worksheet_addresses() {
        for (reference, expected) in [
            ("#REF!", "A1"),
            ("", "A1"),
            ("Sheet1!B1", "A1"),
            (" B1", "A1"),
            ("B1$", "A1"),
            ("A$B1", "A1"),
            ("B1048577", "A1"),
            ("XFE0", "A1"),
            ("$b$$001", "B1"),
            ("B00", "B1"),
            ("B$", "B1"),
            ("10", "A10"),
            ("B4294967298", "B2"),
            ("B4296015872", "B1048576"),
        ] {
            assert_eq!(
                recover_input(reference).unwrap().reference(),
                expected,
                "{reference:?}"
            );
        }
        assert!(recover_input("B4294967295").is_err());
        assert!(CellCoord::parse("B00").is_err());
    }

    #[test]
    fn duplicate_table_inputs_only_read_the_winning_active_selector() {
        let anchor = (0, (9, 6));
        for (markers, selector) in [
            ("", Some((0, (8, 6)))),
            ("del1='1'", Some((0, (9, 5)))),
            ("del2='1'", Some((0, (8, 6)))),
            ("del1='1' del2='1'", None),
        ] {
            let xml =
                format!("<f t='dataTable' ref='F9:G10' dt2D='1' r1='' r2='#REF!' {markers}/>");
            let document = roxmltree::Document::parse(&xml).unwrap();
            let mut tables = Tables::default();
            tables.record(0, anchor.1, document.root_element()).unwrap();
            let expected = std::iter::once((0, (8, 5)))
                .chain(selector)
                .collect::<Vec<_>>();
            assert_eq!(
                tables.references(anchor, anchor).collect::<Vec<_>>(),
                expected
            );
        }
    }

    fn disabled_iteration_table(model: &str, second_model: &str) -> Calculation {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
              <row r="1"><c r="B1"/><c r="H1"><f>SUM(E9:F10)</f></c>
                <c r="I1"><f>IFERROR(P1,987)</f></c>
                <c r="J1"><f>IF(FALSE,P1,17)</f></c><c r="P1"><f>{model}</f></c></row>
              <row r="2"><c r="B2"/><c r="H2"><f>P1</f></c></row>
              <row r="8"><c r="E8"><f>P1</f></c><c r="F8"><f>{second_model}</f></c>
                <c r="G8"><f>B1*2</f></c></row>
              <row r="9"><c r="D9"/><c r="E9"><f t="dataTable" ref="E9:G10" r1="B1"/></c></row>
              <row r="10"><c r="D10"/></row>
            </sheetData></worksheet>"#
        );
        let values = BTreeMap::from([
            ((1, 2), Data::Int(3)),
            ((1, 9), Data::Int(-1307)),
            ((1, 16), Data::Int(1)),
            ((2, 2), Data::Int(0)),
            ((2, 8), Data::Int(-1003)),
            ((8, 5), Data::Int(-1000)),
            ((8, 6), Data::Int(-1001)),
            ((9, 4), Data::Int(8)),
            ((10, 4), Data::Int(16)),
            ((10, 5), Data::Int(-781)),
        ]);
        let mut tables = Tables::default();
        let sheet = read_formulas_with_groups(
            "Sensitivity",
            &xml,
            values,
            &mut dynamic::Arrays::default(),
            0,
            &BTreeSet::new(),
            Some((&mut CellOrder::default(), &mut tables)),
        )
        .unwrap();
        let mut calc = Calculation::from_sheets(vec![sheet]);
        calc.tables = Arc::new(tables);
        calc
    }

    #[test]
    fn disabled_iteration_keeps_each_blocked_cache_and_calculates_the_table() {
        let mut calc = disabled_iteration_table("(P1+B1)/2", "100*P1+B1");
        let requests = ["P1", "E8", "F8", "H2", "I1", "J1", "E9", "F9", "H1"].map(String::from);
        let calculated: Vec<_> = calc
            .preview("Sensitivity", &requests)
            .unwrap()
            .into_iter()
            .map(|cell| cell.calculated)
            .collect();
        assert_eq!(
            calculated,
            [1.0, -1000.0, -1001.0, -1003.0, -1307.0, 17.0, 4.5, 458.0, 1337.0].map(Value::Number)
        );

        let mut without_table = disabled_iteration_table("(P1+B1)/2", "100*P1+B1");
        without_table.tables = Arc::default();
        let error = without_table
            .preview("Sensitivity", &["P1".into()])
            .unwrap_err();
        assert!(format!("{error:#}").contains("circular dependency"));
    }

    #[test]
    fn disabled_iteration_edit_refreshes_models_that_read_a_seed() {
        let mut calc = disabled_iteration_table("IF(B1=3,5,(P1+B1)/2)", "100*P1+B1");
        let requests = ["P1", "H1", "G9", "G10"].map(String::from);
        let results = |calc: &mut Calculation| {
            calc.preview("Sensitivity", &requests)
                .unwrap()
                .into_iter()
                .map(|cell| cell.calculated)
                .collect::<Vec<_>>()
        };
        assert_eq!(
            results(&mut calc),
            [5.0, 1337.0, 16.0, 32.0].map(Value::Number)
        );
        let invalidated = calc
            .edit(&NumericEdit {
                sheet: "Sensitivity".into(),
                cell: "B2".into(),
                number: 4.0,
            })
            .unwrap();
        assert_eq!(
            invalidated,
            ["H1", "E9", "F9", "E10", "F10"]
                .map(|cell| (String::from("Sensitivity"), String::from(cell)))
        );
        assert_eq!(
            results(&mut calc),
            [5.0, 1741.0, 16.0, 32.0].map(Value::Number)
        );
    }

    #[test]
    fn reading_a_later_member_starts_the_table_with_saved_then_published_values() {
        let mut calc = disabled_iteration_table("(P1+B1)/2", "P1+E10");
        let requests = ["F10", "F9", "E10", "H1"].map(String::from);
        let results = |calc: &mut Calculation| {
            calc.preview("Sensitivity", &requests)
                .unwrap()
                .into_iter()
                .map(|cell| cell.calculated)
                .collect::<Vec<_>>()
        };
        assert_eq!(
            results(&mut calc),
            [17.0, -776.5, 8.5, -746.5].map(Value::Number)
        );
        let invalidated = calc
            .edit(&NumericEdit {
                sheet: "Sensitivity".into(),
                cell: "Z1".into(),
                number: 9.0,
            })
            .unwrap();
        assert_eq!(
            invalidated,
            ["H1", "E9", "F9", "G9", "E10", "F10", "G10"]
                .map(|cell| ("Sensitivity".to_owned(), cell.to_owned()))
        );
        assert_eq!(
            results(&mut calc),
            [17.0, 13.0, 8.5, 43.0].map(Value::Number)
        );
    }

    #[test]
    fn data_table_overrides_are_isolated_and_cross_sheet_edits_reach_results() {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN_NS}"><sheetData>
              <row r="1"><c r="B1"><f>Inputs!A1+1</f></c><c r="B2"><f>SUM(E9:E10)</f></c></row>
              <row r="8"><c r="E8"><f>100*B1+Inputs!A1</f></c></row>
              <row r="9"><c r="E9"><f t="dataTable" ref="E9:E10" r1="B1"/></c></row>
            </sheetData></worksheet>"#
        );
        let mut tables = Tables::default();
        let data = read_formulas_with_groups(
            "Sensitivity",
            &xml,
            BTreeMap::from([((9, 4), Data::Int(2)), ((10, 4), Data::Int(4))]),
            &mut dynamic::Arrays::default(),
            0,
            &BTreeSet::new(),
            Some((&mut CellOrder::default(), &mut tables)),
        )
        .unwrap();
        let inputs = Sheet {
            name: "Inputs".into(),
            values: BTreeMap::from([((1, 1), Data::Int(3))]),
            formulas: BTreeMap::new(),
            excluded: Vec::new(),
        };
        let mut calc = Calculation::from_sheets(vec![data, inputs]);
        calc.tables = Arc::new(tables);
        assert_eq!(calc.cell((0, (2, 2)), 0).unwrap(), Value::Number(606.0));
        assert_eq!(calc.cell((0, (1, 2)), 0).unwrap(), Value::Number(4.0));

        let invalidated = calc
            .edit(&NumericEdit {
                sheet: "Inputs".into(),
                cell: "A1".into(),
                number: 7.0,
            })
            .unwrap();
        assert!(invalidated.contains(&("Sensitivity".into(), "B2".into())));
        assert_eq!(calc.cell((0, (9, 5)), 0).unwrap(), Value::Number(207.0));
        assert_eq!(calc.cell((0, (10, 5)), 0).unwrap(), Value::Number(407.0));
        assert_eq!(calc.cell((0, (2, 2)), 0).unwrap(), Value::Number(614.0));
        assert_eq!(calc.cell((0, (1, 2)), 0).unwrap(), Value::Number(8.0));
    }
}
