use super::{Address, Calculation, ResolveTable, Value};
use anyhow::{ensure, Context, Error, Result};
use std::{
    cell::RefCell,
    collections::{BTreeMap, BTreeSet},
    rc::Rc,
    sync::Arc,
};

#[derive(Debug)]
pub(super) struct NestedIterationDisabled;

impl std::fmt::Display for NestedIterationDisabled {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(
            "nested data tables with circular formula evaluation and iteration disabled are unsupported",
        )
    }
}

impl std::error::Error for NestedIterationDisabled {}

#[derive(Debug)]
pub(super) struct CircularTableDependency;

impl std::fmt::Display for CircularTableDependency {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("circular data table dependency")
    }
}

impl std::error::Error for CircularTableDependency {}

#[derive(Debug)]
pub(super) struct CrossWorksheetTable;

impl std::fmt::Display for CrossWorksheetTable {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("cross-worksheet data table evaluation requires a workbook pass")
    }
}

impl std::error::Error for CrossWorksheetTable {}

#[derive(Clone, Default)]
pub(super) struct Pass(Rc<RefCell<PassState>>);

#[derive(Default)]
struct PassState {
    tables: BTreeMap<Address, TableMembers>,
    observations: BTreeMap<Address, Observation>,
    blocked_cycles: BTreeSet<Address>,
}

#[derive(Default)]
struct TableMembers {
    values: BTreeMap<Address, Value>,
    repair: Option<Repair>,
}

#[derive(Clone)]
struct Observation {
    anchor: Address,
    member: Address,
    value: Value,
}

impl Pass {
    pub(super) fn begin(&self, anchor: Address) -> Result<()> {
        let mut state = self.0.borrow_mut();
        ensure!(
            !state.tables.contains_key(&anchor),
            "data table pass already started"
        );
        state.tables.insert(anchor, TableMembers::default());
        Ok(())
    }

    pub(super) fn publish(&self, anchor: Address, address: Address, value: Value) {
        self.0
            .borrow_mut()
            .tables
            .get_mut(&anchor)
            .expect("running data table")
            .values
            .insert(address, value);
    }
}

impl PassState {
    fn finish_repair(&mut self, observation: Observation) {
        let table = self
            .tables
            .get_mut(&observation.anchor)
            .expect("nested data table is complete");
        table.values.insert(observation.member, observation.value);
        table.repair = None;
    }
}

#[derive(Clone, Copy)]
struct Repair {
    requested: Address,
    cycle: Option<Address>,
    origin: Address,
}

pub(super) struct Seeds {
    pub(super) caller: Arc<BTreeMap<Address, Value>>,
    pub(super) cycles: BTreeSet<Address>,
}

impl Calculation {
    pub(in crate::independent_calc) fn can_retry_sibling_pass(&self, error: &Error) -> bool {
        (error.is::<NestedIterationDisabled>()
            || error.is::<CircularTableDependency>()
            || error.is::<CrossWorksheetTable>())
            && self.supports_sibling_pass()
    }

    pub(in crate::independent_calc) fn supports_sibling_pass(&self) -> bool {
        if self.iteration.is_some()
            || self.table_iteration_seeds.is_none()
            || self.tables.definitions.len() != 2
        {
            return false;
        }
        let mut definitions = self.tables.definitions.iter();
        let (left, first) = definitions.next().expect("two data tables");
        let (right, second) = definitions.next().expect("two data tables");
        (left.0 != right.0 || first.inputs.first != second.inputs.first)
            && [first, second]
                .iter()
                .all(|table| table.inputs.second.is_none() && !table.inputs.horizontal_first)
    }

    pub(in crate::independent_calc) fn enable_sibling_pass(&mut self) {
        self.table_order.siblings = Some(Pass::default());
    }

    pub(in crate::independent_calc) fn uses_sibling_pass(&self) -> bool {
        self.table_order.siblings.is_some()
    }

    pub(super) fn record_sibling_cycle(&self, address: Address) {
        if let Some(pass) = &self.table_order.siblings {
            pass.0.borrow_mut().blocked_cycles.insert(address);
        }
    }

    pub(in crate::independent_calc) fn calculate_ordered_table_workbook(
        &mut self,
    ) -> Result<BTreeMap<Address, Value>> {
        let mut values = BTreeMap::new();
        let tables = Arc::clone(&self.tables);
        let sheets = Arc::clone(&self.sheets);
        for (sheet, data) in sheets.iter().enumerate() {
            ensure!(
                data.excluded.is_empty(),
                "unsupported grouped formula on worksheet {:?}",
                data.name
            );
            let formulas = data.formulas.keys().map(|&position| (sheet, position));
            let members = tables
                .members
                .range((sheet, (1, 1))..=(sheet, (1_048_576, 16_384)));
            // Match the order used by cache writeback. The requested cells
            // can depend on an ordinary formula that starts the other table.
            for address in formulas.chain(members.map(|(&address, _)| address)) {
                values.insert(address, self.workbook_cell(address)?);
            }
        }
        Ok(values)
    }

    pub(in crate::independent_calc) fn read_sibling_member(
        &mut self,
        address: Address,
        depth: usize,
    ) -> Result<Option<Value>> {
        let Some(pass) = self.table_order.siblings.clone() else {
            return Ok(None);
        };
        let Some(&anchor) = self.tables.members.get(&address) else {
            return Ok(None);
        };
        if self.active_tables.contains(&anchor) {
            // Re-entry reads the in-flight table without scheduling it again.
            // Pending members expose the previous completed pass or source.
            if let Some(value) = pass.0.borrow().tables[&anchor].values.get(&address) {
                return Ok(Some(value.clone()));
            }
            return self.table_iteration_seed(address);
        }

        if self.active_tables.is_empty() {
            if self.table_order.active.contains(&anchor) {
                return Ok(None);
            }
            let repair = {
                let state = pass.0.borrow();
                let Some(table) = state.tables.get(&anchor) else {
                    return Err(ResolveTable {
                        anchor,
                        publish_members: false,
                    }
                    .into());
                };
                table.repair
            };
            if let Some(repair) = repair {
                if let Some(observer) = self
                    .reads
                    .last()
                    .filter(|_| anchor.0 == repair.origin.0 && anchor < repair.origin)
                {
                    // A formula can observe a refresh without completing.
                    // Publish its result only if that formula finishes.
                    let observer = observer.address;
                    let previous = pass.0.borrow().observations.get(&observer).cloned();
                    let observation = match previous {
                        Some(observation) => observation,
                        None => {
                            let (value, _) = self.run_sibling_model(
                                anchor,
                                repair.requested,
                                depth,
                                Arc::default(),
                                None,
                            )?;
                            let observation = Observation {
                                anchor,
                                member: repair.requested,
                                value,
                            };
                            pass.0
                                .borrow_mut()
                                .observations
                                .insert(observer, observation.clone());
                            observation
                        }
                    };
                    if address == observation.member {
                        return Ok(Some(observation.value));
                    }
                } else {
                    // Across worksheets the nested refresh publishes even
                    // if the caller later stops on a circular formula. A
                    // cycle already encountered by the ordinary pass uses
                    // its saved seed for the refresh.
                    let cycle = repair.cycle.filter(|cycle| {
                        anchor.0 == repair.origin.0
                            || pass.0.borrow().blocked_cycles.contains(cycle)
                    });
                    let forced = cycle
                        .map(|cycle| {
                            let seed = self
                                .table_iteration_seed(cycle)?
                                .context("missing stored circular formula seed for data table")?;
                            Ok::<_, Error>((cycle, seed))
                        })
                        .transpose()?;
                    let (value, _) = self.run_sibling_model(
                        anchor,
                        repair.requested,
                        depth,
                        Arc::default(),
                        forced,
                    )?;
                    pass.0.borrow_mut().finish_repair(Observation {
                        anchor,
                        member: repair.requested,
                        value,
                    });
                }
            }
            return Ok(Some(
                pass.0.borrow().tables[&anchor].values[&address].clone(),
            ));
        }

        if let Some(value) = self.memo.get(&address) {
            return Ok(Some(value.clone()));
        }
        let value = self.read_nested_sibling(&pass, anchor, address, depth)?;
        // Multiple reads by one calling formula scenario share this refresh.
        self.memo.insert(address, value.clone());
        Ok(Some(value))
    }

    pub(in crate::independent_calc) fn finish_sibling_observation(
        &self,
        formula: Address,
        completed: bool,
    ) {
        if self.active_tables.is_empty() {
            if let Some(pass) = &self.table_order.siblings {
                let mut state = pass.0.borrow_mut();
                if let Some(observation) = state.observations.remove(&formula) {
                    if completed {
                        state.finish_repair(observation);
                    }
                }
            }
        }
    }

    fn read_nested_sibling(
        &mut self,
        pass: &Pass,
        anchor: Address,
        requested: Address,
        depth: usize,
    ) -> Result<Value> {
        let previously_requested = {
            let state = pass.0.borrow();
            match state.tables.get(&anchor) {
                Some(table) => match table.repair {
                    Some(repair) if repair.requested == requested => Some(repair),
                    _ => return Ok(table.values[&requested].clone()),
                },
                None => None,
            }
        };
        let caller = Arc::new(self.memo.clone());
        if let Some(repair) = previously_requested {
            let (value, cycle) = self.run_sibling_model(anchor, requested, depth, caller, None)?;
            ensure!(
                cycle == repair.cycle,
                "nested data table changed its circular formula during refresh"
            );
            return Ok(value);
        }

        // The first nested read evaluates every member with the destination
        // table's selectors and the same snapshot of the caller's cycle seeds.
        pass.begin(anchor)?;
        let mut requested_cycle = None;
        let tables = Arc::clone(&self.tables);
        for address in tables.result_cells(anchor) {
            let (value, cycle) =
                self.run_sibling_model(anchor, address, depth, Arc::clone(&caller), None)?;
            if address == requested {
                requested_cycle = cycle;
            }
            pass.publish(anchor, address, value);
        }
        let origin = *self.active_tables.first().expect("nested table requester");
        ensure!(
            origin.0 != anchor.0 || requested_cycle.is_some(),
            "nested data table requested member has no circular formula seed"
        );
        let mut active = pass.0.borrow_mut();
        let table = active
            .tables
            .get_mut(&anchor)
            .expect("nested data table is complete");
        table.repair = Some(Repair {
            requested,
            cycle: requested_cycle,
            origin,
        });
        Ok(table.values[&requested].clone())
    }

    fn run_sibling_model(
        &mut self,
        anchor: Address,
        address: Address,
        depth: usize,
        caller: Arc<BTreeMap<Address, Value>>,
        forced_seed: Option<(Address, Value)>,
    ) -> Result<(Value, Option<Address>)> {
        let model = self.tables.scenario(anchor, address);
        let mut scope = self.new_table_scope(anchor);
        scope.table_order.sibling_seeds = Some(Seeds {
            caller,
            cycles: BTreeSet::new(),
        });
        let result = (|| {
            scope.scenario_inputs = scope.table_inputs(&model, depth, true)?;
            if let Some((address, seed)) = forced_seed {
                scope.scenario_inputs.insert(address, seed);
            }
            scope.cell(model.formula, depth)
        })();
        self.visits_left = scope.visits_left;
        let mut value = result?;
        super::super::normalize_cell_result(&mut value);
        let cycles = scope
            .table_order
            .sibling_seeds
            .take()
            .expect("sibling model seed tracking")
            .cycles;
        ensure!(
            cycles.len() <= 1,
            "nested data table model uses multiple circular formula seeds"
        );
        self.record_table_model_reads(
            model.formula,
            scope.dependencies,
            scope.range_reads,
            !scope.volatile.is_empty(),
        );
        Ok((value, cycles.into_iter().next()))
    }
}
