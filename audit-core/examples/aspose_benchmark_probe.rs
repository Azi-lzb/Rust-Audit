//! Local benchmark adapter; never called by the product or GUI.
use anyhow::{Context, Result};
use excel_editor::{ExcelEditPlan, OpenpyxlXlsxValidator, OutputValidator};
use serde_json::{json, Value};
use std::{io::{self, BufRead, Write}, path::Path, time::Instant};

fn path<'a>(v: &'a Value, key: &str) -> Result<&'a Path> {
    Ok(Path::new(v[key].as_str().with_context(|| format!("missing {key}"))?))
}
fn run(v: &Value) -> Result<Value> {
    match v["action"].as_str().unwrap_or("") {
        "prepare_calculation" => {
            audit_core::s1_formula_copy::prepare_s1_recalculation_source_copy(path(v,"source")?,path(v,"output")?)?;
            Ok(json!({"prepared":true}))
        }
        "plan" => {
            let optional = |key: &str| v[key].as_str().map(Path::new);
            let mut result = audit_core::s1_formula_copy::build_s1_formula_copy_edit_plan(
                path(v,"source")?, path(v,"template")?, path(v,"output")?,
                optional("config"), optional("external"),
            )?;
            if let Some(engine) = v["engine"].as_str() {
                let (modifier, _) = audit_core::excel_route::production_modifier_with_edit_engine(
                    "S1-F01", engine,
                )?;
                result.configure_for_modifier(&modifier)?;
            }
            Ok(json!({"plan":result.edit_plan}))
        }
        "edit" => {
            let plan: ExcelEditPlan = serde_json::from_value(v["plan"].clone())?;
            let engine = v["engine"].as_str().context("missing engine")?;
            let (modifier, _) = audit_core::excel_route::production_modifier_with_edit_engine("S1-F01",engine)?;
            let started = Instant::now();
            let report = modifier.execute(&plan)?;
            Ok(json!({"elapsed_ms":started.elapsed().as_secs_f64()*1000.,"report":report}))
        }
        "calculate_rea" => {
            let result = audit_core::s1_recalculation::recalculate_s1_formula_copy(
                None, path(v, "source")?, path(v, "output")?, "aspose-rust",
            )?;
            Ok(json!({"elapsed_ms": result.elapsed_ms, "engine": result.engine}))
        }
        "calculate" => {
            let output = path(v,"output")?;
            anyhow::ensure!(!output.exists(), "output already exists");
            std::fs::copy(path(v,"source")?, output)?;
            let mut config = audit_core::bo_calc::BoCalcConfig::from_env();
            config.enabled = true;
            config.fallback_com = false;
            config.fallback_libreoffice = false;
            let started = Instant::now();
            let result = audit_core::bo_calc::recalculate(output, &config)?;
            Ok(json!({"elapsed_ms":started.elapsed().as_secs_f64()*1000.,
                "engine":result.application,"rounds":result.rounds_used,
                "limited":result.limited_cells,"errors":result.error_cells,
                "open_ms":result.open_elapsed.as_secs_f64()*1000.,
                "calculation_ms":result.calc_elapsed.as_secs_f64()*1000.,
                "save_ms":result.save_elapsed.as_secs_f64()*1000.}))
        }
        "validate" => {
            let plan: ExcelEditPlan = serde_json::from_value(v["plan"].clone())?;
            OpenpyxlXlsxValidator.validate(&plan,path(v,"output")?)?;
            Ok(json!({"validated":true}))
        }
        _ => anyhow::bail!("unknown benchmark action"),
    }
}
fn main() -> Result<()> {
    for line in io::stdin().lock().lines() {
        let line = line?;
        let result = serde_json::from_str(&line).context("benchmark request JSON").and_then(|v|run(&v));
        let response = match result {
            Ok(value) => json!({"ok":true,"result":value}),
            Err(error) => json!({"ok":false,"error":format!("{error:#}")}),
        };
        println!("{}",serde_json::to_string(&response)?);
        io::stdout().flush()?;
    }
    Ok(())
}
