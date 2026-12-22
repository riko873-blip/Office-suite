//! WebAssembly bridge between Sheets' TypeScript workbook model and
//! BetterOffice's Excel formula engine (`betteroffice-xlsx-calc`, Apache-2.0).
//!
//! The TypeScript side mirrors cell values and formulas into a lightweight
//! `xlsx_model::Workbook` here, asks for a recalculation, and copies the
//! changed values back. Cells are addressed 1-based, like Excel and our model.

use std::fmt::Write as _;

use serde_json::{json, Value as Json};
use wasm_bindgen::prelude::*;
use xlsx_calc::graph::DepGraph;
use xlsx_calc::{parse_formula, rebuild_and_recalc_all_after, recalc_after, EvalContext, RecalcResult};
use xlsx_model::{Cell, CellRange, CellRef, CellValue, DateSystem, DefinedName, ErrorValue, Sheet, SheetId, Workbook};

fn at(row: u32, col: u32) -> CellRef {
    CellRef::new(row.saturating_sub(1), col.saturating_sub(1))
}

fn error_from(code: &str) -> ErrorValue {
    match code {
        "#DIV/0!" => ErrorValue::Div0,
        "#NAME?" => ErrorValue::Name,
        "#NULL!" => ErrorValue::Null,
        "#NUM!" => ErrorValue::Num,
        "#REF!" => ErrorValue::Ref,
        "#VALUE!" => ErrorValue::Value,
        "#SPILL!" => ErrorValue::Spill,
        "#CALC!" => ErrorValue::Calc,
        _ => ErrorValue::NA,
    }
}

fn value_json(v: &CellValue) -> Json {
    match v {
        CellValue::Empty => Json::Null,
        CellValue::Number { value } => {
            if value.is_finite() {
                json!(value)
            } else {
                json!({ "e": "#NUM!" })
            }
        }
        CellValue::Text { value } => json!({ "s": value }),
        CellValue::Bool { value } => json!(value),
        CellValue::Error { value } => json!({ "e": value.as_str() }),
    }
}

#[wasm_bindgen]
pub struct Calc {
    wb: Workbook,
    graph: Option<DepGraph>,
    /// Formula edits since the last recalc; they need a graph update.
    pending_formulas: Vec<(SheetId, CellRef)>,
    /// Value edits since the last recalc.
    pending_values: Vec<(SheetId, CellRef)>,
}

impl Default for Calc {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl Calc {
    #[wasm_bindgen(constructor)]
    pub fn new() -> Calc {
        Calc { wb: Workbook::default(), graph: None, pending_formulas: Vec::new(), pending_values: Vec::new() }
    }

    /// Start over with these sheets (tab-separated names).
    pub fn reset(&mut self, sheet_names: &str, date1904: bool) {
        let mut wb = Workbook::default();
        if date1904 {
            wb.date_system = DateSystem::V1904;
        }
        for name in sheet_names.split('\t') {
            wb.sheets.push(Sheet::new(name));
        }
        self.wb = wb;
        self.graph = None;
        self.pending_formulas.clear();
        self.pending_values.clear();
    }

    /// Add a defined name. `local_sheet` is the sheet index for sheet-scoped names, or -1.
    pub fn add_name(&mut self, name: &str, formula: &str, local_sheet: i32) {
        self.wb.defined_names.push(DefinedName {
            name: name.to_string(),
            formula: formula.to_string(),
            local_sheet: if local_sheet >= 0 { Some(SheetId(local_sheet as u32)) } else { None },
            hidden: false,
        });
        self.graph = None;
    }

    fn put(&mut self, sheet: u32, row: u32, col: u32, value: CellValue, formula: Option<String>) {
        self.put_array(sheet, row, col, value, formula, None);
    }

    fn put_array(&mut self, sheet: u32, row: u32, col: u32, value: CellValue, formula: Option<String>, array_end: Option<CellRef>) {
        let sid = SheetId(sheet);
        let r = at(row, col);
        let Some(s) = self.wb.sheet_mut(sid) else { return };
        let had_formula = s.cell(r).and_then(|c| c.formula.as_ref()).is_some();
        let is_formula = formula.is_some();
        s.set_cell(r, Cell { value, formula, style: None });
        match array_end {
            Some(end) => s.set_array_formula(r, CellRange::new(r, end)),
            None => {
                if s.array_formula(r).is_some() {
                    s.clear_array_formula(r);
                }
            }
        }
        if had_formula || is_formula {
            self.pending_formulas.push((sid, r));
        } else {
            self.pending_values.push((sid, r));
        }
    }

    pub fn set_number(&mut self, sheet: u32, row: u32, col: u32, value: f64) {
        self.put(sheet, row, col, CellValue::Number { value }, None);
    }
    pub fn set_text(&mut self, sheet: u32, row: u32, col: u32, value: &str) {
        self.put(sheet, row, col, CellValue::Text { value: value.to_string() }, None);
    }
    pub fn set_bool(&mut self, sheet: u32, row: u32, col: u32, value: bool) {
        self.put(sheet, row, col, CellValue::Bool { value }, None);
    }
    pub fn set_error(&mut self, sheet: u32, row: u32, col: u32, code: &str) {
        self.put(sheet, row, col, CellValue::Error { value: error_from(code) }, None);
    }
    pub fn clear(&mut self, sheet: u32, row: u32, col: u32) {
        self.put(sheet, row, col, CellValue::Empty, None);
    }
    /// A formula without the leading "=".
    pub fn set_formula(&mut self, sheet: u32, row: u32, col: u32, formula: &str) {
        self.put(sheet, row, col, CellValue::Empty, Some(formula.to_string()));
    }

    /// A dynamic-array (or legacy array) formula anchored here whose result
    /// may spill; (row2, col2) is the last known corner of its result.
    pub fn set_array_formula(&mut self, sheet: u32, row: u32, col: u32, formula: &str, row2: u32, col2: u32) {
        let end = at(row2.max(row), col2.max(col));
        self.put_array(sheet, row, col, CellValue::Empty, Some(formula.to_string()), Some(end));
    }

    /// Recalculate. `full` rebuilds the dependency graph and recalculates every
    /// formula; otherwise only what the edits since the last call affect.
    /// `now` is the local date-time as an Excel serial (for NOW/TODAY).
    /// Returns JSON: {"changed":[[sheet,row,col,value],...],"spills":[[sheet,row,col,row2,col2],...]}.
    pub fn recalc(&mut self, full: bool, now: f64) -> String {
        let now = Some(now);
        let result: RecalcResult = match (&mut self.graph, full) {
            (Some(graph), false) => {
                for (sid, r) in self.pending_formulas.drain(..) {
                    let f = self.wb.sheet(sid).and_then(|s| s.cell(r)).and_then(|c| c.formula.clone());
                    graph.set_formula(sid, r, f.as_deref());
                    self.pending_values.push((sid, r));
                }
                graph.refresh_spills(&self.wb);
                let seeds: Vec<_> = self.pending_values.drain(..).collect();
                recalc_after(&mut self.wb, graph, &seeds, now)
            }
            _ => {
                let (graph, result) = rebuild_and_recalc_all_after(&mut self.wb, self.graph.as_ref(), now, None);
                self.graph = Some(graph);
                self.pending_formulas.clear();
                self.pending_values.clear();
                result
            }
        };
        self.report(&result)
    }

    fn report(&self, result: &RecalcResult) -> String {
        let mut changed = Vec::with_capacity(result.changed.len());
        for (sid, r) in &result.changed {
            let v = self.wb.sheet(*sid).and_then(|s| s.cell(*r)).map(|c| value_json(&c.value)).unwrap_or(Json::Null);
            changed.push(json!([sid.0, r.row + 1, r.col + 1, v]));
        }
        let mut spills = Vec::new();
        for (i, s) in self.wb.sheets.iter().enumerate() {
            for (anchor, range) in s.array_formulas() {
                spills.push(json!([i, anchor.row + 1, anchor.col + 1, range.end.row + 1, range.end.col + 1]));
            }
        }
        json!({ "changed": changed, "spills": spills, "cycles": result.cycle_cells.len() }).to_string()
    }

    /// Value of one cell as JSON (null for empty).
    pub fn value(&self, sheet: u32, row: u32, col: u32) -> String {
        self.wb
            .sheet(SheetId(sheet))
            .and_then(|s| s.cell(at(row, col)))
            .map(|c| value_json(&c.value))
            .unwrap_or(Json::Null)
            .to_string()
    }

    /// Evaluate a formula (without "=") in the context of a sheet, like
    /// Application.Evaluate. Returns the value as JSON, or {"e":"#NAME?"} when it
    /// doesn't parse.
    pub fn evaluate(&self, sheet: u32, formula: &str) -> String {
        let Ok(expr) = parse_formula(formula) else {
            return json!({ "e": "#NAME?" }).to_string();
        };
        let ctx = EvalContext::new(&self.wb, SheetId(sheet));
        let v = xlsx_calc::evaluate_entered_formula(&expr, &ctx, formula);
        value_json(&v).to_string()
    }

    /// True when the text parses as a formula.
    pub fn parses(&self, formula: &str) -> bool {
        parse_formula(formula).is_ok()
    }

    /// Engine version information for the About box.
    pub fn about() -> String {
        let mut s = String::new();
        let _ = write!(s, "betteroffice-xlsx-calc 0.7.1 (Apache-2.0)");
        s
    }
}
