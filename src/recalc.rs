//! Limited recalculation of simple formulas.
//!
//! This is NOT a general formula engine (IronCalc and CellRune already
//! occupy that niche — the README says so plainly). It evaluates the
//! documented subset of functions and operators, in dependency order, and
//! compares each result with the workbook's cached value so the audit can
//! spot stale cached values. Anything outside the subset evaluates to
//! `Eval::Unsupported`, never to a wrong number.

use crate::formula::{BinOp, Expr, RECALC_FUNCTIONS, UnOp};
use crate::util::a1_ref;
use crate::xlsx::{CellValue, Workbook};
use std::collections::HashMap;

/// A value in the evaluator.
#[derive(Debug, Clone, PartialEq)]
pub enum Val {
    Num(f64),
    Text(String),
    Bool(bool),
    Err(String),
    Empty,
}

impl Val {
    pub fn from_cell(v: &CellValue) -> Val {
        match v {
            CellValue::Empty => Val::Empty,
            CellValue::Number(n) => Val::Num(*n),
            CellValue::Text(s) => Val::Text(s.clone()),
            CellValue::Bool(b) => Val::Bool(*b),
            CellValue::Error(e) => Val::Err(e.clone()),
        }
    }

    pub fn display(&self) -> String {
        match self {
            Val::Num(n) => CellValue::Number(*n).display(),
            // Presentation only: long text is truncated so a huge cached
            // value cannot blow up the report (audit finding H4).
            Val::Text(s) => crate::util::truncate_display(s),
            Val::Bool(b) => {
                if *b {
                    "TRUE".to_string()
                } else {
                    "FALSE".to_string()
                }
            }
            Val::Err(e) => e.clone(),
            Val::Empty => String::new(),
        }
    }

    /// Excel numeric coercion for arithmetic: blank -> 0, TRUE -> 1,
    /// numeric text parses, anything else -> #VALUE!.
    pub fn to_number(&self) -> Result<f64, String> {
        match self {
            Val::Num(n) => Ok(*n),
            Val::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
            Val::Empty => Ok(0.0),
            Val::Text(s) => s.trim().parse::<f64>().map_err(|_| "#VALUE!".to_string()),
            Val::Err(e) => Err(e.clone()),
        }
    }

    pub fn to_bool(&self) -> Result<bool, String> {
        match self {
            Val::Bool(b) => Ok(*b),
            Val::Num(n) => Ok(*n != 0.0),
            Val::Empty => Ok(false),
            Val::Text(s) => {
                if s.eq_ignore_ascii_case("true") {
                    Ok(true)
                } else if s.eq_ignore_ascii_case("false") {
                    Ok(false)
                } else {
                    Err("#VALUE!".to_string())
                }
            }
            Val::Err(e) => Err(e.clone()),
        }
    }

    /// Excel string coercion for `&` and text functions.
    pub fn to_text(&self) -> String {
        match self {
            Val::Num(n) => CellValue::Number(*n).display(),
            Val::Text(s) => s.clone(),
            Val::Bool(b) => {
                if *b {
                    "TRUE".to_string()
                } else {
                    "FALSE".to_string()
                }
            }
            Val::Err(e) => e.clone(),
            Val::Empty => String::new(),
        }
    }

    fn type_rank(&self) -> u8 {
        match self {
            Val::Num(_) => 0,
            Val::Text(_) => 1,
            Val::Bool(_) => 2,
            Val::Empty => 0,
            Val::Err(_) => 3,
        }
    }
}

/// Outcome of evaluating one formula cell.
#[derive(Debug, Clone, PartialEq)]
pub enum Eval {
    /// A value was computed.
    Value(Val),
    /// The formula uses something outside the supported subset.
    Unsupported(String),
    /// The formula (transitively) depends on itself.
    Circular,
}

pub struct Evaluator<'a> {
    wb: &'a Workbook,
    /// Memoised results: (sheet_idx, row, col) -> Eval.
    memo: HashMap<(usize, u32, u32), Eval>,
    /// Cells currently being evaluated (cycle detection).
    stack: Vec<(usize, u32, u32)>,
    /// Defined names currently being resolved (cycle detection). A name
    /// that refers to itself (or a cycle X -> Y -> X) recursed forever
    /// and overflowed the stack (audit finding F2). The cell `stack`
    /// above does not cover names, because a name resolves outside any
    /// one cell.
    name_depth: usize,
    /// Current evaluation recursion depth: one count per `eval` frame
    /// (AST node) on the stack. `eval_cell` checks it before recursing
    /// into the next cell of a dependency chain. Without it a long
    /// chain (A1=A2+1, A2=A3+1, ...) recursed once per cell and
    /// overflowed the stack at ~20,000 cells (audit finding H1).
    /// Counting `eval` frames (not just cell hops) self-balances the
    /// two shapes: a chain of deep formulas consumes more budget per
    /// hop than a chain of trivial ones.
    depth: usize,
}

/// Cap a single evaluated text value (audit finding H4): without it a
/// chain of `&` / CONCAT doubles a string at every step (100 KB of
/// source text became ~2 GB of RSS in 12 doublings). Anything over the
/// cap is reported as unsupported, never stored in the memo.
fn cap_eval_text(e: Eval) -> Eval {
    match e {
        Eval::Value(Val::Text(t)) if t.len() > crate::util::MAX_EVAL_TEXT => {
            Eval::Unsupported(format!(
                "evaluated text over the {}-byte cap",
                crate::util::MAX_EVAL_TEXT
            ))
        }
        other => other,
    }
}

impl<'a> Evaluator<'a> {
    pub fn new(wb: &'a Workbook) -> Self {
        Evaluator {
            wb,
            memo: HashMap::new(),
            stack: Vec::new(),
            name_depth: 0,
            depth: 0,
        }
    }

    /// Evaluate the formula cell at (sheet_idx, row, col).
    pub fn eval_cell(&mut self, sheet_idx: usize, row: u32, col: u32) -> Eval {
        let key = (sheet_idx, row, col);
        if let Some(v) = self.memo.get(&key) {
            return v.clone();
        }
        if self.stack.contains(&key) {
            return Eval::Circular;
        }
        let Some(sheet) = self.wb.sheets.get(sheet_idx) else {
            return Eval::Value(Val::Err("#REF!".to_string()));
        };
        let Some(cell) = sheet.cells.get(&(row, col)) else {
            return Eval::Value(Val::Empty);
        };
        let Some(formula) = &cell.formula else {
            return Eval::Value(Val::from_cell(&cell.value));
        };
        let expr = match crate::formula::parse_formula(formula) {
            Ok(e) => e,
            Err(_) => return Eval::Value(Val::Err("#NAME?".to_string())),
        };
        // Depth guard (audit finding H1): a dependency chain longer
        // than the cap is reported as unsupported, never as a wrong
        // value and never as a crash. Chains of about a thousand cells
        // still evaluate fully.
        if self.depth >= crate::util::MAX_EVAL_DEPTH {
            return Eval::Unsupported(format!(
                "formula dependency chain over the {}-level cap",
                crate::util::MAX_EVAL_DEPTH
            ));
        }
        self.stack.push(key);
        let result = cap_eval_text(self.eval(&expr, sheet_idx));
        self.stack.pop();
        // Only memoise completed evaluations, not cycles in progress.
        self.memo.insert(key, result.clone());
        result
    }

    fn sheet_index(&self, name: &str) -> Option<usize> {
        // Sheet names are matched case-insensitively, like Excel.
        self.wb
            .sheets
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(name))
    }

    fn cell_value(&mut self, sheet_idx: usize, row: u32, col: u32) -> Eval {
        let Some(sheet) = self.wb.sheets.get(sheet_idx) else {
            return Eval::Value(Val::Err("#REF!".to_string()));
        };
        match sheet.cells.get(&(row, col)) {
            None => Eval::Value(Val::Empty),
            Some(cell) if cell.formula.is_some() => self.eval_cell(sheet_idx, row, col),
            Some(cell) => Eval::Value(Val::from_cell(&cell.value)),
        }
    }

    /// Expand a range to the values of the cells that exist inside it
    /// (cells outside the used range are blank and contribute nothing).
    /// Caps at MAX_RANGE_EXPANSION cells; beyond that the range is
    /// reported as unsupported rather than evaluated wrongly.
    fn range_values(
        &mut self,
        sheet_idx: usize,
        start: (u32, u32),
        end: (u32, u32),
    ) -> Result<Vec<Val>, Eval> {
        let Some(sheet) = self.wb.sheets.get(sheet_idx) else {
            return Err(Eval::Value(Val::Err("#REF!".to_string())));
        };
        let count = (end.0 - start.0 + 1) as usize * (end.1 - start.1 + 1) as usize;
        if count > crate::util::MAX_RANGE_EXPANSION {
            return Err(Eval::Unsupported(format!(
                "range {}:{} has {count} cells, over the {} cap",
                a1_ref(start.0, start.1),
                a1_ref(end.0, end.1),
                crate::util::MAX_RANGE_EXPANSION
            )));
        }
        let mut vals = Vec::new();
        // Row-major keys: scan one row at a time, or a lexicographic
        // tuple range would also pick up other columns' cells that sort
        // between the two corners.
        for r in start.0..=end.0 {
            for ((rr, cc), _) in sheet.cells.range((r, start.1)..=(r, end.1)) {
                match self.cell_value(sheet_idx, *rr, *cc) {
                    Eval::Value(v) => vals.push(v),
                    Eval::Unsupported(u) => return Err(Eval::Unsupported(u)),
                    Eval::Circular => return Err(Eval::Circular),
                }
            }
        }
        Ok(vals)
    }

    /// Evaluate one AST node. The depth counter bounds the total
    /// recursion (AST nodes + cell-chain hops) so no shape of formula
    /// can overflow the stack (audit finding H1). Past the cap the
    /// node evaluates to Unsupported.
    pub fn eval(&mut self, expr: &Expr, sheet_idx: usize) -> Eval {
        if self.depth >= crate::util::MAX_EVAL_DEPTH {
            return Eval::Unsupported(format!(
                "evaluation depth over the {}-level cap",
                crate::util::MAX_EVAL_DEPTH
            ));
        }
        self.depth += 1;
        let r = self.eval_inner(expr, sheet_idx);
        self.depth -= 1;
        r
    }

    fn eval_inner(&mut self, expr: &Expr, sheet_idx: usize) -> Eval {
        match expr {
            Expr::Num(n) => Eval::Value(Val::Num(*n)),
            Expr::Str(s) => Eval::Value(Val::Text(s.clone())),
            Expr::Bool(b) => Eval::Value(Val::Bool(*b)),
            Expr::Err(e) => Eval::Value(Val::Err(e.clone())),
            Expr::Unsupported(u) => Eval::Unsupported(format!("unsupported construct: {u}")),
            Expr::Name(name) => self.eval_name(name, sheet_idx),
            Expr::Cell {
                sheet, col, row, ..
            } => {
                let idx = match sheet {
                    Some(s) => match self.sheet_index(s) {
                        Some(i) => i,
                        None => return Eval::Value(Val::Err("#REF!".to_string())),
                    },
                    None => sheet_idx,
                };
                self.cell_value(idx, *row, *col)
            }
            Expr::Range { sheet, start, end } => {
                // A bare range in scalar position is #VALUE! in Excel.
                let _ = (sheet, start, end);
                Eval::Value(Val::Err("#VALUE!".to_string()))
            }
            Expr::SheetRange { .. } | Expr::External { .. } | Expr::ExternalRange { .. } => {
                Eval::Unsupported("3-D / external references are not evaluated".to_string())
            }
            Expr::Percent(e) => match self.eval(e, sheet_idx) {
                Eval::Value(v) => match v.to_number() {
                    Ok(n) => Eval::Value(Val::Num(n / 100.0)),
                    Err(err) => Eval::Value(Val::Err(err)),
                },
                other => other,
            },
            Expr::Unary { op, e } => match self.eval(e, sheet_idx) {
                Eval::Value(v) => match v.to_number() {
                    Ok(n) => Eval::Value(Val::Num(match op {
                        UnOp::Neg => -n,
                        UnOp::Pos => n,
                    })),
                    Err(err) => Eval::Value(Val::Err(err)),
                },
                other => other,
            },
            Expr::Bin { op, l, r } => self.eval_bin(*op, l, r, sheet_idx),
            Expr::Func { name, args } => self.eval_func(name, args, sheet_idx),
        }
    }

    fn eval_name(&mut self, name: &str, sheet_idx: usize) -> Eval {
        let upper = name.to_ascii_uppercase();
        if upper == "TRUE" {
            return Eval::Value(Val::Bool(true));
        }
        if upper == "FALSE" {
            return Eval::Value(Val::Bool(false));
        }
        if upper == "PI" {
            return Eval::Value(Val::Num(std::f64::consts::PI));
        }
        // Defined name: resolve to a range or a constant expression.
        let Some(dn) = self
            .wb
            .defined_names
            .iter()
            .find(|d| d.name.eq_ignore_ascii_case(name))
        else {
            return Eval::Value(Val::Err("#NAME?".to_string()));
        };
        // Cycle guard (audit finding F2): a name that resolves — directly
        // or through a cell — back to itself recursed forever and
        // overflowed the stack. 16 chained resolutions is far above any
        // legitimate chain of names.
        if self.name_depth >= 16 {
            return Eval::Unsupported(format!("defined-name reference cycle at '{name}'"));
        }
        self.name_depth += 1;
        let r = self.eval_name_resolve(dn, name, sheet_idx);
        self.name_depth -= 1;
        r
    }

    fn eval_name_resolve(
        &mut self,
        dn: &crate::xlsx::DefinedName,
        name: &str,
        sheet_idx: usize,
    ) -> Eval {
        let refers = dn
            .refers_to
            .trim()
            .strip_prefix('=')
            .unwrap_or(dn.refers_to.trim());
        // A plain reference like Sheet1!$A$1 (possibly with a sheet).
        if let Some((sheet_name, a1)) = refers.split_once('!') {
            if let Some((row, col)) = crate::util::parse_a1(a1.trim_matches('$')) {
                let idx = self.sheet_index(sheet_name.trim_matches('\''));
                return match idx {
                    Some(i) => self.cell_value(i, row, col),
                    None => Eval::Value(Val::Err("#REF!".to_string())),
                };
            }
        }
        if let Some((row, col)) = crate::util::parse_a1(refers.trim_matches('$')) {
            return self.cell_value(sheet_idx, row, col);
        }
        // Otherwise the name is a constant expression — evaluate it.
        match crate::formula::parse_formula(refers) {
            Ok(e) => self.eval(&e, sheet_idx),
            Err(_) => Eval::Unsupported(format!("defined name '{name}' is not evaluable")),
        }
    }

    fn eval_bin(&mut self, op: BinOp, l: &Expr, r: &Expr, sheet_idx: usize) -> Eval {
        // Short-circuit comparisons of errors: Excel propagates them.
        let lv = match self.eval(l, sheet_idx) {
            Eval::Value(v) => v,
            other => return other,
        };
        let rv = match self.eval(r, sheet_idx) {
            Eval::Value(v) => v,
            other => return other,
        };
        if let Val::Err(e) = &lv {
            return Eval::Value(Val::Err(e.clone()));
        }
        if let Val::Err(e) = &rv {
            return Eval::Value(Val::Err(e.clone()));
        }
        match op {
            BinOp::Add | BinOp::Sub | BinOp::Mul | BinOp::Div | BinOp::Pow => {
                let a = match lv.to_number() {
                    Ok(n) => n,
                    Err(e) => return Eval::Value(Val::Err(e)),
                };
                let b = match rv.to_number() {
                    Ok(n) => n,
                    Err(e) => return Eval::Value(Val::Err(e)),
                };
                let v = match op {
                    BinOp::Add => a + b,
                    BinOp::Sub => a - b,
                    BinOp::Mul => a * b,
                    BinOp::Div => {
                        if b == 0.0 {
                            return Eval::Value(Val::Err("#DIV/0!".to_string()));
                        }
                        a / b
                    }
                    BinOp::Pow => a.powf(b),
                    _ => unreachable!(),
                };
                if !v.is_finite() {
                    return Eval::Value(Val::Err("#NUM!".to_string()));
                }
                Eval::Value(Val::Num(v))
            }
            BinOp::Concat => {
                // Length check BEFORE building the string (audit finding
                // H4): `A1&A1` doubles the text, so a 12-cell chain
                // turned 100 KB into ~2 GB. Refuse to build past the cap.
                let a = lv.to_text();
                let b = rv.to_text();
                if a.len() + b.len() > crate::util::MAX_EVAL_TEXT {
                    return Eval::Unsupported(format!(
                        "concatenated text over the {}-byte cap",
                        crate::util::MAX_EVAL_TEXT
                    ));
                }
                Eval::Value(Val::Text(format!("{a}{b}")))
            }
            BinOp::Eq | BinOp::Ne | BinOp::Lt | BinOp::Le | BinOp::Gt | BinOp::Ge => {
                Eval::Value(Val::Bool(compare_values(&lv, &rv, op)))
            }
        }
    }

    fn eval_func(&mut self, name: &str, args: &[Expr], sheet_idx: usize) -> Eval {
        if !RECALC_FUNCTIONS.contains(&name) {
            return Eval::Unsupported(format!("function {name} is outside the recalc subset"));
        }
        match name {
            "TRUE" => Eval::Value(Val::Bool(true)),
            "FALSE" => Eval::Value(Val::Bool(false)),
            "PI" => Eval::Value(Val::Num(std::f64::consts::PI)),
            "IF" => {
                if args.len() != 3 {
                    return Eval::Value(Val::Err("#VALUE!".to_string()));
                }
                match self.eval(&args[0], sheet_idx) {
                    Eval::Value(v) => match v.to_bool() {
                        Ok(true) => self.eval(&args[1], sheet_idx),
                        Ok(false) => self.eval(&args[2], sheet_idx),
                        Err(e) => Eval::Value(Val::Err(e)),
                    },
                    other => other,
                }
            }
            "IFERROR" => {
                if args.len() != 2 {
                    return Eval::Value(Val::Err("#VALUE!".to_string()));
                }
                match self.eval(&args[0], sheet_idx) {
                    Eval::Value(Val::Err(_)) => self.eval(&args[1], sheet_idx),
                    other => other,
                }
            }
            "SUM" | "AVERAGE" | "MIN" | "MAX" | "COUNT" | "COUNTA" => {
                self.eval_aggregate(name, args, sheet_idx)
            }
            "ABS" | "INT" | "SQRT" | "EXP" | "LN" | "LOG10" | "SIN" | "COS" | "TAN" | "LEN"
            | "UPPER" | "LOWER" | "TRIM" | "VALUE" => self.eval_unary_func(name, args, sheet_idx),
            "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "MOD" | "POWER" | "LOG" | "LEFT" | "RIGHT"
            | "MID" => self.eval_binary_func(name, args, sheet_idx),
            "AND" | "OR" => self.eval_logic(name, args, sheet_idx),
            "NOT" => {
                if args.len() != 1 {
                    return Eval::Value(Val::Err("#VALUE!".to_string()));
                }
                match self.eval(&args[0], sheet_idx) {
                    Eval::Value(v) => match v.to_bool() {
                        Ok(b) => Eval::Value(Val::Bool(!b)),
                        Err(e) => Eval::Value(Val::Err(e)),
                    },
                    other => other,
                }
            }
            "CONCAT" | "CONCATENATE" => {
                let mut out = String::new();
                for a in args {
                    match self.eval(a, sheet_idx) {
                        Eval::Value(v) => {
                            // Same cap as `&` (audit finding H4): check
                            // the running total before appending.
                            let t = v.to_text();
                            if out.len() + t.len() > crate::util::MAX_EVAL_TEXT {
                                return Eval::Unsupported(format!(
                                    "concatenated text over the {}-byte cap",
                                    crate::util::MAX_EVAL_TEXT
                                ));
                            }
                            out.push_str(&t);
                        }
                        other => return other,
                    }
                }
                Eval::Value(Val::Text(out))
            }
            "TEXT" => {
                if args.len() != 2 {
                    return Eval::Value(Val::Err("#VALUE!".to_string()));
                }
                let v = match self.eval(&args[0], sheet_idx) {
                    Eval::Value(v) => v,
                    other => return other,
                };
                let fmt = match self.eval(&args[1], sheet_idx) {
                    Eval::Value(v) => v.to_text(),
                    other => return other,
                };
                match format_text(&v, &fmt) {
                    Some(s) => Eval::Value(Val::Text(s)),
                    None => Eval::Unsupported(format!("TEXT format '{fmt}' is not supported")),
                }
            }
            "ISBLANK" | "ISNUMBER" | "ISTEXT" | "ISERROR" | "ISNA" => {
                if args.len() != 1 {
                    return Eval::Value(Val::Err("#VALUE!".to_string()));
                }
                match self.eval(&args[0], sheet_idx) {
                    Eval::Value(v) => Eval::Value(Val::Bool(match name {
                        "ISBLANK" => matches!(v, Val::Empty),
                        "ISNUMBER" => matches!(v, Val::Num(_)),
                        "ISTEXT" => matches!(v, Val::Text(_)),
                        "ISERROR" => matches!(v, Val::Err(_)),
                        "ISNA" => matches!(v, Val::Err(ref e) if e == "#N/A"),
                        _ => unreachable!(),
                    })),
                    other => other,
                }
            }
            _ => Eval::Unsupported(format!("function {name} is outside the recalc subset")),
        }
    }

    /// Aggregate functions take ranges and/or scalars.
    fn eval_aggregate(&mut self, name: &str, args: &[Expr], sheet_idx: usize) -> Eval {
        let mut nums: Vec<f64> = Vec::new();
        let mut count_all = 0usize;
        for a in args {
            match a {
                Expr::Range { sheet, start, end } => {
                    let idx = match sheet {
                        Some(s) => match self.sheet_index(s) {
                            Some(i) => i,
                            None => return Eval::Value(Val::Err("#REF!".to_string())),
                        },
                        None => sheet_idx,
                    };
                    match self.range_values(idx, *start, *end) {
                        Ok(vals) => {
                            for v in vals {
                                match v {
                                    Val::Err(e) => {
                                        return Eval::Value(Val::Err(e));
                                    }
                                    Val::Num(n) => {
                                        nums.push(n);
                                        count_all += 1;
                                    }
                                    Val::Text(_) | Val::Bool(_) => {
                                        count_all += 1;
                                    }
                                    Val::Empty => {}
                                }
                            }
                        }
                        Err(e) => return e,
                    }
                }
                _ => match self.eval(a, sheet_idx) {
                    Eval::Value(v) => match v {
                        Val::Err(e) => return Eval::Value(Val::Err(e)),
                        Val::Num(n) => {
                            nums.push(n);
                            count_all += 1;
                        }
                        Val::Text(_) | Val::Bool(_) => {
                            count_all += 1;
                        }
                        Val::Empty => {}
                    },
                    other => return other,
                },
            }
        }
        match name {
            "SUM" => Eval::Value(Val::Num(nums.iter().sum())),
            "COUNT" => Eval::Value(Val::Num(nums.len() as f64)),
            "COUNTA" => Eval::Value(Val::Num(count_all as f64)),
            "AVERAGE" => {
                if nums.is_empty() {
                    Eval::Value(Val::Err("#DIV/0!".to_string()))
                } else {
                    Eval::Value(Val::Num(nums.iter().sum::<f64>() / nums.len() as f64))
                }
            }
            "MIN" => nums
                .iter()
                .cloned()
                .reduce(f64::min)
                .map(Val::Num)
                .map(Eval::Value)
                .unwrap_or(Eval::Value(Val::Num(0.0))),
            "MAX" => nums
                .iter()
                .cloned()
                .reduce(f64::max)
                .map(Val::Num)
                .map(Eval::Value)
                .unwrap_or(Eval::Value(Val::Num(0.0))),
            _ => unreachable!(),
        }
    }

    fn eval_unary_func(&mut self, name: &str, args: &[Expr], sheet_idx: usize) -> Eval {
        if args.len() != 1 {
            return Eval::Value(Val::Err("#VALUE!".to_string()));
        }
        let v = match self.eval(&args[0], sheet_idx) {
            Eval::Value(v) => v,
            other => return other,
        };
        match name {
            "ABS" | "INT" | "SQRT" | "EXP" | "LN" | "LOG10" | "SIN" | "COS" | "TAN" => {
                let n = match v.to_number() {
                    Ok(n) => n,
                    Err(e) => return Eval::Value(Val::Err(e)),
                };
                let r = match name {
                    "ABS" => n.abs(),
                    "INT" => n.floor(),
                    "SQRT" => {
                        if n < 0.0 {
                            return Eval::Value(Val::Err("#NUM!".to_string()));
                        }
                        n.sqrt()
                    }
                    "EXP" => n.exp(),
                    "LN" => {
                        if n <= 0.0 {
                            return Eval::Value(Val::Err("#NUM!".to_string()));
                        }
                        n.ln()
                    }
                    "LOG10" => {
                        if n <= 0.0 {
                            return Eval::Value(Val::Err("#NUM!".to_string()));
                        }
                        n.log10()
                    }
                    "SIN" => n.sin(),
                    "COS" => n.cos(),
                    "TAN" => n.tan(),
                    _ => unreachable!(),
                };
                if !r.is_finite() {
                    return Eval::Value(Val::Err("#NUM!".to_string()));
                }
                Eval::Value(Val::Num(r))
            }
            "LEN" => Eval::Value(Val::Num(v.to_text().chars().count() as f64)),
            "UPPER" => Eval::Value(Val::Text(v.to_text().to_uppercase())),
            "LOWER" => Eval::Value(Val::Text(v.to_text().to_lowercase())),
            "TRIM" => Eval::Value(Val::Text(
                v.to_text().split_whitespace().collect::<Vec<_>>().join(" "),
            )),
            "VALUE" => match v.to_text().trim().parse::<f64>() {
                Ok(n) => Eval::Value(Val::Num(n)),
                Err(_) => Eval::Value(Val::Err("#VALUE!".to_string())),
            },
            _ => unreachable!(),
        }
    }

    fn eval_binary_func(&mut self, name: &str, args: &[Expr], sheet_idx: usize) -> Eval {
        // Excel permits omitted base (LOG) or character count (LEFT/RIGHT).
        // Distinguish omission from an explicit zero or an invalid argument.
        let valid_arity = match name {
            "LOG" | "LEFT" | "RIGHT" => (1..=2).contains(&args.len()),
            "MID" => args.len() == 3,
            _ => args.len() == 2,
        };
        if !valid_arity {
            return Eval::Value(Val::Err("#VALUE!".to_string()));
        }
        let default_arg = Expr::Num(if name == "LOG" { 10.0 } else { 1.0 });
        let second = args.get(1).unwrap_or(&default_arg);
        let first = match self.eval(&args[0], sheet_idx) {
            Eval::Value(Val::Err(e)) => return Eval::Value(Val::Err(e)),
            Eval::Value(v) => v,
            other => return other,
        };
        match name {
            "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "MOD" | "POWER" | "LOG" => {
                let a = match first.to_number() {
                    Ok(n) => n,
                    Err(e) => return Eval::Value(Val::Err(e)),
                };
                let b = match self.eval(second, sheet_idx) {
                    Eval::Value(v) => match v.to_number() {
                        Ok(n) => n,
                        Err(e) => return Eval::Value(Val::Err(e)),
                    },
                    other => return other,
                };
                let r = match name {
                    "ROUND" | "ROUNDUP" | "ROUNDDOWN" => {
                        let Some(n) = decimal_round(a, b as i32, name) else {
                            return Eval::Value(Val::Err("#NUM!".to_string()));
                        };
                        n
                    }
                    "MOD" => {
                        if b == 0.0 {
                            return Eval::Value(Val::Err("#DIV/0!".to_string()));
                        }
                        a - b * (a / b).floor()
                    }
                    "POWER" => a.powf(b),
                    "LOG" => {
                        if a <= 0.0 || b <= 0.0 || b == 1.0 {
                            return Eval::Value(Val::Err("#NUM!".to_string()));
                        }
                        a.log(b)
                    }
                    _ => unreachable!(),
                };
                if !r.is_finite() {
                    return Eval::Value(Val::Err("#NUM!".to_string()));
                }
                Eval::Value(Val::Num(r))
            }
            "LEFT" | "RIGHT" => {
                let s = first.to_text();
                let n = match self.eval(second, sheet_idx) {
                    Eval::Value(v) => match v.to_number() {
                        Ok(n) if n >= 0.0 => n as usize,
                        Ok(_) => return Eval::Value(Val::Err("#VALUE!".to_string())),
                        Err(e) => return Eval::Value(Val::Err(e)),
                    },
                    other => return other,
                };
                let chars: Vec<char> = s.chars().collect();
                let out: String = if name == "LEFT" {
                    chars.iter().take(n).collect()
                } else {
                    chars
                        .iter()
                        .rev()
                        .take(n)
                        .collect::<Vec<_>>()
                        .iter()
                        .rev()
                        .cloned()
                        .collect()
                };
                Eval::Value(Val::Text(out))
            }
            "MID" => {
                let s = first.to_text();
                let start = match self.eval(second, sheet_idx) {
                    Eval::Value(v) => match v.to_number() {
                        Ok(n) if n >= 1.0 => n as usize,
                        Ok(_) => return Eval::Value(Val::Err("#VALUE!".to_string())),
                        Err(e) => return Eval::Value(Val::Err(e)),
                    },
                    other => return other,
                };
                let len = match self.eval(&args[2], sheet_idx) {
                    Eval::Value(v) => match v.to_number() {
                        Ok(n) if n >= 0.0 => n as usize,
                        Ok(_) => return Eval::Value(Val::Err("#VALUE!".to_string())),
                        Err(e) => return Eval::Value(Val::Err(e)),
                    },
                    other => return other,
                };
                let chars: Vec<char> = s.chars().collect();
                let out: String = chars
                    .iter()
                    .skip(start.saturating_sub(1))
                    .take(len)
                    .collect();
                Eval::Value(Val::Text(out))
            }
            _ => unreachable!(),
        }
    }

    fn eval_logic(&mut self, name: &str, args: &[Expr], sheet_idx: usize) -> Eval {
        if args.is_empty() {
            return Eval::Value(Val::Err("#VALUE!".to_string()));
        }
        let mut acc = name == "AND";
        for a in args {
            match self.eval(a, sheet_idx) {
                Eval::Value(v) => match v.to_bool() {
                    Ok(b) => {
                        acc = if name == "AND" { acc && b } else { acc || b };
                    }
                    Err(e) => return Eval::Value(Val::Err(e)),
                },
                other => return other,
            }
        }
        Eval::Value(Val::Bool(acc))
    }
}

/// Excel comparison semantics: numbers < text < booleans; numbers compare
/// numerically, text case-insensitively, booleans FALSE < TRUE.
fn compare_values(l: &Val, r: &Val, op: BinOp) -> bool {
    if let (Val::Err(_), _) | (_, Val::Err(_)) = (l, r) {
        return false; // errors are propagated before this is reached
    }
    let ord = if l.type_rank() != r.type_rank() {
        l.type_rank().cmp(&r.type_rank())
    } else {
        match (l, r) {
            (Val::Num(a), Val::Num(b)) => a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal),
            (Val::Text(a), Val::Text(b)) => a.to_lowercase().cmp(&b.to_lowercase()),
            (Val::Bool(a), Val::Bool(b)) => a.cmp(b),
            (Val::Empty, Val::Empty) => std::cmp::Ordering::Equal,
            (Val::Empty, Val::Num(b)) => 0f64.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal),
            (Val::Num(a), Val::Empty) => a.partial_cmp(&0.0).unwrap_or(std::cmp::Ordering::Equal),
            _ => std::cmp::Ordering::Equal,
        }
    };
    match op {
        BinOp::Eq => ord == std::cmp::Ordering::Equal,
        BinOp::Ne => ord != std::cmp::Ordering::Equal,
        BinOp::Lt => ord == std::cmp::Ordering::Less,
        BinOp::Le => ord != std::cmp::Ordering::Greater,
        BinOp::Gt => ord == std::cmp::Ordering::Greater,
        BinOp::Ge => ord != std::cmp::Ordering::Less,
        _ => false,
    }
}

/// Minimal TEXT() formatting: "0", "0.0", "0.00", "#,##0", "#,##0.00",
/// "0%", "0.0%", "0.00%". Anything else returns None (unsupported).
fn format_text(v: &Val, fmt: &str) -> Option<String> {
    let n = match v {
        Val::Num(n) => *n,
        Val::Text(s) => return Some(s.clone()),
        Val::Bool(b) => return Some(if *b { "TRUE".into() } else { "FALSE".into() }),
        Val::Empty => return Some(String::new()),
        Val::Err(e) => return Some(e.clone()),
    };
    let (fmt, pct) = match fmt.strip_suffix('%') {
        Some(f) => (f, true),
        None => (fmt, false),
    };
    let n = if pct { n * 100.0 } else { n };
    let out = match fmt {
        "0" => format!("{}", n.round() as i64),
        "0.0" => format!("{n:.1}"),
        "0.00" => format!("{n:.2}"),
        "#,##0" => format_grouped(n.round() as i64),
        "#,##0.00" => {
            let int = n.trunc() as i64;
            let frac = (n.fract().abs() * 100.0).round() as i64;
            format!("{}.{:02}", format_grouped(int), frac)
        }
        _ => return None,
    };
    Some(if pct { format!("{out}%") } else { out })
}

fn format_grouped(mut n: i64) -> String {
    let neg = n < 0;
    if neg {
        n = -n;
    }
    let s = n.to_string();
    let mut out = String::new();
    for (i, c) in s.chars().enumerate() {
        if i > 0 && (s.len() - i) % 3 == 0 {
            out.push(',');
        }
        out.push(c);
    }
    if neg { format!("-{out}") } else { out }
}

/// Compare a recalculated value with the cached value Excel stored.
/// Returns true when they agree (numbers within `tolerance`, relative).
pub fn values_agree(cached: &CellValue, recalculated: &Val, tolerance: f64) -> bool {
    match (cached, recalculated) {
        (CellValue::Empty, Val::Empty) => true,
        (CellValue::Empty, Val::Num(n)) => n.abs() <= tolerance,
        (CellValue::Number(a), Val::Num(b)) => {
            let diff = (a - b).abs();
            let scale = a.abs().max(b.abs()).max(1.0);
            diff <= tolerance * scale
        }
        (CellValue::Text(a), Val::Text(b)) => a == b,
        (CellValue::Bool(a), Val::Bool(b)) => a == b,
        (CellValue::Error(a), Val::Err(b)) => a == b,
        (CellValue::Error(_), _) => false,
        (_, Val::Err(_)) => false,
        _ => false,
    }
}

// ---------------------------------------------------------------------------
// Recalc report (shared by the CLI `recalc` command and the MCP tool)
// ---------------------------------------------------------------------------

use serde::Serialize;

/// One formula cell's recalculation outcome.
#[derive(Debug, Clone, Serialize)]
pub struct RecalcCell {
    pub sheet: String,
    pub cell: String,
    pub formula: String,
    pub cached: String,
    /// "ok" | "mismatch" | "error" | "unsupported" | "circular"
    pub status: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub recalculated: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub detail: Option<String>,
}

#[derive(Debug, Clone, Serialize, Default)]
pub struct RecalcSummary {
    pub formulas: usize,
    pub ok: usize,
    pub mismatch: usize,
    pub error: usize,
    pub unsupported: usize,
    pub circular: usize,
}

#[derive(Debug, Clone, Serialize)]
pub struct RecalcReport {
    pub file: String,
    pub tolerance: f64,
    pub cells: Vec<RecalcCell>,
    pub summary: RecalcSummary,
}

/// Evaluate every formula cell in the workbook with the limited engine and
/// compare against the cached values.
pub fn run_recalc(wb: &Workbook, file_label: &str, tolerance: f64) -> RecalcReport {
    let mut cells = Vec::new();
    let mut summary = RecalcSummary::default();
    let mut ev = Evaluator::new(wb);
    for (si, sheet) in wb.sheets.iter().enumerate() {
        for ((row, col), cell) in sheet.formula_cells() {
            let Some(formula) = &cell.formula else {
                continue;
            };
            summary.formulas += 1;
            let cell_ref = crate::util::a1_ref(row, col);
            let (status, recalculated, detail) = match ev.eval_cell(si, row, col) {
                Eval::Value(v) => {
                    if values_agree(&cell.value, &v, tolerance) {
                        summary.ok += 1;
                        ("ok".to_string(), Some(v.display()), None)
                    } else if matches!(v, Val::Err(_)) {
                        summary.error += 1;
                        (
                            "error".to_string(),
                            Some(v.display()),
                            Some("formula recalculates to an error".to_string()),
                        )
                    } else {
                        summary.mismatch += 1;
                        (
                            "mismatch".to_string(),
                            Some(v.display()),
                            Some("cached value differs from recalculation".to_string()),
                        )
                    }
                }
                Eval::Unsupported(u) => {
                    summary.unsupported += 1;
                    ("unsupported".to_string(), None, Some(u))
                }
                Eval::Circular => {
                    summary.circular += 1;
                    (
                        "circular".to_string(),
                        None,
                        Some("formula depends on itself (directly or transitively)".to_string()),
                    )
                }
            };
            cells.push(RecalcCell {
                sheet: sheet.name.clone(),
                cell: cell_ref,
                formula: formula.clone(),
                cached: cell.value.display(),
                status,
                recalculated,
                detail,
            });
        }
    }
    RecalcReport {
        file: file_label.to_string(),
        tolerance,
        cells,
        summary,
    }
}

// Shift the shortest round-trippable base-10 representation, not a
// binary product. For instance 0.14 * 100 can exceed 14 by one ULP.
fn decimal_round(value: f64, digits: i32, mode: &str) -> Option<f64> {
    if !value.is_finite() {
        return None;
    }
    if value == 0.0 {
        return Some(value);
    }
    let decimal = format!("{:e}", value.abs());
    let (mantissa, exp) = decimal.split_once('e')?;
    let coeff = mantissa.replace('.', "");
    let shift = i64::from(digits) + exp.parse::<i64>().ok()? + 1 - coeff.len() as i64;
    if shift >= 0 {
        return Some(value);
    }
    let units = coeff.parse::<u64>().ok()?;
    // Finite f64 shortest coefficients have at most 17 decimal digits.
    let divisor = 10u64.pow((-shift).min(18) as u32);
    let remainder = units % divisor;
    let up = match mode {
        "ROUNDUP" => remainder != 0,
        "ROUNDDOWN" => false,
        "ROUND" => remainder * 2 >= divisor,
        _ => return None,
    };
    let rounded = units / divisor + u64::from(up);
    if rounded == 0 {
        return Some(0.0);
    }
    let answer = format!("{rounded}e{}", -i64::from(digits))
        .parse::<f64>()
        .ok()?;
    answer.is_finite().then_some(answer.copysign(value))
}

#[cfg(test)]
mod tests {
    #[test]
    fn decimal_boundaries_and_extremes() {
        assert_eq!(decimal_round(0.14, 2, "ROUNDUP"), Some(0.14));
        assert_eq!(decimal_round(-0.29, 2, "ROUNDDOWN"), Some(-0.29));
        assert_eq!(decimal_round(-1.005, 2, "ROUND"), Some(-1.01));
        assert_eq!(decimal_round(0.1399999999, 2, "ROUNDDOWN"), Some(0.13));
        assert_eq!(decimal_round(3.14, i32::MAX, "ROUNDUP"), Some(3.14));
        assert_eq!(decimal_round(1.0, i32::MIN, "ROUNDUP"), None);
        assert_eq!(decimal_round(1.0, i32::MIN, "ROUND"), Some(0.0));
    }

    use super::*;
    use crate::xlsx::{Cell, FormulaKind, Sheet, Workbook};
    use std::collections::BTreeMap;

    fn wb_with(cells: &[((u32, u32), Cell)]) -> Workbook {
        let mut map = BTreeMap::new();
        for (k, v) in cells {
            map.insert(*k, v.clone());
        }
        Workbook {
            sheets: vec![Sheet {
                name: "Sheet1".to_string(),
                hidden: false,
                cells: map,
                dimension: None,
                merges: vec![],
                data_validation_count: 0,
            }],
            defined_names: vec![],
            external_links: vec![],
            full_calc_on_load: false,
            calc_mode_manual: false,
            parse_warnings: vec![],
        }
    }

    fn num(n: f64) -> Cell {
        Cell {
            value: CellValue::Number(n),
            formula: None,
            kind: FormulaKind::Normal,
        }
    }
    fn fml(formula: &str, cached: CellValue) -> Cell {
        Cell {
            value: cached,
            formula: Some(formula.to_string()),
            kind: FormulaKind::Normal,
        }
    }

    #[test]
    fn basic_arithmetic_and_functions() {
        let wb = wb_with(&[
            ((1, 1), num(10.0)),
            ((1, 2), num(20.0)),
            ((2, 1), fml("A1+B1", CellValue::Number(30.0))),
            ((2, 2), fml("SUM(A1:B1)", CellValue::Number(30.0))),
            (
                (2, 3),
                fml("IF(A1>5,\"big\",\"small\")", CellValue::Text("big".into())),
            ),
            ((2, 4), fml("A1/0", CellValue::Error("#DIV/0!".into()))),
        ]);
        let mut ev = Evaluator::new(&wb);
        assert_eq!(ev.eval_cell(0, 2, 1), Eval::Value(Val::Num(30.0)));
        assert_eq!(ev.eval_cell(0, 2, 2), Eval::Value(Val::Num(30.0)));
        assert_eq!(
            ev.eval_cell(0, 2, 3),
            Eval::Value(Val::Text("big".to_string()))
        );
        assert_eq!(
            ev.eval_cell(0, 2, 4),
            Eval::Value(Val::Err("#DIV/0!".to_string()))
        );
    }

    #[test]
    fn circular_detection() {
        let wb = wb_with(&[
            ((1, 1), fml("B1+1", CellValue::Number(0.0))),
            ((1, 2), fml("A1+1", CellValue::Number(0.0))),
        ]);
        let mut ev = Evaluator::new(&wb);
        assert_eq!(ev.eval_cell(0, 1, 1), Eval::Circular);
    }

    #[test]
    fn unsupported_function() {
        let wb = wb_with(&[((1, 1), fml("VLOOKUP(1,A1:A2,1)", CellValue::Number(0.0)))]);
        let mut ev = Evaluator::new(&wb);
        assert!(matches!(ev.eval_cell(0, 1, 1), Eval::Unsupported(_)));
    }

    #[test]
    fn defined_name_cycle_is_unsupported_not_a_stack_overflow() {
        // Audit finding F2: a defined name referring to itself (X -> X+1)
        // recursed forever and overflowed the stack.
        let mut wb = wb_with(&[((1, 1), fml("X*2", CellValue::Number(0.0)))]);
        wb.defined_names = vec![crate::xlsx::DefinedName {
            name: "X".to_string(),
            refers_to: "X+1".to_string(),
            scope: None,
        }];
        let mut ev = Evaluator::new(&wb);
        match ev.eval_cell(0, 1, 1) {
            Eval::Unsupported(msg) => assert!(msg.contains("cycle"), "msg: {msg}"),
            other => panic!("expected Unsupported(cycle), got {other:?}"),
        }
        // A two-name cycle (X -> Y+1, Y -> X+1) is the same.
        let mut wb2 = wb_with(&[((1, 1), fml("X*2", CellValue::Number(0.0)))]);
        wb2.defined_names = vec![
            crate::xlsx::DefinedName {
                name: "X".to_string(),
                refers_to: "Y+1".to_string(),
                scope: None,
            },
            crate::xlsx::DefinedName {
                name: "Y".to_string(),
                refers_to: "X+1".to_string(),
                scope: None,
            },
        ];
        let mut ev2 = Evaluator::new(&wb2);
        match ev2.eval_cell(0, 1, 1) {
            Eval::Unsupported(msg) => assert!(msg.contains("cycle"), "msg: {msg}"),
            other => panic!("expected Unsupported(cycle), got {other:?}"),
        }
    }

    #[test]
    fn long_dependency_chain_is_unsupported_not_a_stack_overflow() {
        // The evaluation runs in a thread with an 8 MB stack, matching
        // the CLI's main thread — the test harness's default 2 MB thread
        // is not the deployment condition, and a 20,000-cell chain needs
        // the real stack budget to exercise the cap rather than the
        // thread limit.
        let run = || {
            // Audit finding H1: a 20,000-cell chain (A1=A2+1, A2=A3+1, ...)
            // overflowed the stack and aborted the process in both `recalc`
            // and `audit`. The evaluator now caps the depth and reports the
            // cells past the cap as unsupported.
            let n: u32 = 20_000;
            let mut cells: Vec<((u32, u32), Cell)> = Vec::new();
            for r in 1..=n {
                let formula = if r == n {
                    "1".to_string()
                } else {
                    format!("A{}+1", r + 1)
                };
                cells.push(((r, 1), fml(&formula, CellValue::Number((n - r + 1) as f64))));
            }
            let wb = wb_with(&cells);
            let mut ev = Evaluator::new(&wb);
            // The head of the chain is past the cap: unsupported, not a crash.
            match ev.eval_cell(0, 1, 1) {
                Eval::Unsupported(msg) => assert!(msg.contains("cap"), "msg: {msg}"),
                other => panic!("expected Unsupported(cap), got {other:?}"),
            }
            // The tail of the chain still evaluates exactly.
            assert_eq!(ev.eval_cell(0, n, 1), Eval::Value(Val::Num(1.0)));
            // A short chain (100 cells) evaluates fully, head included.
            let mut short: Vec<((u32, u32), Cell)> = Vec::new();
            for r in 1..=100 {
                let formula = if r == 100 {
                    "1".to_string()
                } else {
                    format!("A{}+1", r + 1)
                };
                short.push((
                    (r, 1),
                    fml(&formula, CellValue::Number((100 - r + 1) as f64)),
                ));
            }
            let wb2 = wb_with(&short);
            let mut ev2 = Evaluator::new(&wb2);
            assert_eq!(ev2.eval_cell(0, 1, 1), Eval::Value(Val::Num(100.0)));
        };
        std::thread::Builder::new()
            .stack_size(8 * 1024 * 1024)
            .spawn(run)
            .unwrap()
            .join()
            .unwrap();
    }

    #[test]
    fn concat_chain_is_capped_not_a_memory_blowup() {
        // Audit finding H4: B2=A1&A1, B3=B2&B2, ... doubled a 100 KB
        // string at every step and reached ~2 GB of RSS in 12 doublings.
        // The first concatenation past the 1 MiB cap is unsupported.
        let mut cells: Vec<((u32, u32), Cell)> = vec![(
            (1, 1),
            Cell {
                value: CellValue::Text("x".repeat(100_000)),
                formula: None,
                kind: FormulaKind::Normal,
            },
        )];
        cells.push(((2, 2), fml("A1&A1", CellValue::Text(String::new()))));
        for r in 3..=13 {
            cells.push((
                (r, 2),
                fml(
                    &format!("B{}&B{}", r - 1, r - 1),
                    CellValue::Text(String::new()),
                ),
            ));
        }
        let wb = wb_with(&cells);
        let mut ev = Evaluator::new(&wb);
        // B2 = 200 KB, B3 = 400 KB, B4 = 800 KB — all under the cap.
        match ev.eval_cell(0, 2, 2) {
            Eval::Value(Val::Text(t)) => assert_eq!(t.len(), 200_000),
            other => panic!("expected B2 = 200 KB text, got {other:?}"),
        }
        match ev.eval_cell(0, 4, 2) {
            Eval::Value(Val::Text(t)) => assert_eq!(t.len(), 800_000),
            other => panic!("expected B4 = 800 KB text, got {other:?}"),
        }
        // B5 would be 1.6 MB — over the 1 MiB cap: unsupported.
        match ev.eval_cell(0, 5, 2) {
            Eval::Unsupported(msg) => assert!(msg.contains("cap"), "msg: {msg}"),
            other => panic!("expected B5 Unsupported(cap), got {other:?}"),
        }
        // And the chain stops there: B6 depends on the capped B5.
        assert!(matches!(ev.eval_cell(0, 6, 2), Eval::Unsupported(_)));
    }
}
