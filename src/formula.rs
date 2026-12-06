//! Excel formula tokenizer + recursive-descent parser + AST.
//!
//! Scope is deliberately the audit subset: cell/range refs (A1, with `$`,
//! sheet prefixes, external `[Book]Sheet!` refs, 3-D refs), defined names,
//! function calls, operators, strings, numbers, booleans and error
//! literals. Constructs outside that subset (array constants, dynamic-array
//! spill operators) parse to `Expr::Unsupported` and are flagged by the
//! audit as info — never a crash, never silently dropped.

use crate::util::{MAX_FORMULA_DEPTH, a1_ref, letters_to_col};

/// A parsed formula.
#[derive(Debug, Clone, PartialEq)]
pub enum Expr {
    Num(f64),
    Str(String),
    Bool(bool),
    /// A literal error value written in the formula, e.g. `#DIV/0!`.
    Err(String),
    Cell {
        sheet: Option<String>,
        col: u32,
        row: u32,
        abs_col: bool,
        abs_row: bool,
    },
    Range {
        sheet: Option<String>,
        start: (u32, u32), // (row, col)
        end: (u32, u32),
    },
    /// A 3-D reference `Sheet1:Sheet3!A1` (or a range over sheets).
    SheetRange {
        first: String,
        last: String,
        start: (u32, u32),
        end: (u32, u32),
    },
    External {
        book: String,
        sheet: Option<String>,
        col: u32,
        row: u32,
    },
    ExternalRange {
        book: String,
        sheet: Option<String>,
        start: (u32, u32),
        end: (u32, u32),
    },
    Name(String),
    Func {
        name: String,
        args: Vec<Expr>,
    },
    Bin {
        op: BinOp,
        l: Box<Expr>,
        r: Box<Expr>,
    },
    Unary {
        op: UnOp,
        e: Box<Expr>,
    },
    Percent(Box<Expr>),
    /// Something the parser understood well enough to name but not to model
    /// (array constants `{1,2;3,4}`, spill `#`, ...).
    Unsupported(String),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinOp {
    Add,
    Sub,
    Mul,
    Div,
    Pow,
    Concat,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum UnOp {
    Neg,
    Pos,
}

/// Volatile functions: Excel recalculates them on every calculation pass.
/// An audit flags them because they make cached values go stale silently
/// and make a model non-deterministic.
pub const VOLATILE_FUNCTIONS: &[&str] = &[
    "NOW",
    "TODAY",
    "RAND",
    "RANDBETWEEN",
    "RANDARRAY",
    "OFFSET",
    "INDIRECT",
    "CELL",
    "INFO",
];

/// Functions the limited recalc engine can evaluate (see recalc.rs).
/// Everything else evaluates to "unsupported" — never an error.
pub const RECALC_FUNCTIONS: &[&str] = &[
    "SUM",
    "AVERAGE",
    "MIN",
    "MAX",
    "COUNT",
    "COUNTA",
    "IF",
    "IFERROR",
    "ABS",
    "ROUND",
    "ROUNDUP",
    "ROUNDDOWN",
    "INT",
    "MOD",
    "AND",
    "OR",
    "NOT",
    "LEN",
    "UPPER",
    "LOWER",
    "TRIM",
    "LEFT",
    "RIGHT",
    "MID",
    "CONCAT",
    "CONCATENATE",
    "SQRT",
    "POWER",
    "EXP",
    "LN",
    "LOG",
    "LOG10",
    "SIN",
    "COS",
    "TAN",
    "VALUE",
    "TEXT",
    "ISBLANK",
    "ISNUMBER",
    "ISTEXT",
    "ISERROR",
    "ISNA",
    "TRUE",
    "FALSE",
    "PI",
];

#[derive(Debug, Clone, PartialEq)]
enum Tok {
    Num(f64),
    Str(String),
    Ident(String),
    /// `[Book.xlsx]` — the bracketed book part of an external reference.
    Book(String),
    Err(String),
    /// A token the tokenizer recognised but the parser does not model
    /// (e.g. a `#` spill operator that is not a known error literal).
    Unsupported(String),
    Op(String),
    LParen,
    RParen,
    Comma,
    Colon,
    Bang,
    Percent,
    LBrace,
    RBrace,
    Semi,
}

fn is_formula_error(text: &str) -> bool {
    matches!(
        text,
        "#DIV/0!" | "#VALUE!" | "#N/A" | "#NAME?" | "#NULL!" | "#NUM!" | "#REF!" | "#GETTING_DATA"
    )
}

fn tokenize(input: &str) -> Result<Vec<Tok>, String> {
    let chars: Vec<char> = input.chars().collect();
    let mut toks = Vec::new();
    let mut i = 0usize;
    while i < chars.len() {
        let c = chars[i];
        if c.is_whitespace() {
            i += 1;
            continue;
        }
        match c {
            '(' => {
                toks.push(Tok::LParen);
                i += 1;
            }
            ')' => {
                toks.push(Tok::RParen);
                i += 1;
            }
            ',' => {
                toks.push(Tok::Comma);
                i += 1;
            }
            ':' => {
                toks.push(Tok::Colon);
                i += 1;
            }
            '!' => {
                toks.push(Tok::Bang);
                i += 1;
            }
            '%' => {
                toks.push(Tok::Percent);
                i += 1;
            }
            '{' => {
                toks.push(Tok::LBrace);
                i += 1;
            }
            '}' => {
                toks.push(Tok::RBrace);
                i += 1;
            }
            ';' => {
                toks.push(Tok::Semi);
                i += 1;
            }
            '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' => {
                let mut op = String::new();
                op.push(c);
                if (c == '<' || c == '>') && i + 1 < chars.len() && chars[i + 1] == '=' {
                    op.push('=');
                    i += 1;
                } else if c == '<' && i + 1 < chars.len() && chars[i + 1] == '>' {
                    op.push('>');
                    i += 1;
                }
                toks.push(Tok::Op(op));
                i += 1;
            }
            '"' => {
                let mut s = String::new();
                i += 1;
                loop {
                    if i >= chars.len() {
                        return Err("unterminated string in formula".to_string());
                    }
                    if chars[i] == '"' {
                        if i + 1 < chars.len() && chars[i + 1] == '"' {
                            s.push('"');
                            i += 2;
                        } else {
                            i += 1;
                            break;
                        }
                    } else {
                        s.push(chars[i]);
                        i += 1;
                    }
                }
                toks.push(Tok::Str(s));
            }
            '\'' => {
                // Quoted sheet name: 'My Sheet'!A1
                let mut s = String::new();
                i += 1;
                loop {
                    if i >= chars.len() {
                        return Err("unterminated quoted sheet name in formula".to_string());
                    }
                    if chars[i] == '\'' {
                        if i + 1 < chars.len() && chars[i + 1] == '\'' {
                            s.push('\'');
                            i += 2;
                        } else {
                            i += 1;
                            break;
                        }
                    } else {
                        s.push(chars[i]);
                        i += 1;
                    }
                }
                toks.push(Tok::Ident(s));
            }
            '[' => {
                let mut s = String::new();
                i += 1;
                loop {
                    if i >= chars.len() {
                        return Err("unterminated [Book] reference in formula".to_string());
                    }
                    if chars[i] == ']' {
                        i += 1;
                        break;
                    }
                    s.push(chars[i]);
                    i += 1;
                }
                toks.push(Tok::Book(s));
            }
            '#' => {
                // Error literal like #DIV/0! or the spill operator #.
                let start = i;
                while i < chars.len()
                    && chars[i] != ' '
                    && chars[i] != ','
                    && chars[i] != ')'
                    && chars[i] != '('
                    && chars[i] != '+'
                    && chars[i] != '-'
                    && chars[i] != '*'
                    && chars[i] != '/'
                    && chars[i] != '^'
                    && chars[i] != '&'
                    && chars[i] != '='
                    && chars[i] != '<'
                    && chars[i] != '>'
                    && chars[i] != ':'
                    && chars[i] != ';'
                {
                    i += 1;
                }
                let text: String = chars[start..i].iter().collect();
                if is_formula_error(&text) {
                    toks.push(Tok::Err(text));
                } else {
                    toks.push(Tok::Unsupported(text));
                }
            }
            _ if c.is_ascii_digit()
                || (c == '.' && i + 1 < chars.len() && chars[i + 1].is_ascii_digit()) =>
            {
                let start = i;
                while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                    i += 1;
                }
                if i < chars.len() && (chars[i] == 'e' || chars[i] == 'E') {
                    let mut j = i + 1;
                    if j < chars.len() && (chars[j] == '+' || chars[j] == '-') {
                        j += 1;
                    }
                    if j < chars.len() && chars[j].is_ascii_digit() {
                        i = j;
                        while i < chars.len() && chars[i].is_ascii_digit() {
                            i += 1;
                        }
                    }
                }
                let text: String = chars[start..i].iter().collect();
                match text.parse::<f64>() {
                    Ok(n) => toks.push(Tok::Num(n)),
                    Err(_) => return Err(format!("bad number '{text}' in formula")),
                }
            }
            _ if c.is_alphabetic() || c == '_' || c == '$' || c == '\\' => {
                let start = i;
                while i < chars.len()
                    && (chars[i].is_alphanumeric()
                        || chars[i] == '_'
                        || chars[i] == '.'
                        || chars[i] == '$'
                        || chars[i] == '\\'
                        || chars[i] == '?')
                {
                    i += 1;
                }
                let text: String = chars[start..i].iter().collect();
                toks.push(Tok::Ident(text));
            }
            _ => return Err(format!("unexpected character '{c}' in formula")),
        }
    }
    Ok(toks)
}

/// Split an identifier like `$C$2`, `C2`, `$C2`, `C$2` into
/// (col, row, abs_col, abs_row). Returns None when it is not a cell ref.
fn split_ref(ident: &str) -> Option<(u32, u32, bool, bool)> {
    let mut rest = ident;
    let abs_col = rest.starts_with('$');
    if abs_col {
        rest = &rest[1..];
    }
    let letter_len = rest.bytes().take_while(|b| b.is_ascii_alphabetic()).count();
    if letter_len == 0 || letter_len > 3 {
        return None;
    }
    let (letters, rest) = rest.split_at(letter_len);
    let abs_row = rest.starts_with('$');
    let rest = rest.strip_prefix('$').unwrap_or(rest);
    if rest.is_empty() || !rest.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let col = letters_to_col(letters)?;
    let row: u32 = rest.parse().ok()?;
    if row == 0 || row > 1_048_576 {
        return None;
    }
    Some((col, row, abs_col, abs_row))
}

struct Parser {
    toks: Vec<Tok>,
    pos: usize,
    /// Current nesting depth (see [`MAX_FORMULA_DEPTH`]).
    depth: usize,
}

impl Parser {
    fn peek(&self) -> Option<&Tok> {
        self.toks.get(self.pos)
    }
    fn next(&mut self) -> Option<Tok> {
        let t = self.toks.get(self.pos).cloned();
        if t.is_some() {
            self.pos += 1;
        }
        t
    }
    fn expect(&mut self, want: &Tok) -> Result<(), String> {
        match self.next() {
            Some(t) if &t == want => Ok(()),
            other => Err(format!("expected {want:?}, found {other:?}")),
        }
    }

    /// Parse a full formula (without the leading `=`).
    fn parse_formula(&mut self) -> Result<Expr, String> {
        let e = self.parse_comparison()?;
        if let Some(t) = self.peek() {
            return Err(format!("trailing tokens after formula: {t:?}"));
        }
        Ok(e)
    }

    fn parse_comparison(&mut self) -> Result<Expr, String> {
        let mut l = self.parse_concat()?;
        // Depth of the tree built so far (audit finding H2): the loop
        // builds a left-deep `Bin` spine one node per iteration, and
        // the paren-nesting counter does not see it — a flat
        // `1+1+1+...` formula used to build a 20,000-deep tree that
        // overflowed the stack in the AST walkers. Bound it here.
        let mut l_depth = expr_depth(&l);
        while let Some(Tok::Op(op)) = self.peek() {
            let binop = match op.as_str() {
                "=" => BinOp::Eq,
                "<>" => BinOp::Ne,
                "<" => BinOp::Lt,
                "<=" => BinOp::Le,
                ">" => BinOp::Gt,
                ">=" => BinOp::Ge,
                _ => break,
            };
            self.next();
            let r = self.parse_concat()?;
            l_depth = l_depth.max(expr_depth(&r)) + 1;
            if l_depth > MAX_FORMULA_DEPTH {
                return Err(depth_err());
            }
            l = Expr::Bin {
                op: binop,
                l: Box::new(l),
                r: Box::new(r),
            };
        }
        Ok(l)
    }

    fn parse_concat(&mut self) -> Result<Expr, String> {
        let mut l = self.parse_additive()?;
        let mut l_depth = expr_depth(&l);
        while matches!(self.peek(), Some(Tok::Op(op)) if op == "&") {
            self.next();
            let r = self.parse_additive()?;
            l_depth = l_depth.max(expr_depth(&r)) + 1;
            if l_depth > MAX_FORMULA_DEPTH {
                return Err(depth_err());
            }
            l = Expr::Bin {
                op: BinOp::Concat,
                l: Box::new(l),
                r: Box::new(r),
            };
        }
        Ok(l)
    }

    fn parse_additive(&mut self) -> Result<Expr, String> {
        let mut l = self.parse_multiplicative()?;
        let mut l_depth = expr_depth(&l);
        loop {
            let binop = match self.peek() {
                Some(Tok::Op(op)) if op == "+" => BinOp::Add,
                Some(Tok::Op(op)) if op == "-" => BinOp::Sub,
                _ => break,
            };
            self.next();
            let r = self.parse_multiplicative()?;
            l_depth = l_depth.max(expr_depth(&r)) + 1;
            if l_depth > MAX_FORMULA_DEPTH {
                return Err(depth_err());
            }
            l = Expr::Bin {
                op: binop,
                l: Box::new(l),
                r: Box::new(r),
            };
        }
        Ok(l)
    }

    fn parse_multiplicative(&mut self) -> Result<Expr, String> {
        let mut l = self.parse_power()?;
        let mut l_depth = expr_depth(&l);
        loop {
            let binop = match self.peek() {
                Some(Tok::Op(op)) if op == "*" => BinOp::Mul,
                Some(Tok::Op(op)) if op == "/" => BinOp::Div,
                _ => break,
            };
            self.next();
            let r = self.parse_power()?;
            l_depth = l_depth.max(expr_depth(&r)) + 1;
            if l_depth > MAX_FORMULA_DEPTH {
                return Err(depth_err());
            }
            l = Expr::Bin {
                op: binop,
                l: Box::new(l),
                r: Box::new(r),
            };
        }
        Ok(l)
    }

    /// `^` is left-associative in Excel (`2^3^2` is 64, not 512), so
    /// this is a loop, not a recursion. The old right-associative
    /// version recursed once per `^` and built a right-deep spine the
    // paren-nesting counter never saw (audit finding H2).
    fn parse_power(&mut self) -> Result<Expr, String> {
        let mut l = self.parse_unary()?;
        let mut l_depth = expr_depth(&l);
        while matches!(self.peek(), Some(Tok::Op(op)) if op == "^") {
            self.next();
            let r = self.parse_unary()?;
            l_depth = l_depth.max(expr_depth(&r)) + 1;
            if l_depth > MAX_FORMULA_DEPTH {
                return Err(depth_err());
            }
            l = Expr::Bin {
                op: BinOp::Pow,
                l: Box::new(l),
                r: Box::new(r),
            };
        }
        Ok(l)
    }

    fn parse_unary(&mut self) -> Result<Expr, String> {
        // Count leading `+` / `-` signs iteratively. The old version
        // recursed once per sign and built an equally deep `Unary`
        // spine the paren-nesting counter never saw (audit finding H2:
        // `-----...1` overflowed the stack in the AST walkers).
        let mut signs: Vec<UnOp> = Vec::new();
        while let Some(Tok::Op(op)) = self.peek() {
            if op == "-" {
                signs.push(UnOp::Neg);
            } else if op == "+" {
                signs.push(UnOp::Pos);
            } else {
                break;
            }
            self.next();
        }
        let mut e = self.parse_postfix()?;
        let mut pct = 0usize;
        while matches!(self.peek(), Some(Tok::Percent)) {
            self.next();
            pct += 1;
        }
        // Depth of the result: inner depth + `%` wraps + unary signs.
        // Check BEFORE building, so a rejected spine is never
        // constructed (and never needs a recursive drop).
        if expr_depth(&e) + pct + signs.len() > MAX_FORMULA_DEPTH {
            return Err(depth_err());
        }
        for _ in 0..pct {
            e = Expr::Percent(Box::new(e));
        }
        // The first sign is outermost: apply innermost-first.
        for op in signs.into_iter().rev() {
            e = Expr::Unary { op, e: Box::new(e) };
        }
        Ok(e)
    }

    fn parse_postfix(&mut self) -> Result<Expr, String> {
        let mut e = self.parse_primary()?;
        // Range: A1:B2 (or Sheet!A1:Sheet!B2 — the second side rarely has a
        // prefix; Excel normalises it to the first sheet).
        if matches!(self.peek(), Some(Tok::Colon)) {
            self.next();
            let end = self.parse_primary()?;
            e = combine_range(e, end)?;
        }
        Ok(e)
    }

    /// Every nesting level of a formula (parens, function arguments,
    /// unary operands) funnels through here, so one counter bounds the
    /// whole parser's recursion. Without it a 3,000-deep formula
    /// overflows the stack and aborts the process (audit finding F1).
    fn parse_primary(&mut self) -> Result<Expr, String> {
        if self.depth >= crate::util::MAX_FORMULA_DEPTH {
            return Err(format!(
                "formula nesting over the {}-level cap",
                crate::util::MAX_FORMULA_DEPTH
            ));
        }
        self.depth += 1;
        let r = self.parse_primary_inner();
        self.depth -= 1;
        r
    }

    fn parse_primary_inner(&mut self) -> Result<Expr, String> {
        match self.next() {
            Some(Tok::Num(n)) => Ok(Expr::Num(n)),
            Some(Tok::Str(s)) => Ok(Expr::Str(s)),
            Some(Tok::Err(e)) => Ok(Expr::Err(e)),
            Some(Tok::Unsupported(u)) => Ok(Expr::Unsupported(u)),
            Some(Tok::LParen) => {
                let e = self.parse_comparison()?;
                self.expect(&Tok::RParen)?;
                Ok(e)
            }
            Some(Tok::LBrace) => {
                // Array constant {1,2;3,4} — understood, not modelled.
                let mut depth = 1;
                while depth > 0 {
                    match self.next() {
                        Some(Tok::LBrace) => depth += 1,
                        Some(Tok::RBrace) => depth -= 1,
                        Some(_) => {}
                        None => return Err("unterminated array constant".to_string()),
                    }
                }
                Ok(Expr::Unsupported("array constant".to_string()))
            }
            Some(Tok::Book(book)) => {
                // [Book.xlsx]Sheet!A1 or [Book.xlsx]!A1 or [Book.xlsx]Sheet!A1:B2
                let mut sheet: Option<String> = None;
                if let Some(Tok::Ident(name)) = self.peek().cloned() {
                    self.next();
                    sheet = Some(name);
                }
                self.expect(&Tok::Bang)?;
                let target = self.parse_primary()?;
                match target {
                    Expr::Cell { col, row, .. } => Ok(Expr::External {
                        book,
                        sheet,
                        col,
                        row,
                    }),
                    Expr::Range { start, end, .. } => Ok(Expr::ExternalRange {
                        book,
                        sheet,
                        start,
                        end,
                    }),
                    _ => Err("expected a cell or range after [Book]Sheet!".to_string()),
                }
            }
            Some(Tok::Ident(name)) => {
                // Function call?
                if matches!(self.peek(), Some(Tok::LParen)) {
                    self.next();
                    let mut args = Vec::new();
                    if matches!(self.peek(), Some(Tok::RParen)) {
                        self.next();
                    } else {
                        loop {
                            args.push(self.parse_comparison()?);
                            match self.next() {
                                Some(Tok::Comma) => continue,
                                Some(Tok::RParen) => break,
                                other => {
                                    return Err(format!(
                                        "expected ',' or ')' in function call, found {other:?}"
                                    ));
                                }
                            }
                        }
                    }
                    let upper = name.to_ascii_uppercase();
                    if upper == "TRUE" && args.is_empty() {
                        return Ok(Expr::Bool(true));
                    }
                    if upper == "FALSE" && args.is_empty() {
                        return Ok(Expr::Bool(false));
                    }
                    return Ok(Expr::Func { name: upper, args });
                }
                // Sheet prefix?  Name!A1 or Sheet1:Sheet3!A1 (3-D ref).
                if matches!(self.peek(), Some(Tok::Bang)) {
                    self.next();
                    let target = self.parse_primary()?;
                    return Ok(match target {
                        Expr::Cell { col, row, .. } => Expr::Cell {
                            sheet: Some(name),
                            col,
                            row,
                            abs_col: false,
                            abs_row: false,
                        },
                        Expr::Range { start, end, .. } => Expr::Range {
                            sheet: Some(name),
                            start,
                            end,
                        },
                        other => other,
                    });
                }
                if matches!(self.peek(), Some(Tok::Colon)) {
                    // Possible 3-D ref: Sheet1:Sheet3!A1
                    let save = self.pos;
                    self.next(); // consume ':'
                    if let Some(Tok::Ident(last)) = self.peek().cloned() {
                        self.next();
                        if matches!(self.peek(), Some(Tok::Bang)) {
                            self.next();
                            let target = self.parse_primary()?;
                            return Ok(match target {
                                Expr::Cell { col, row, .. } => Expr::SheetRange {
                                    first: name,
                                    last,
                                    start: (row, col),
                                    end: (row, col),
                                },
                                Expr::Range { start, end, .. } => Expr::SheetRange {
                                    first: name,
                                    last,
                                    start,
                                    end,
                                },
                                _ => {
                                    return Err(
                                        "expected a cell or range after Sheet1:Sheet3!".to_string()
                                    );
                                }
                            });
                        }
                    }
                    // Not a 3-D ref after all — rewind and treat as a name.
                    self.pos = save;
                }
                // Cell ref or defined name.
                if let Some((col, row, abs_col, abs_row)) = split_ref(&name) {
                    return Ok(Expr::Cell {
                        sheet: None,
                        col,
                        row,
                        abs_col,
                        abs_row,
                    });
                }
                let upper = name.to_ascii_uppercase();
                if upper == "TRUE" {
                    return Ok(Expr::Bool(true));
                }
                if upper == "FALSE" {
                    return Ok(Expr::Bool(false));
                }
                Ok(Expr::Name(name))
            }
            other => Err(format!("unexpected token {other:?} in formula")),
        }
    }
}

/// Combine `A1:B2` (or `Sheet!A1:B2`) into a Range node. Both sides must be
/// cells; anything else is a parse error.
fn combine_range(start: Expr, end: Expr) -> Result<Expr, String> {
    match (start, end) {
        (
            Expr::Cell {
                sheet,
                col: c1,
                row: r1,
                ..
            },
            Expr::Cell {
                col: c2, row: r2, ..
            },
        ) => Ok(Expr::Range {
            sheet,
            start: (r1.min(r2), c1.min(c2)),
            end: (r1.max(r2), c1.max(c2)),
        }),
        (
            Expr::External {
                book,
                sheet,
                col: c1,
                row: r1,
            },
            Expr::External {
                col: c2, row: r2, ..
            },
        ) => Ok(Expr::ExternalRange {
            book,
            sheet,
            start: (r1.min(r2), c1.min(c2)),
            end: (r1.max(r2), c1.max(c2)),
        }),
        _ => Err("range operator ':' needs two cell references".to_string()),
    }
}

/// Parse a formula string (with or without a leading `=`).
pub fn parse_formula(text: &str) -> Result<Expr, String> {
    let text = text.strip_prefix('=').unwrap_or(text);
    if text.trim().is_empty() {
        return Err("empty formula".to_string());
    }
    let toks = tokenize(text)?;
    let mut p = Parser {
        toks,
        pos: 0,
        depth: 0,
    };
    let e = p.parse_formula()?;
    // Safety net (audit finding H2): the parser's incremental depth
    // checks should already bound the AST, but verify iteratively (no
    // recursion) so a missed path can never hand a deep tree to the
    // recursive walkers (write_r1c1, check_references, eval) or to the
    // recursive drop. A rejected tree is freed iteratively too.
    if expr_depth(&e) > MAX_FORMULA_DEPTH {
        drop_expr_deep(e);
        return Err(format!(
            "formula depth over the {MAX_FORMULA_DEPTH}-level cap"
        ));
    }
    Ok(e)
}

/// Depth of an AST (1 for a leaf), computed iteratively with an explicit
/// stack so measuring a deep tree can never overflow the stack.
pub fn expr_depth(expr: &Expr) -> usize {
    let mut max = 0usize;
    let mut stack: Vec<(&Expr, usize)> = vec![(expr, 1)];
    while let Some((e, d)) = stack.pop() {
        if d > max {
            max = d;
        }
        match e {
            Expr::Bin { l, r, .. } => {
                stack.push((l, d + 1));
                stack.push((r, d + 1));
            }
            Expr::Func { args, .. } => {
                for a in args {
                    stack.push((a, d + 1));
                }
            }
            Expr::Unary { e, .. } | Expr::Percent(e) => {
                stack.push((e, d + 1));
            }
            _ => {}
        }
    }
    max
}

/// Drop an AST iteratively (explicit stack) so freeing a deep tree can
/// never overflow the stack the way a recursive `Drop` would.
fn drop_expr_deep(expr: Expr) {
    let mut stack = vec![expr];
    while let Some(e) = stack.pop() {
        match e {
            Expr::Bin { l, r, .. } => {
                stack.push(*l);
                stack.push(*r);
            }
            Expr::Func { args, .. } => {
                for a in args {
                    stack.push(a);
                }
            }
            Expr::Unary { e, .. } | Expr::Percent(e) => {
                stack.push(*e);
            }
            _ => {}
        }
    }
}

/// Error for a formula whose AST depth exceeds [`MAX_FORMULA_DEPTH`].
fn depth_err() -> String {
    format!(
        "formula depth over the {}-level cap",
        crate::util::MAX_FORMULA_DEPTH
    )
}

/// Collect every function name used in an expression (upper-cased).
pub fn function_names(expr: &Expr, out: &mut Vec<String>) {
    match expr {
        Expr::Func { name, args } => {
            out.push(name.clone());
            for a in args {
                function_names(a, out);
            }
        }
        Expr::Bin { l, r, .. } => {
            function_names(l, out);
            function_names(r, out);
        }
        Expr::Unary { e, .. } | Expr::Percent(e) => function_names(e, out),
        _ => {}
    }
}

/// Does the formula use any volatile function?
pub fn uses_volatile(expr: &Expr) -> Vec<String> {
    let mut names = Vec::new();
    function_names(expr, &mut names);
    let mut found: Vec<String> = names
        .into_iter()
        .filter(|n| VOLATILE_FUNCTIONS.contains(&n.as_str()))
        .collect();
    found.sort();
    found.dedup();
    found
}

/// Normalise a formula to its R1C1-relative pattern, as seen from the cell
/// at (row, col): each reference becomes its offset from that cell, so two
/// formulas that are "the same formula copied down a column" normalise to
/// the same string. Used by the inconsistent-formula check.
pub fn normalize_r1c1(expr: &Expr, row: u32, col: u32) -> String {
    let mut out = String::new();
    write_r1c1(expr, row, col, &mut out);
    out
}

fn write_r1c1(expr: &Expr, row: u32, col: u32, out: &mut String) {
    match expr {
        Expr::Num(n) => out.push_str(&format!("N{n}")),
        Expr::Str(s) => out.push_str(&format!("S{}", s.len())),
        Expr::Bool(b) => out.push_str(if *b { "T" } else { "F" }),
        Expr::Err(e) => out.push_str(&format!("E{e}")),
        Expr::Cell {
            sheet,
            col: c,
            row: r,
            abs_col,
            abs_row,
        } => {
            let dr = if *abs_row {
                format!("R{r}")
            } else {
                format!("R[{}]", *r as i64 - row as i64)
            };
            let dc = if *abs_col {
                format!("C{c}")
            } else {
                format!("C[{}]", *c as i64 - col as i64)
            };
            match sheet {
                Some(s) => out.push_str(&format!("{s}!{dr}{dc}")),
                None => out.push_str(&format!("{dr}{dc}")),
            }
        }
        Expr::Range { sheet, start, end } => {
            let s1 = Expr::Cell {
                sheet: sheet.clone(),
                col: start.1,
                row: start.0,
                abs_col: false,
                abs_row: false,
            };
            let s2 = Expr::Cell {
                sheet: None,
                col: end.1,
                row: end.0,
                abs_col: false,
                abs_row: false,
            };
            write_r1c1(&s1, row, col, out);
            out.push(':');
            write_r1c1(&s2, row, col, out);
        }
        Expr::SheetRange {
            first,
            last,
            start,
            end,
        } => {
            out.push_str(&format!(
                "{first}:{last}!{}{}",
                a1_ref(start.0, start.1),
                a1_ref(end.0, end.1)
            ));
        }
        Expr::External {
            book,
            sheet,
            col: c,
            row: r,
        } => {
            out.push_str(&format!("[{book}]"));
            if let Some(s) = sheet {
                out.push_str(&format!("{s}!"));
            }
            out.push_str(&a1_ref(*r, *c));
        }
        Expr::ExternalRange {
            book,
            sheet,
            start,
            end,
        } => {
            out.push_str(&format!("[{book}]"));
            if let Some(s) = sheet {
                out.push_str(&format!("{s}!"));
            }
            out.push_str(&format!(
                "{}:{}",
                a1_ref(start.0, start.1),
                a1_ref(end.0, end.1)
            ));
        }
        Expr::Name(n) => out.push_str(&format!("N({n})")),
        Expr::Func { name, args } => {
            out.push_str(&format!("{name}("));
            for (i, a) in args.iter().enumerate() {
                if i > 0 {
                    out.push(',');
                }
                write_r1c1(a, row, col, out);
            }
            out.push(')');
        }
        Expr::Bin { op, l, r } => {
            out.push('(');
            write_r1c1(l, row, col, out);
            out.push_str(match op {
                BinOp::Add => "+",
                BinOp::Sub => "-",
                BinOp::Mul => "*",
                BinOp::Div => "/",
                BinOp::Pow => "^",
                BinOp::Concat => "&",
                BinOp::Eq => "=",
                BinOp::Ne => "<>",
                BinOp::Lt => "<",
                BinOp::Le => "<=",
                BinOp::Gt => ">",
                BinOp::Ge => ">=",
            });
            write_r1c1(r, row, col, out);
            out.push(')');
        }
        Expr::Unary { op, e } => {
            out.push(match op {
                UnOp::Neg => '-',
                UnOp::Pos => '+',
            });
            write_r1c1(e, row, col, out);
        }
        Expr::Percent(e) => {
            write_r1c1(e, row, col, out);
            out.push('%');
        }
        Expr::Unsupported(u) => out.push_str(&format!("?{u}")),
    }
}

/// Translate a shared master formula to a dependent cell: relative refs
/// shift by (d_row, d_col); absolute parts do not move. Implemented at the
/// token level so no full parse is needed.
pub fn translate_shared_formula(master: &str, d_row: i64, d_col: i64) -> Result<String, String> {
    let toks = tokenize(master.strip_prefix('=').unwrap_or(master))?;
    let mut out = String::new();
    for tok in toks {
        match tok {
            Tok::Ident(name) => {
                if let Some((col, row, abs_col, abs_row)) = split_ref(&name) {
                    let new_row = if abs_row {
                        row as i64
                    } else {
                        row as i64 + d_row
                    };
                    let new_col = if abs_col {
                        col as i64
                    } else {
                        col as i64 + d_col
                    };
                    if new_row < 1 || new_row > 1_048_576 || new_col < 1 || new_col > 16384 {
                        return Err(format!(
                            "shared formula translation moves {name} out of the grid"
                        ));
                    }
                    let mut s = String::new();
                    if abs_col {
                        s.push('$');
                    }
                    s.push_str(&crate::util::col_to_letters(new_col as u32));
                    if abs_row {
                        s.push('$');
                    }
                    s.push_str(&new_row.to_string());
                    out.push_str(&s);
                } else {
                    out.push_str(&name);
                }
            }
            Tok::Num(n) => {
                if n.fract() == 0.0 && n.abs() < 1e15 {
                    out.push_str(&format!("{}", n as i64));
                } else {
                    out.push_str(&n.to_string());
                }
            }
            Tok::Str(s) => {
                out.push('"');
                out.push_str(&s.replace('"', "\"\""));
                out.push('"');
            }
            Tok::Book(b) => out.push_str(&format!("[{b}]")),
            Tok::Err(e) => out.push_str(&e),
            Tok::Unsupported(u) => out.push_str(&u),
            Tok::Op(op) => out.push_str(&op),
            Tok::LParen => out.push('('),
            Tok::RParen => out.push(')'),
            Tok::Comma => out.push(','),
            Tok::Colon => out.push(':'),
            Tok::Bang => out.push('!'),
            Tok::Percent => out.push('%'),
            Tok::LBrace => out.push('{'),
            Tok::RBrace => out.push('}'),
            Tok::Semi => out.push(';'),
        }
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parse_basics() {
        assert!(matches!(parse_formula("=A1+B2*2"), Ok(_)));
        assert!(matches!(parse_formula("SUM(A1:A10)"), Ok(_)));
        assert!(matches!(parse_formula("IF(A1>0,\"yes\",\"no\")"), Ok(_)));
        assert!(matches!(
            parse_formula("'My Sheet'!A1+[Book.xlsx]Data!B2"),
            Ok(_)
        ));
        assert!(matches!(parse_formula("Sheet1:Sheet3!A1"), Ok(_)));
        assert!(matches!(parse_formula("A1%"), Ok(_)));
        assert!(matches!(parse_formula("-A1^2"), Ok(_)));
        assert!(parse_formula("=A1+").is_err());
        assert!(parse_formula("SUM(").is_err());
    }

    #[test]
    fn volatile_detection() {
        let e = parse_formula("=NOW()+A1").unwrap();
        assert_eq!(uses_volatile(&e), vec!["NOW".to_string()]);
        let e2 = parse_formula("=SUM(A1:A3)").unwrap();
        assert!(uses_volatile(&e2).is_empty());
    }

    #[test]
    fn r1c1_normalisation_groups_copied_formulas() {
        let a = parse_formula("=B2*C2").unwrap();
        let b = parse_formula("=B3*C3").unwrap();
        let c = parse_formula("=B4*D4").unwrap();
        assert_eq!(normalize_r1c1(&a, 2, 1), normalize_r1c1(&b, 3, 1));
        assert_ne!(normalize_r1c1(&a, 2, 1), normalize_r1c1(&c, 4, 1));
        // Absolute refs do not move when a formula is copied down: the
        // same formula in row 2 and row 3 normalises identically.
        let d = parse_formula("=$B$2*C2").unwrap();
        let e = parse_formula("=$B$2*C3").unwrap();
        assert_eq!(normalize_r1c1(&d, 2, 1), normalize_r1c1(&e, 3, 1));
        // ...but a different absolute row is a different pattern.
        let f = parse_formula("=$B$3*C2").unwrap();
        assert_ne!(normalize_r1c1(&d, 2, 1), normalize_r1c1(&f, 2, 1));
    }

    #[test]
    fn shared_formula_translation() {
        let t = translate_shared_formula("A1*2+$B$2", 1, 0).unwrap();
        assert_eq!(t, "A2*2+$B$2");
        let t2 = translate_shared_formula("SUM(A1:A3)", 2, 1).unwrap();
        assert_eq!(t2, "SUM(B3:B5)");
    }

    #[test]
    fn deep_nesting_is_rejected_not_a_stack_overflow() {
        // Audit finding F1: 3,000 nested parens overflowed the stack and
        // aborted the process. The parser now errors past the cap.
        let deep = format!("={}1+1{}", "(".repeat(3000), ")".repeat(3000));
        let err = parse_formula(&deep).unwrap_err();
        assert!(err.contains("nesting"), "unexpected error: {err}");
        // A merely deep (but legal) formula still parses.
        let ok = format!("={}1+1{}", "(".repeat(100), ")".repeat(100));
        assert!(parse_formula(&ok).is_ok());
        // Deep function nesting is the same funnel (parse_primary).
        let deep_fn = format!("=IF({}1,2,3{}", "IF(".repeat(300), ")".repeat(300));
        assert!(parse_formula(&deep_fn).is_err());
    }

    #[test]
    fn flat_and_right_deep_spines_are_rejected_not_a_stack_overflow() {
        // Audit finding H2: the paren-nesting cap never saw the
        // left-deep `Bin` spine a flat `1+1+1+...` formula builds (one
        // node per term), nor the right-deep spine of `2^3^4^...`, nor
        // the `Unary` spine of `-----...1`. All three used to overflow
        // the stack in the AST walkers at ~20,000 terms.
        let flat = format!("={}", vec!["1"; 20_000].join("+"));
        let err = parse_formula(&flat).unwrap_err();
        assert!(err.contains("depth"), "unexpected error: {err}");
        // 300 terms is already over the 128-level cap.
        let flat300 = format!("={}", vec!["1"; 300].join("+"));
        assert!(parse_formula(&flat300).is_err());
        // 100 terms is under the cap and still parses.
        let flat100 = format!("={}", vec!["1"; 100].join("+"));
        assert!(parse_formula(&flat100).is_ok());
        // Right-deep power chain (was right-associative recursion).
        let pow = format!("={}", vec!["2"; 300].join("^"));
        assert!(parse_formula(&pow).is_err());
        // Unary-sign chain.
        let unary = format!("={}1", "-".repeat(300));
        assert!(parse_formula(&unary).is_err());
        // Power is left-associative, like Excel: 2^3^2 = 64.
        let e = parse_formula("=2^3^2").unwrap();
        assert_eq!(expr_depth(&e), 3);
        // ...and it evaluates that way (checked in recalc tests).
    }
}
