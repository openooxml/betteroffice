//! logical functions. all take lazy arguments so only the taken branch is
//! evaluated: IF/IFS/SWITCH/IFERROR/IFNA never touch the paths they skip.

use std::borrow::Cow;

use xlsx_model::{CellValue, ErrorValue};

use crate::array::evaluate_array;
use crate::eval::{
    EvalContext, apply_binary, as_area, boolean, cmp_values, err, evaluate, to_bool,
};
use crate::functions::{Func, lookups::one_value};
use crate::parser::{BinaryOp, Expr};

/// IF(condition, then, [else]); omitted else yields FALSE.
pub(crate) fn if_(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return err(ErrorValue::Value);
    }
    match to_bool(&evaluate(&args[0], ctx)) {
        Ok(true) => evaluate(&args[1], ctx),
        Ok(false) => {
            if args.len() == 3 {
                evaluate(&args[2], ctx)
            } else {
                boolean(false)
            }
        }
        Err(e) => err(e),
    }
}

/// IFERROR(value, value_if_error): the fallback replaces any error.
pub(crate) fn iferror(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    let unsupported = ctx.unsupported_checkpoint();
    match evaluate(&args[0], ctx) {
        CellValue::Error { .. } => {
            ctx.handle_unsupported_since(unsupported);
            evaluate(&args[1], ctx)
        }
        v => v,
    }
}

/// IFNA(value, value_if_na): the fallback replaces only #N/A.
pub(crate) fn ifna(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return err(ErrorValue::Value);
    }
    match evaluate(&args[0], ctx) {
        CellValue::Error {
            value: ErrorValue::NA,
        } => evaluate(&args[1], ctx),
        v => v,
    }
}

/// IFS(cond1, val1, cond2, val2, ...): the value for the first true condition;
/// no true condition -> #N/A.
pub(crate) fn ifs(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || !args.len().is_multiple_of(2) {
        return err(ErrorValue::Value);
    }
    for pair in args.chunks(2) {
        match to_bool(&evaluate(&pair[0], ctx)) {
            Ok(true) => return evaluate(&pair[1], ctx),
            Ok(false) => {}
            Err(e) => return err(e),
        }
    }
    err(ErrorValue::NA)
}

/// SWITCH(expr, match1, result1, ..., [default]): the result whose match
/// equals `expr`; a trailing odd argument is the default.
pub(crate) fn switch(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 {
        return err(ErrorValue::Value);
    }
    let subject = evaluate(&args[0], ctx);
    if let CellValue::Error { value } = subject {
        return err(value);
    }
    let rest = &args[1..];
    let mut i = 0;
    while i + 1 < rest.len() {
        let candidate = evaluate(&rest[i], ctx);
        if let CellValue::Error { value } = candidate {
            return err(value);
        }
        if cmp_values(&subject, &candidate) == std::cmp::Ordering::Equal {
            return evaluate(&rest[i + 1], ctx);
        }
        i += 2;
    }
    if rest.len() % 2 == 1 {
        evaluate(&rest[rest.len() - 1], ctx)
    } else {
        err(ErrorValue::NA)
    }
}

pub(crate) fn and(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    fold_bools(args, ctx, true, |a, b| a && b)
}

pub(crate) fn or(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    fold_bools(args, ctx, false, |a, b| a || b)
}

/// XOR: true when an odd number of logical inputs are true.
pub(crate) fn xor(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    fold_bools(args, ctx, false, |a, b| a ^ b)
}

/// TRUE()/FALSE(): the literal spelled as a call.
pub(crate) fn constant(args: &[Expr], value: bool) -> CellValue {
    if args.is_empty() {
        boolean(value)
    } else {
        err(ErrorValue::Value)
    }
}

pub(crate) fn not(args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return err(ErrorValue::Value);
    }
    match to_bool(&evaluate(&args[0], ctx)) {
        Ok(b) => boolean(!b),
        Err(e) => err(e),
    }
}

/// one value compared with a list written in braces, as in `A1={"x","y"}`: the value
/// is calculated once and compared with each of the list. `None` for anything else.
fn compared_with_a_list(arg: &Expr, ctx: &EvalContext<'_>) -> Option<Vec<CellValue>> {
    let Expr::Binary { op, lhs, rhs } = arg else {
        return None;
    };
    let compares = matches!(
        op,
        BinaryOp::Eq | BinaryOp::Ne | BinaryOp::Lt | BinaryOp::Le | BinaryOp::Gt | BinaryOp::Ge
    );
    let values = |list: &Expr| evaluate_array(list, ctx).into_array().into_values();
    match (&**lhs, &**rhs) {
        (value, list @ Expr::ArrayLiteral { .. }) if compares && one_value(value) => {
            let value = evaluate(value, ctx);
            if matches!(value, CellValue::Error { .. }) {
                return Some(vec![value]);
            }
            let answer = |other| apply_binary(*op, &value, &other, ctx);
            Some(values(list).into_iter().map(answer).collect())
        }
        (list @ Expr::ArrayLiteral { .. }, value) if compares && one_value(value) => {
            let mut values = values(list);
            // an error at the left ends the comparison before its right side is read
            if matches!(values[0], CellValue::Error { .. }) {
                values.truncate(1);
                return Some(values);
            }
            let value = evaluate(value, ctx);
            let answer = |other| apply_binary(*op, &other, &value, ctx);
            Some(values.into_iter().map(answer).collect())
        }
        _ => None,
    }
}

/// each text of a list looked for in one cell, as in
/// `ISNUMBER(SEARCH({"north","south"},A1))`. `None` for anything else.
fn found_in_a_cell(arg: &Expr, ctx: &EvalContext<'_>) -> Option<Vec<CellValue>> {
    let Expr::FuncCall {
        func: func @ Some(Func::IsNumber),
        name,
        args,
    } = arg
    else {
        return None;
    };
    let [
        Expr::FuncCall {
            func: search @ Some(Func::Search | Func::Find),
            name: searches,
            args: sought,
        },
    ] = &**args
    else {
        return None;
    };
    let [Expr::ArrayLiteral { values, .. }, cell @ Expr::Ref { .. }] = &**sought else {
        return None;
    };
    let found = |text: &Expr| {
        let search = Expr::FuncCall {
            func: *search,
            name: searches.clone(),
            args: vec![text.clone(), cell.clone()],
        };
        let asked = Expr::FuncCall {
            func: *func,
            name: name.clone(),
            args: vec![search],
        };
        evaluate(&asked, ctx)
    };
    Some(values.iter().map(found).collect())
}

/// fold booleans across arguments and ranges; blanks/text are ignored, errors
/// propagate, and at least one logical value is required.
fn fold_bools(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    init: bool,
    combine: fn(bool, bool) -> bool,
) -> CellValue {
    let mut acc = init;
    let mut seen = false;
    for arg in args {
        let values = match as_area(arg, ctx) {
            Some(area) => match area.values_ref(ctx) {
                Ok(v) => v,
                Err(e) => return err(e),
            },
            None => match compared_with_a_list(arg, ctx).or_else(|| found_in_a_cell(arg, ctx)) {
                Some(answers) => answers.into_iter().map(Cow::Owned).collect(),
                None => vec![Cow::Owned(evaluate(arg, ctx))],
            },
        };
        for v in values {
            match v.as_ref() {
                CellValue::Bool { value } => {
                    acc = combine(acc, *value);
                    seen = true;
                }
                CellValue::Number { value } => {
                    acc = combine(acc, *value != 0.0);
                    seen = true;
                }
                CellValue::Empty | CellValue::Text { .. } => {}
                CellValue::Error { value } => return err(*value),
            }
        }
    }
    if seen {
        boolean(acc)
    } else {
        err(ErrorValue::Value)
    }
}
