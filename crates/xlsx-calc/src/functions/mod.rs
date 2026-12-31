//! builtin function library: `resolve` folds a case-insensitive name to a
//! `Func`; `Func::call` dispatches. builtins receive arguments unevaluated so
//! control-flow can skip branches.

use xlsx_model::{CellValue, ErrorValue};

use crate::eval::{Area, EvalContext, as_area, err, evaluate, num, union_areas};
use crate::parser::Expr;

pub mod cash_flow;
pub mod cell_info;
pub mod criteria;
pub(crate) mod criteria_index;
pub mod database;
pub mod datetime;
pub mod distributions;
pub mod engineering;
pub(crate) mod euro;
pub mod financial;
pub(crate) mod grouping;
pub mod info;
pub mod info_extra;
pub mod logical;
pub mod lookups;
pub mod math;
pub mod math_extra;
pub mod securities;
pub(crate) mod special;
pub mod statistics_extra;
pub mod stats;
pub mod text;
pub mod text_extra;

/// a builtin's interned identity; `call` dispatches on it so evaluation never
/// touches the name.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Func {
    Sum,
    SumIf,
    SumIfs,
    SumProduct,
    Mmult,
    Product,
    Abs,
    Sign,
    Round,
    RoundUp,
    RoundDown,
    Mround,
    Quotient,
    SeriesSum,
    Ceiling,
    Floor,
    Acosh,
    Asinh,
    Atanh,
    Acot,
    Acoth,
    Cot,
    Coth,
    Csc,
    Csch,
    Sec,
    Sech,
    Arabic,
    Roman,
    Base,
    Decimal,
    CeilingMath,
    CeilingPrecise,
    FloorMath,
    FloorPrecise,
    Combina,
    FactDouble,
    Multinomial,
    SqrtPi,
    SumX2My2,
    SumX2Py2,
    SumXMy2,
    Mdeterm,
    PercentOf,
    Days360,
    Int,
    Trunc,
    Mod,
    Power,
    Sqrt,
    Exp,
    Ln,
    Log,
    Log10,
    Pi,
    Tanh,
    Sin,
    Cos,
    Tan,
    Sinh,
    Cosh,
    Asin,
    Acos,
    Atan,
    Atan2,
    Degrees,
    Radians,
    Correl,
    Rsq,
    CovarianceP,
    CovarianceS,
    Slope,
    Intercept,
    Percentile,
    Quartile,
    Randbetween,
    Rand,
    Forecast,
    EuroConvert,
    Gcd,
    Lcm,
    Even,
    Odd,
    Fact,
    Combin,
    Fixed,
    Average,
    Count,
    CountA,
    CountBlank,
    CountIf,
    CountIfs,
    AverageIf,
    AverageIfs,
    MaxIfs,
    MinIfs,
    Min,
    Max,
    Median,
    Mode,
    StdevS,
    StdevP,
    VarS,
    VarP,
    Large,
    Small,
    Rank,
    RankAvg,
    AverageA,
    MaxA,
    MinA,
    StdevA,
    GeoMean,
    HarMean,
    AveDev,
    DevSq,
    Skew,
    Kurt,
    TrimMean,
    SumSq,
    Len,
    Left,
    Right,
    Mid,
    Find,
    Search,
    Substitute,
    Replace,
    Trim,
    Upper,
    Lower,
    Proper,
    Clean,
    Rept,
    Exact,
    T,
    Char,
    Code,
    Value,
    NumberValue,
    Text,
    TextJoin,
    Concat,
    Date,
    Year,
    Month,
    Day,
    Weekday,
    WeekNum,
    IsoWeekNum,
    TextBefore,
    TextAfter,
    Edate,
    Eomonth,
    Today,
    Now,
    Hour,
    Minute,
    Second,
    Time,
    DateDif,
    DateValue,
    Days,
    TimeValue,
    YearFrac,
    WorkdayIntl,
    Convert,
    FormulaText,
    Networkdays,
    NetworkdaysIntl,
    Workday,
    If,
    IfError,
    IfNa,
    Ifs,
    Switch,
    And,
    Or,
    Not,
    Xor,
    True,
    False,
    Vlookup,
    Hlookup,
    Index,
    Offset,
    Match,
    Xlookup,
    XMatch,
    Subtotal,
    Aggregate,
    Choose,
    Row,
    Column,
    Rows,
    Columns,
    Areas,
    Transpose,
    IsBlank,
    IsNumber,
    IsText,
    IsLogical,
    IsError,
    IsErr,
    IsNa,
    IsEven,
    IsOdd,
    Na,
    N,
    ErrorType,
    Info,
    IsFormula,
    IsNonText,
    IsOmitted,
    IsRef,
    Sheet,
    Sheets,
    Type,
    Unichar,
    Unicode,
    Dollar,
    ValueToText,
    ArrayToText,
    Asc,
    Jis,
    BahtText,
    Phonetic,
    EncodeUrl,
    LongText,
    Lookup,
    Indirect,
    Address,
    Hyperlink,
    Fv,
    Pmt,
    Pv,
    Nper,
    Npv,
    Rate,
    Irr,
    Mirr,
    Xnpv,
    Xirr,
    Ipmt,
    Ppmt,
    CumIpmt,
    CumPrinc,
    Ispmt,
    Db,
    Ddb,
    Vdb,
    Sln,
    Syd,
    Effect,
    Nominal,
    Pduration,
    Rri,
    FvSchedule,
    DollarDe,
    DollarFr,
    CoupDayBs,
    CoupDays,
    CoupDaysNc,
    CoupNcd,
    CoupNum,
    CoupPcd,
    AccrInt,
    AccrIntM,
    Price,
    PriceDisc,
    PriceMat,
    Yield,
    YieldDisc,
    YieldMat,
    Disc,
    IntRate,
    Received,
    Duration,
    MDuration,
    TbillEq,
    TbillPrice,
    TbillYield,
    OddFPrice,
    OddFYield,
    OddLPrice,
    OddLYield,
    AmorDegrc,
    AmorLinc,
    NormDist,
    Cell,
    Gamma,
    GammaLn,
    GammaDist,
    GammaInv,
    BetaDist,
    BetaDistOld,
    BetaInv,
    Erf,
    ErfPrecise,
    Erfc,
    NormInv,
    NormSDist,
    NormSDistOld,
    NormSInv,
    Phi,
    Gauss,
    LogNormDist,
    LogNormDistOld,
    LogNormInv,
    ChisqDist,
    ChisqDistRt,
    ChisqInv,
    ChisqInvRt,
    ChisqTest,
    TDist,
    TDistRt,
    TDist2T,
    TDistOld,
    TInv,
    TInv2T,
    TTest,
    FDist,
    FDistRt,
    FInv,
    FInvRt,
    FTest,
    ConfidenceNorm,
    ConfidenceT,
    BinomDist,
    BinomDistRange,
    BinomInv,
    NegBinomDist,
    NegBinomDistOld,
    HypGeomDist,
    HypGeomDistOld,
    PoissonDist,
    ExponDist,
    WeibullDist,
    Fisher,
    FisherInv,
    Standardize,
    Permut,
    Permutationa,
    Steyx,
    SkewP,
    VarA,
    VarPA,
    StdevPA,
    PercentileExc,
    QuartileExc,
    PercentRankInc,
    PercentRankExc,
    Prob,
    ZTest,
    Bin2Dec,
    Bin2Hex,
    Bin2Oct,
    Dec2Bin,
    Dec2Hex,
    Dec2Oct,
    Hex2Bin,
    Hex2Dec,
    Hex2Oct,
    Oct2Bin,
    Oct2Dec,
    Oct2Hex,
    BitAnd,
    BitOr,
    BitXor,
    BitLshift,
    BitRshift,
    Delta,
    GeStep,
    Complex,
    ImAbs,
    Imaginary,
    ImArgument,
    ImConjugate,
    ImCos,
    ImCosh,
    ImCot,
    ImCsc,
    ImCsch,
    ImDiv,
    ImExp,
    ImLn,
    ImLog10,
    ImLog2,
    ImPower,
    ImProduct,
    ImReal,
    ImSec,
    ImSech,
    ImSin,
    ImSinh,
    ImSqrt,
    ImSub,
    ImSum,
    ImTan,
    BesselI,
    BesselJ,
    BesselK,
    BesselY,
    DAverage,
    DCount,
    DCountA,
    DGet,
    DMax,
    DMin,
    DProduct,
    DStdev,
    DStdevP,
    DSum,
    DVar,
    DVarP,
    /// the `(a,b)` reference union the parser builds under [`UNION_NAME`].
    Union,
}

/// the call name a parsed `(a,b)` union carries; no formula can spell it.
pub const UNION_NAME: &str = "(union)";

/// drop the `_xlfn.` / `_xlfn._xlws.` prefix excel stores post-2007 functions
/// under; the prefix belongs to the stored name, not to the function.
pub(crate) fn bare_name(name: &str) -> &str {
    match strip_ascii_prefix(name, "_xlfn.") {
        Some(rest) => strip_ascii_prefix(rest, "_xlws.").unwrap_or(rest),
        None => name,
    }
}

/// excel built-ins whose result needs a live service, data connection, add-in
/// or host, so no offline engine can compute them.
const UNCOMPUTABLE: [&str; 18] = [
    "CALL",
    "COPILOT",
    "CUBEKPIMEMBER",
    "CUBEMEMBER",
    "CUBEMEMBERPROPERTY",
    "CUBERANKEDMEMBER",
    "CUBESET",
    "CUBESETCOUNT",
    "CUBEVALUE",
    "DETECTLANGUAGE",
    "FIELDVALUE",
    "IMAGE",
    "PY",
    "REGISTER.ID",
    "RTD",
    "STOCKHISTORY",
    "TRANSLATE",
    "WEBSERVICE",
];

/// the name to report for a call no offline engine can compute: one of
/// [`UNCOMPUTABLE`], or an add-in (`_xll.`) or user-defined (`_xludf.`)
/// function as written. `None` for any other name.
pub(crate) fn uncomputable(name: &str) -> Option<String> {
    let mut bare = bare_name(name);
    if ["_xll.", "_xludf."]
        .iter()
        .any(|prefix| strip_ascii_prefix(bare, prefix).is_some())
    {
        return Some(bare.to_owned());
    }
    while let Some((_, rest)) =
        strip_ascii_prefix(bare, "_xl").and_then(|rest| rest.split_once('.'))
    {
        bare = rest;
    }
    UNCOMPUTABLE
        .iter()
        .find(|known| known.eq_ignore_ascii_case(bare))
        .map(|known| (*known).to_owned())
}

/// the value of a formula google sheets exports for a call excel does not
/// have, `IFERROR(__xludf.DUMMYFUNCTION("QUERY(A:B)"),"Oslo")`. nothing defines
/// the function, so excel shows the value. sheets writes it as the whole
/// formula of a cell; inside another formula it stays an unknown call.
pub(crate) fn sheets_value(formula: &Expr) -> Option<&Expr> {
    let Expr::FuncCall {
        func: Some(Func::IfError),
        args,
        ..
    } = formula
    else {
        return None;
    };
    let [
        Expr::FuncCall {
            func: None, name, ..
        },
        value,
    ] = args.as_slice()
    else {
        return None;
    };
    let constant = match value {
        Expr::Unary { expr, .. } => matches!(**expr, Expr::Number(_)),
        _ => matches!(value, Expr::Number(_) | Expr::Text(_) | Expr::Bool(_)),
    };
    (constant && name.eq_ignore_ascii_case("__xludf.DUMMYFUNCTION")).then_some(value)
}

/// the name to report for a call to `name`, which resolved to no builtin,
/// when the engine has no answer for it: what [`uncomputable`] names, or any
/// other name as written without its `_xlfn.` prefix. the engine cannot tell a
/// typo from a function it does not know, such as a VBA function, a named
/// lambda or one a later excel adds. `None` for the builtins only the array
/// evaluator implements.
pub(crate) fn unanswerable(name: &str) -> Option<String> {
    if crate::array::is_array_builtin(name) {
        return None;
    }
    Some(uncomputable(name).unwrap_or_else(|| bare_name(name).to_owned()))
}

/// the beginnings of the names of the functions that read criteria.
const CRITERIA_FUNCTIONS: [&[u8]; 14] = [
    b"AVERAGEIF",
    b"COUNTIF",
    b"DAVERAGE",
    b"DCOUNT",
    b"DGET",
    b"DMAX",
    b"DMIN",
    b"DPRODUCT",
    b"DSTDEV",
    b"DSUM",
    b"DVAR",
    b"MAXIFS",
    b"MINIFS",
    b"SUMIF",
];

/// whether a formula's text may call a function that reads criteria: a cheap
/// filter that can say yes for text that does not.
pub fn may_read_criteria(formula: &str) -> bool {
    let bytes = formula.as_bytes();
    bytes.iter().enumerate().any(|(at, byte)| {
        matches!(byte.to_ascii_uppercase(), b'A' | b'C' | b'D' | b'M' | b'S')
            && CRITERIA_FUNCTIONS.iter().any(|name| {
                bytes[at..]
                    .get(..name.len())
                    .is_some_and(|start| start.eq_ignore_ascii_case(name))
            })
    })
}

/// whether a formula's text may call a function [`unanswerable`] names: a
/// cheap filter that can say yes for text that does not. the parser lets
/// whitespace stand between a name and its `(`, so this does too; text,
/// quoted sheet names and bracketed table columns hold no calls.
pub fn may_call_uncomputable(formula: &str) -> bool {
    let bytes = formula.as_bytes();
    let mut at = 0;
    let mut brackets = 0usize;
    while let Some(&byte) = bytes.get(at) {
        match byte {
            b'[' => brackets += 1,
            b']' => brackets = brackets.saturating_sub(1),
            _ if brackets > 0 => {}
            b'"' | b'\'' => {
                at += bytes[at + 1..]
                    .iter()
                    .position(|&other| other == byte)
                    .map_or(bytes.len(), |closing| closing + 1);
            }
            _ if is_name_byte(byte) => {
                let start = at;
                while bytes.get(at).copied().is_some_and(is_name_byte) {
                    at += 1;
                }
                let name = &formula[start..at];
                if formula[at..]
                    .trim_start_matches([' ', '\t', '\n', '\r'])
                    .starts_with('(')
                    && resolve(name).is_none()
                    && !crate::array::is_array_builtin(name)
                {
                    return true;
                }
                continue;
            }
            _ => {}
        }
        at += 1;
    }
    false
}

fn is_name_byte(byte: u8) -> bool {
    byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'.' | b'$' | b'\\') || byte >= 0x80
}

pub(crate) fn strip_ascii_prefix<'a>(name: &'a str, prefix: &str) -> Option<&'a str> {
    name.as_bytes()
        .get(..prefix.len())
        .filter(|head| head.eq_ignore_ascii_case(prefix.as_bytes()))
        .and_then(|_| name.get(prefix.len()..))
}

/// resolve a function name (case-insensitive) to its interned id; aliases map
/// to the same id. the stored `_xlfn.` prefix is stripped first, so the
/// uppercase fold only has to hold the bare name and never allocates.
pub fn resolve(name: &str) -> Option<Func> {
    const MAX_BUILTIN_LEN: usize = 16;
    let name = bare_name(name);
    let bytes = name.as_bytes();
    if bytes.len() > MAX_BUILTIN_LEN {
        return None;
    }
    let mut buf = [0u8; MAX_BUILTIN_LEN];
    for (i, b) in bytes.iter().enumerate() {
        buf[i] = b.to_ascii_uppercase();
    }
    let upper = std::str::from_utf8(&buf[..bytes.len()]).ok()?;
    Some(match upper {
        "SUM" => Func::Sum,
        "SUMIF" => Func::SumIf,
        "SUMIFS" => Func::SumIfs,
        "SUMPRODUCT" => Func::SumProduct,
        "MMULT" => Func::Mmult,
        "PRODUCT" => Func::Product,
        "ABS" => Func::Abs,
        "SIGN" => Func::Sign,
        "ROUND" => Func::Round,
        "ROUNDUP" => Func::RoundUp,
        "ROUNDDOWN" => Func::RoundDown,
        "MROUND" => Func::Mround,
        "QUOTIENT" => Func::Quotient,
        "SERIESSUM" => Func::SeriesSum,
        "CEILING" => Func::Ceiling,
        "FLOOR" => Func::Floor,
        "ACOSH" => Func::Acosh,
        "ASINH" => Func::Asinh,
        "ATANH" => Func::Atanh,
        "ACOT" => Func::Acot,
        "ACOTH" => Func::Acoth,
        "COT" => Func::Cot,
        "COTH" => Func::Coth,
        "CSC" => Func::Csc,
        "CSCH" => Func::Csch,
        "SEC" => Func::Sec,
        "SECH" => Func::Sech,
        "ARABIC" => Func::Arabic,
        "ROMAN" => Func::Roman,
        "BASE" => Func::Base,
        "DECIMAL" => Func::Decimal,
        "CEILING.MATH" => Func::CeilingMath,
        "CEILING.PRECISE" | "ISO.CEILING" => Func::CeilingPrecise,
        "FLOOR.MATH" => Func::FloorMath,
        "FLOOR.PRECISE" => Func::FloorPrecise,
        "COMBINA" => Func::Combina,
        "FACTDOUBLE" => Func::FactDouble,
        "MULTINOMIAL" => Func::Multinomial,
        "SQRTPI" => Func::SqrtPi,
        "SUMX2MY2" => Func::SumX2My2,
        "SUMX2PY2" => Func::SumX2Py2,
        "SUMXMY2" => Func::SumXMy2,
        "MDETERM" => Func::Mdeterm,
        "PERCENTOF" => Func::PercentOf,
        "DAYS360" => Func::Days360,
        "INT" => Func::Int,
        "TRUNC" => Func::Trunc,
        "MOD" => Func::Mod,
        "POWER" => Func::Power,
        "SQRT" => Func::Sqrt,
        "EXP" => Func::Exp,
        "LN" => Func::Ln,
        "LOG" => Func::Log,
        "LOG10" => Func::Log10,
        "PI" => Func::Pi,
        "TANH" => Func::Tanh,
        "SIN" => Func::Sin,
        "COS" => Func::Cos,
        "TAN" => Func::Tan,
        "SINH" => Func::Sinh,
        "COSH" => Func::Cosh,
        "ASIN" => Func::Asin,
        "ACOS" => Func::Acos,
        "ATAN" => Func::Atan,
        "ATAN2" => Func::Atan2,
        "DEGREES" => Func::Degrees,
        "RADIANS" => Func::Radians,
        "CORREL" | "PEARSON" => Func::Correl,
        "RSQ" => Func::Rsq,
        "COVAR" | "COVARIANCE.P" => Func::CovarianceP,
        "COVARIANCE.S" => Func::CovarianceS,
        "SLOPE" => Func::Slope,
        "INTERCEPT" => Func::Intercept,
        "PERCENTILE" | "PERCENTILE.INC" => Func::Percentile,
        "QUARTILE" | "QUARTILE.INC" => Func::Quartile,
        "RANDBETWEEN" => Func::Randbetween,
        "RAND" => Func::Rand,
        "FORECAST" | "FORECAST.LINEAR" => Func::Forecast,
        "EUROCONVERT" => Func::EuroConvert,
        "GCD" => Func::Gcd,
        "LCM" => Func::Lcm,
        "EVEN" => Func::Even,
        "ODD" => Func::Odd,
        "FACT" => Func::Fact,
        "COMBIN" => Func::Combin,
        "FIXED" => Func::Fixed,
        "AVERAGE" => Func::Average,
        "COUNT" => Func::Count,
        "COUNTA" => Func::CountA,
        "COUNTBLANK" => Func::CountBlank,
        "COUNTIF" => Func::CountIf,
        "COUNTIFS" => Func::CountIfs,
        "AVERAGEIF" => Func::AverageIf,
        "AVERAGEIFS" => Func::AverageIfs,
        "MAXIFS" => Func::MaxIfs,
        "MINIFS" => Func::MinIfs,
        "MIN" => Func::Min,
        "MAX" => Func::Max,
        "MEDIAN" => Func::Median,
        "MODE" | "MODE.SNGL" => Func::Mode,
        "STDEV" | "STDEV.S" => Func::StdevS,
        "STDEVP" | "STDEV.P" => Func::StdevP,
        "VAR" | "VAR.S" => Func::VarS,
        "VARP" | "VAR.P" => Func::VarP,
        "LARGE" => Func::Large,
        "SMALL" => Func::Small,
        "RANK" | "RANK.EQ" => Func::Rank,
        "RANK.AVG" => Func::RankAvg,
        "AVERAGEA" => Func::AverageA,
        "MAXA" => Func::MaxA,
        "MINA" => Func::MinA,
        "STDEVA" => Func::StdevA,
        "GEOMEAN" => Func::GeoMean,
        "HARMEAN" => Func::HarMean,
        "AVEDEV" => Func::AveDev,
        "DEVSQ" => Func::DevSq,
        "SKEW" => Func::Skew,
        "KURT" => Func::Kurt,
        "TRIMMEAN" => Func::TrimMean,
        "SUMSQ" => Func::SumSq,
        "LEN" | "LENB" => Func::Len,
        "LEFT" | "LEFTB" => Func::Left,
        "RIGHT" | "RIGHTB" => Func::Right,
        "MID" | "MIDB" => Func::Mid,
        "FIND" | "FINDB" => Func::Find,
        "SEARCH" | "SEARCHB" => Func::Search,
        "SUBSTITUTE" => Func::Substitute,
        "REPLACE" | "REPLACEB" => Func::Replace,
        "TRIM" => Func::Trim,
        "UPPER" => Func::Upper,
        "LOWER" => Func::Lower,
        "PROPER" => Func::Proper,
        "CLEAN" => Func::Clean,
        "REPT" => Func::Rept,
        "EXACT" => Func::Exact,
        "T" => Func::T,
        "CHAR" => Func::Char,
        "CODE" => Func::Code,
        "VALUE" => Func::Value,
        "NUMBERVALUE" => Func::NumberValue,
        "TEXT" => Func::Text,
        "TEXTJOIN" => Func::TextJoin,
        "CONCATENATE" | "CONCAT" => Func::Concat,
        "DATE" => Func::Date,
        "YEAR" => Func::Year,
        "MONTH" => Func::Month,
        "DAY" => Func::Day,
        "WEEKDAY" => Func::Weekday,
        "WEEKNUM" => Func::WeekNum,
        "ISOWEEKNUM" => Func::IsoWeekNum,
        "TEXTBEFORE" => Func::TextBefore,
        "TEXTAFTER" => Func::TextAfter,
        "EDATE" => Func::Edate,
        "EOMONTH" => Func::Eomonth,
        "TODAY" => Func::Today,
        "NOW" => Func::Now,
        "HOUR" => Func::Hour,
        "MINUTE" => Func::Minute,
        "SECOND" => Func::Second,
        "TIME" => Func::Time,
        "DATEDIF" => Func::DateDif,
        "DATEVALUE" => Func::DateValue,
        "DAYS" => Func::Days,
        "TIMEVALUE" => Func::TimeValue,
        "YEARFRAC" => Func::YearFrac,
        "WORKDAY.INTL" => Func::WorkdayIntl,
        "CONVERT" => Func::Convert,
        "FORMULATEXT" => Func::FormulaText,
        "NETWORKDAYS" => Func::Networkdays,
        "NETWORKDAYS.INTL" => Func::NetworkdaysIntl,
        "WORKDAY" => Func::Workday,
        "ADDRESS" => Func::Address,
        "HYPERLINK" => Func::Hyperlink,
        "FV" => Func::Fv,
        "PMT" => Func::Pmt,
        "PV" => Func::Pv,
        "NPER" => Func::Nper,
        "NPV" => Func::Npv,
        "RATE" => Func::Rate,
        "IRR" => Func::Irr,
        "MIRR" => Func::Mirr,
        "XNPV" => Func::Xnpv,
        "XIRR" => Func::Xirr,
        "IPMT" => Func::Ipmt,
        "PPMT" => Func::Ppmt,
        "CUMIPMT" => Func::CumIpmt,
        "CUMPRINC" => Func::CumPrinc,
        "ISPMT" => Func::Ispmt,
        "DB" => Func::Db,
        "DDB" => Func::Ddb,
        "VDB" => Func::Vdb,
        "SLN" => Func::Sln,
        "SYD" => Func::Syd,
        "EFFECT" => Func::Effect,
        "NOMINAL" => Func::Nominal,
        "PDURATION" => Func::Pduration,
        "RRI" => Func::Rri,
        "FVSCHEDULE" => Func::FvSchedule,
        "DOLLARDE" => Func::DollarDe,
        "DOLLARFR" => Func::DollarFr,
        "COUPDAYBS" => Func::CoupDayBs,
        "COUPDAYS" => Func::CoupDays,
        "COUPDAYSNC" => Func::CoupDaysNc,
        "COUPNCD" => Func::CoupNcd,
        "COUPNUM" => Func::CoupNum,
        "COUPPCD" => Func::CoupPcd,
        "ACCRINT" => Func::AccrInt,
        "ACCRINTM" => Func::AccrIntM,
        "PRICE" => Func::Price,
        "PRICEDISC" => Func::PriceDisc,
        "PRICEMAT" => Func::PriceMat,
        "YIELD" => Func::Yield,
        "YIELDDISC" => Func::YieldDisc,
        "YIELDMAT" => Func::YieldMat,
        "DISC" => Func::Disc,
        "INTRATE" => Func::IntRate,
        "RECEIVED" => Func::Received,
        "DURATION" => Func::Duration,
        "MDURATION" => Func::MDuration,
        "TBILLEQ" => Func::TbillEq,
        "TBILLPRICE" => Func::TbillPrice,
        "TBILLYIELD" => Func::TbillYield,
        "ODDFPRICE" => Func::OddFPrice,
        "ODDFYIELD" => Func::OddFYield,
        "ODDLPRICE" => Func::OddLPrice,
        "ODDLYIELD" => Func::OddLYield,
        "AMORDEGRC" => Func::AmorDegrc,
        "AMORLINC" => Func::AmorLinc,
        "NORM.DIST" | "NORMDIST" => Func::NormDist,
        "CELL" => Func::Cell,
        "GAMMA" => Func::Gamma,
        "GAMMALN" | "GAMMALN.PRECISE" => Func::GammaLn,
        "GAMMA.DIST" | "GAMMADIST" => Func::GammaDist,
        "GAMMA.INV" | "GAMMAINV" => Func::GammaInv,
        "BETA.DIST" => Func::BetaDist,
        "BETADIST" => Func::BetaDistOld,
        "BETA.INV" | "BETAINV" => Func::BetaInv,
        "ERF" => Func::Erf,
        "ERF.PRECISE" => Func::ErfPrecise,
        "ERFC" | "ERFC.PRECISE" => Func::Erfc,
        "NORM.INV" | "NORMINV" => Func::NormInv,
        "NORM.S.DIST" => Func::NormSDist,
        "NORMSDIST" => Func::NormSDistOld,
        "NORM.S.INV" | "NORMSINV" => Func::NormSInv,
        "PHI" => Func::Phi,
        "GAUSS" => Func::Gauss,
        "LOGNORM.DIST" => Func::LogNormDist,
        "LOGNORMDIST" => Func::LogNormDistOld,
        "LOGNORM.INV" | "LOGINV" => Func::LogNormInv,
        "CHISQ.DIST" => Func::ChisqDist,
        "CHISQ.DIST.RT" | "CHIDIST" => Func::ChisqDistRt,
        "CHISQ.INV" => Func::ChisqInv,
        "CHISQ.INV.RT" | "CHIINV" => Func::ChisqInvRt,
        "CHISQ.TEST" | "CHITEST" => Func::ChisqTest,
        "T.DIST" => Func::TDist,
        "T.DIST.RT" => Func::TDistRt,
        "T.DIST.2T" => Func::TDist2T,
        "TDIST" => Func::TDistOld,
        "T.INV" => Func::TInv,
        "T.INV.2T" | "TINV" => Func::TInv2T,
        "T.TEST" | "TTEST" => Func::TTest,
        "F.DIST" => Func::FDist,
        "F.DIST.RT" | "FDIST" => Func::FDistRt,
        "F.INV" => Func::FInv,
        "F.INV.RT" | "FINV" => Func::FInvRt,
        "F.TEST" | "FTEST" => Func::FTest,
        "CONFIDENCE.NORM" | "CONFIDENCE" => Func::ConfidenceNorm,
        "CONFIDENCE.T" => Func::ConfidenceT,
        "BINOM.DIST" | "BINOMDIST" => Func::BinomDist,
        "BINOM.DIST.RANGE" => Func::BinomDistRange,
        "BINOM.INV" | "CRITBINOM" => Func::BinomInv,
        "NEGBINOM.DIST" => Func::NegBinomDist,
        "NEGBINOMDIST" => Func::NegBinomDistOld,
        "HYPGEOM.DIST" => Func::HypGeomDist,
        "HYPGEOMDIST" => Func::HypGeomDistOld,
        "POISSON.DIST" | "POISSON" => Func::PoissonDist,
        "EXPON.DIST" | "EXPONDIST" => Func::ExponDist,
        "WEIBULL.DIST" | "WEIBULL" => Func::WeibullDist,
        "FISHER" => Func::Fisher,
        "FISHERINV" => Func::FisherInv,
        "STANDARDIZE" => Func::Standardize,
        "PERMUT" => Func::Permut,
        "PERMUTATIONA" => Func::Permutationa,
        "STEYX" => Func::Steyx,
        "SKEW.P" => Func::SkewP,
        "VARA" => Func::VarA,
        "VARPA" => Func::VarPA,
        "STDEVPA" => Func::StdevPA,
        "PERCENTILE.EXC" => Func::PercentileExc,
        "QUARTILE.EXC" => Func::QuartileExc,
        "PERCENTRANK.INC" | "PERCENTRANK" => Func::PercentRankInc,
        "PERCENTRANK.EXC" => Func::PercentRankExc,
        "PROB" => Func::Prob,
        "Z.TEST" | "ZTEST" => Func::ZTest,
        "BIN2DEC" => Func::Bin2Dec,
        "BIN2HEX" => Func::Bin2Hex,
        "BIN2OCT" => Func::Bin2Oct,
        "DEC2BIN" => Func::Dec2Bin,
        "DEC2HEX" => Func::Dec2Hex,
        "DEC2OCT" => Func::Dec2Oct,
        "HEX2BIN" => Func::Hex2Bin,
        "HEX2DEC" => Func::Hex2Dec,
        "HEX2OCT" => Func::Hex2Oct,
        "OCT2BIN" => Func::Oct2Bin,
        "OCT2DEC" => Func::Oct2Dec,
        "OCT2HEX" => Func::Oct2Hex,
        "BITAND" => Func::BitAnd,
        "BITOR" => Func::BitOr,
        "BITXOR" => Func::BitXor,
        "BITLSHIFT" => Func::BitLshift,
        "BITRSHIFT" => Func::BitRshift,
        "DELTA" => Func::Delta,
        "GESTEP" => Func::GeStep,
        "COMPLEX" => Func::Complex,
        "IMABS" => Func::ImAbs,
        "IMAGINARY" => Func::Imaginary,
        "IMARGUMENT" => Func::ImArgument,
        "IMCONJUGATE" => Func::ImConjugate,
        "IMCOS" => Func::ImCos,
        "IMCOSH" => Func::ImCosh,
        "IMCOT" => Func::ImCot,
        "IMCSC" => Func::ImCsc,
        "IMCSCH" => Func::ImCsch,
        "IMDIV" => Func::ImDiv,
        "IMEXP" => Func::ImExp,
        "IMLN" => Func::ImLn,
        "IMLOG10" => Func::ImLog10,
        "IMLOG2" => Func::ImLog2,
        "IMPOWER" => Func::ImPower,
        "IMPRODUCT" => Func::ImProduct,
        "IMREAL" => Func::ImReal,
        "IMSEC" => Func::ImSec,
        "IMSECH" => Func::ImSech,
        "IMSIN" => Func::ImSin,
        "IMSINH" => Func::ImSinh,
        "IMSQRT" => Func::ImSqrt,
        "IMSUB" => Func::ImSub,
        "IMSUM" => Func::ImSum,
        "IMTAN" => Func::ImTan,
        "BESSELI" => Func::BesselI,
        "BESSELJ" => Func::BesselJ,
        "BESSELK" => Func::BesselK,
        "BESSELY" => Func::BesselY,
        "IF" => Func::If,
        "IFERROR" => Func::IfError,
        "IFNA" => Func::IfNa,
        "IFS" => Func::Ifs,
        "SWITCH" => Func::Switch,
        "AND" => Func::And,
        "OR" => Func::Or,
        "NOT" => Func::Not,
        "XOR" => Func::Xor,
        "TRUE" => Func::True,
        "FALSE" => Func::False,
        "VLOOKUP" => Func::Vlookup,
        "HLOOKUP" => Func::Hlookup,
        "INDEX" => Func::Index,
        "OFFSET" => Func::Offset,
        "MATCH" => Func::Match,
        "XLOOKUP" => Func::Xlookup,
        "XMATCH" => Func::XMatch,
        "SUBTOTAL" => Func::Subtotal,
        "AGGREGATE" => Func::Aggregate,
        "LOOKUP" => Func::Lookup,
        "INDIRECT" => Func::Indirect,
        "CHOOSE" => Func::Choose,
        "ROW" => Func::Row,
        "COLUMN" => Func::Column,
        "ROWS" => Func::Rows,
        "COLUMNS" => Func::Columns,
        "AREAS" => Func::Areas,
        "TRANSPOSE" => Func::Transpose,
        "ISBLANK" => Func::IsBlank,
        "ISNUMBER" => Func::IsNumber,
        "ISTEXT" => Func::IsText,
        "ISLOGICAL" => Func::IsLogical,
        "ISERROR" => Func::IsError,
        "ISERR" => Func::IsErr,
        "ISNA" => Func::IsNa,
        "ISEVEN" => Func::IsEven,
        "ISODD" => Func::IsOdd,
        "NA" => Func::Na,
        "N" => Func::N,
        "ERROR.TYPE" => Func::ErrorType,
        "INFO" => Func::Info,
        "ISFORMULA" => Func::IsFormula,
        "ISNONTEXT" => Func::IsNonText,
        "ISOMITTED" => Func::IsOmitted,
        "ISREF" => Func::IsRef,
        "SHEET" => Func::Sheet,
        "SHEETS" => Func::Sheets,
        "TYPE" => Func::Type,
        "UNICHAR" => Func::Unichar,
        "UNICODE" => Func::Unicode,
        "DOLLAR" => Func::Dollar,
        "VALUETOTEXT" => Func::ValueToText,
        "ARRAYTOTEXT" => Func::ArrayToText,
        "ASC" => Func::Asc,
        "JIS" | "DBCS" => Func::Jis,
        "BAHTTEXT" => Func::BahtText,
        "PHONETIC" => Func::Phonetic,
        "ENCODEURL" => Func::EncodeUrl,
        "_LONGTEXT" => Func::LongText,
        "DAVERAGE" => Func::DAverage,
        "DCOUNT" => Func::DCount,
        "DCOUNTA" => Func::DCountA,
        "DGET" => Func::DGet,
        "DMAX" => Func::DMax,
        "DMIN" => Func::DMin,
        "DPRODUCT" => Func::DProduct,
        "DSTDEV" => Func::DStdev,
        "DSTDEVP" => Func::DStdevP,
        "DSUM" => Func::DSum,
        "DVAR" => Func::DVar,
        "DVARP" => Func::DVarP,
        "(UNION)" => Func::Union,
        _ => return None,
    })
}

impl Func {
    /// invoke the implementation with unevaluated arguments.
    pub fn call(self, args: &[Expr], ctx: &EvalContext<'_>) -> CellValue {
        match self {
            Func::Sum => math::sum(args, ctx),
            Func::SumIf => math::sumif(args, ctx),
            Func::SumIfs => math::sumifs(args, ctx),
            Func::SumProduct => math::sumproduct(args, ctx),
            Func::Mmult => math::mmult(args, ctx),
            Func::Product => math::product(args, ctx),
            Func::Abs => math::abs(args, ctx),
            Func::Sign => math::sign(args, ctx),
            Func::Round => math::round(args, ctx),
            Func::RoundUp => math::roundup(args, ctx),
            Func::RoundDown => math::rounddown(args, ctx),
            Func::Mround => math::mround(args, ctx),
            Func::Quotient => math::quotient(args, ctx),
            Func::SeriesSum => math::seriessum(args, ctx),
            Func::Ceiling => math::ceiling(args, ctx),
            Func::Floor => math::floor(args, ctx),
            Func::Acosh => math_extra::acosh(args, ctx),
            Func::Asinh => math_extra::asinh(args, ctx),
            Func::Atanh => math_extra::atanh(args, ctx),
            Func::Acot => math_extra::acot(args, ctx),
            Func::Acoth => math_extra::acoth(args, ctx),
            Func::Cot => math_extra::cot(args, ctx),
            Func::Coth => math_extra::coth(args, ctx),
            Func::Csc => math_extra::csc(args, ctx),
            Func::Csch => math_extra::csch(args, ctx),
            Func::Sec => math_extra::sec(args, ctx),
            Func::Sech => math_extra::sech(args, ctx),
            Func::Arabic => math_extra::arabic(args, ctx),
            Func::Roman => math_extra::roman(args, ctx),
            Func::Base => math_extra::base(args, ctx),
            Func::Decimal => math_extra::decimal(args, ctx),
            Func::CeilingMath => math_extra::ceiling_math(args, ctx),
            Func::CeilingPrecise => math_extra::ceiling_precise(args, ctx),
            Func::FloorMath => math_extra::floor_math(args, ctx),
            Func::FloorPrecise => math_extra::floor_precise(args, ctx),
            Func::Combina => math_extra::combina(args, ctx),
            Func::FactDouble => math_extra::factdouble(args, ctx),
            Func::Multinomial => math_extra::multinomial(args, ctx),
            Func::SqrtPi => math_extra::sqrtpi(args, ctx),
            Func::SumX2My2 => math_extra::sumx2my2(args, ctx),
            Func::SumX2Py2 => math_extra::sumx2py2(args, ctx),
            Func::SumXMy2 => math_extra::sumxmy2(args, ctx),
            Func::Mdeterm => math_extra::mdeterm(args, ctx),
            Func::PercentOf => math_extra::percentof(args, ctx),
            Func::Days360 => math_extra::days360(args, ctx),
            Func::Int => math::int(args, ctx),
            Func::Trunc => math::trunc(args, ctx),
            Func::Mod => math::mod_(args, ctx),
            Func::Power => math::power(args, ctx),
            Func::Sqrt => math::sqrt(args, ctx),
            Func::Exp => math::exp(args, ctx),
            Func::Ln => math::ln(args, ctx),
            Func::Log => math::log(args, ctx),
            Func::Log10 => math::log10(args, ctx),
            Func::Pi => math::pi(args, ctx),
            Func::Tanh => math::tanh(args, ctx),
            Func::Sin => math::sin(args, ctx),
            Func::Cos => math::cos(args, ctx),
            Func::Tan => math::tan(args, ctx),
            Func::Sinh => math::sinh(args, ctx),
            Func::Cosh => math::cosh(args, ctx),
            Func::Asin => math::asin(args, ctx),
            Func::Acos => math::acos(args, ctx),
            Func::Atan => math::atan(args, ctx),
            Func::Atan2 => math::atan2(args, ctx),
            Func::Degrees => math::degrees(args, ctx),
            Func::Radians => math::radians(args, ctx),
            Func::Correl => stats::correl(args, ctx),
            Func::Rsq => stats::rsq(args, ctx),
            Func::CovarianceP => stats::covariance_p(args, ctx),
            Func::CovarianceS => stats::covariance_s(args, ctx),
            Func::Slope => stats::slope(args, ctx),
            Func::Intercept => stats::intercept(args, ctx),
            Func::Percentile => stats::percentile(args, ctx),
            Func::Quartile => stats::quartile(args, ctx),
            Func::Randbetween => math::randbetween(args, ctx),
            Func::Rand => math::rand(args, ctx),
            Func::Forecast => stats::forecast(args, ctx),
            Func::EuroConvert => euro::euroconvert(args, ctx),
            Func::Gcd => math::gcd(args, ctx),
            Func::Lcm => math::lcm(args, ctx),
            Func::Even => math::even(args, ctx),
            Func::Odd => math::odd(args, ctx),
            Func::Fact => math::fact(args, ctx),
            Func::Combin => math::combin(args, ctx),
            Func::Fixed => text::fixed(args, ctx),
            Func::Average => stats::average(args, ctx),
            Func::Count => stats::count(args, ctx),
            Func::CountA => stats::counta(args, ctx),
            Func::CountBlank => stats::countblank(args, ctx),
            Func::CountIf => stats::countif(args, ctx),
            Func::CountIfs => stats::countifs(args, ctx),
            Func::AverageIf => stats::averageif(args, ctx),
            Func::AverageIfs => stats::averageifs(args, ctx),
            Func::MaxIfs => stats::maxifs(args, ctx),
            Func::MinIfs => stats::minifs(args, ctx),
            Func::Min => stats::min(args, ctx),
            Func::Max => stats::max(args, ctx),
            Func::Median => stats::median(args, ctx),
            Func::Mode => stats::mode(args, ctx),
            Func::StdevS => stats::stdev_s(args, ctx),
            Func::StdevP => stats::stdev_p(args, ctx),
            Func::VarS => stats::var_s(args, ctx),
            Func::VarP => stats::var_p(args, ctx),
            Func::Large => stats::large(args, ctx),
            Func::Small => stats::small(args, ctx),
            Func::Rank => stats::rank(args, ctx),
            Func::RankAvg => stats::rank_avg(args, ctx),
            Func::AverageA => stats::averagea(args, ctx),
            Func::MaxA => stats::maxa(args, ctx),
            Func::MinA => stats::mina(args, ctx),
            Func::StdevA => stats::stdeva(args, ctx),
            Func::GeoMean => stats::geomean(args, ctx),
            Func::HarMean => stats::harmean(args, ctx),
            Func::AveDev => stats::avedev(args, ctx),
            Func::DevSq => stats::devsq(args, ctx),
            Func::Skew => stats::skew(args, ctx),
            Func::Kurt => stats::kurt(args, ctx),
            Func::TrimMean => stats::trimmean(args, ctx),
            Func::SumSq => math::sumsq(args, ctx),
            Func::Len => text::len(args, ctx),
            Func::Left => text::left(args, ctx),
            Func::Right => text::right(args, ctx),
            Func::Mid => text::mid(args, ctx),
            Func::Find => text::find(args, ctx),
            Func::Search => text::search(args, ctx),
            Func::Substitute => text::substitute(args, ctx),
            Func::Replace => text::replace(args, ctx),
            Func::Trim => text::trim(args, ctx),
            Func::Upper => text::upper(args, ctx),
            Func::Lower => text::lower(args, ctx),
            Func::Proper => text::proper(args, ctx),
            Func::Clean => text::clean(args, ctx),
            Func::Rept => text::rept(args, ctx),
            Func::Exact => text::exact(args, ctx),
            Func::T => text::t(args, ctx),
            Func::Char => text::char_(args, ctx),
            Func::Code => text::code(args, ctx),
            Func::Value => text::value(args, ctx),
            Func::NumberValue => text::numbervalue(args, ctx),
            Func::Text => text::text_fn(args, ctx),
            Func::TextJoin => text::textjoin(args, ctx),
            Func::Concat => text::concat(args, ctx),
            Func::Date => datetime::date(args, ctx),
            Func::Year => datetime::year(args, ctx),
            Func::Month => datetime::month(args, ctx),
            Func::Day => datetime::day(args, ctx),
            Func::Weekday => datetime::weekday(args, ctx),
            Func::WeekNum => datetime::weeknum(args, ctx),
            Func::IsoWeekNum => datetime::isoweeknum(args, ctx),
            Func::TextBefore => text::textbefore(args, ctx),
            Func::TextAfter => text::textafter(args, ctx),
            Func::Edate => datetime::edate(args, ctx),
            Func::Eomonth => datetime::eomonth(args, ctx),
            Func::Today => datetime::today(args, ctx),
            Func::Now => datetime::now(args, ctx),
            Func::Hour => datetime::hour(args, ctx),
            Func::Minute => datetime::minute(args, ctx),
            Func::Second => datetime::second(args, ctx),
            Func::Time => datetime::time(args, ctx),
            Func::DateDif => datetime::datedif(args, ctx),
            Func::DateValue => datetime::datevalue(args, ctx),
            Func::Days => datetime::days(args, ctx),
            Func::TimeValue => datetime::timevalue(args, ctx),
            Func::YearFrac => datetime::yearfrac(args, ctx),
            Func::WorkdayIntl => datetime::workday_intl(args, ctx),
            Func::Convert => math::convert(args, ctx),
            Func::FormulaText => lookups::formulatext(args, ctx),
            Func::Networkdays => datetime::networkdays(args, ctx),
            Func::NetworkdaysIntl => datetime::networkdays_intl(args, ctx),
            Func::Workday => datetime::workday(args, ctx),
            Func::Address => lookups::address(args, ctx),
            Func::Hyperlink => lookups::hyperlink(args, ctx),
            Func::Fv => financial::fv(args, ctx),
            Func::Pmt => financial::pmt(args, ctx),
            Func::Pv => financial::pv(args, ctx),
            Func::Nper => financial::nper(args, ctx),
            Func::Npv => financial::npv(args, ctx),
            Func::Rate => cash_flow::rate(args, ctx),
            Func::Irr => cash_flow::irr(args, ctx),
            Func::Mirr => cash_flow::mirr(args, ctx),
            Func::Xnpv => cash_flow::xnpv(args, ctx),
            Func::Xirr => cash_flow::xirr(args, ctx),
            Func::Ipmt => cash_flow::ipmt(args, ctx),
            Func::Ppmt => cash_flow::ppmt(args, ctx),
            Func::CumIpmt => cash_flow::cumipmt(args, ctx),
            Func::CumPrinc => cash_flow::cumprinc(args, ctx),
            Func::Ispmt => cash_flow::ispmt(args, ctx),
            Func::Db => cash_flow::db(args, ctx),
            Func::Ddb => cash_flow::ddb(args, ctx),
            Func::Vdb => cash_flow::vdb(args, ctx),
            Func::Sln => cash_flow::sln(args, ctx),
            Func::Syd => cash_flow::syd(args, ctx),
            Func::Effect => cash_flow::effect(args, ctx),
            Func::Nominal => cash_flow::nominal(args, ctx),
            Func::Pduration => cash_flow::pduration(args, ctx),
            Func::Rri => cash_flow::rri(args, ctx),
            Func::FvSchedule => cash_flow::fvschedule(args, ctx),
            Func::DollarDe => cash_flow::dollarde(args, ctx),
            Func::DollarFr => cash_flow::dollarfr(args, ctx),
            Func::CoupDayBs => securities::coupdaybs(args, ctx),
            Func::CoupDays => securities::coupdays(args, ctx),
            Func::CoupDaysNc => securities::coupdaysnc(args, ctx),
            Func::CoupNcd => securities::coupncd(args, ctx),
            Func::CoupNum => securities::coupnum(args, ctx),
            Func::CoupPcd => securities::couppcd(args, ctx),
            Func::AccrInt => securities::accrint(args, ctx),
            Func::AccrIntM => securities::accrintm(args, ctx),
            Func::Price => securities::price(args, ctx),
            Func::PriceDisc => securities::pricedisc(args, ctx),
            Func::PriceMat => securities::pricemat(args, ctx),
            Func::Yield => securities::yield_(args, ctx),
            Func::YieldDisc => securities::yielddisc(args, ctx),
            Func::YieldMat => securities::yieldmat(args, ctx),
            Func::Disc => securities::disc(args, ctx),
            Func::IntRate => securities::intrate(args, ctx),
            Func::Received => securities::received(args, ctx),
            Func::Duration => securities::duration(args, ctx),
            Func::MDuration => securities::mduration(args, ctx),
            Func::TbillEq => securities::tbilleq(args, ctx),
            Func::TbillPrice => securities::tbillprice(args, ctx),
            Func::TbillYield => securities::tbillyield(args, ctx),
            Func::OddFPrice => securities::oddfprice(args, ctx),
            Func::OddFYield => securities::oddfyield(args, ctx),
            Func::OddLPrice => securities::oddlprice(args, ctx),
            Func::OddLYield => securities::oddlyield(args, ctx),
            Func::AmorDegrc => securities::amordegrc(args, ctx),
            Func::AmorLinc => securities::amorlinc(args, ctx),
            Func::NormDist => stats::norm_dist(args, ctx),
            Func::Cell => cell_info::cell(args, ctx),
            Func::Gamma => distributions::gamma(args, ctx),
            Func::GammaLn => distributions::gammaln(args, ctx),
            Func::GammaDist => distributions::gamma_dist(args, ctx),
            Func::GammaInv => distributions::gamma_inv(args, ctx),
            Func::BetaDist => distributions::beta_dist(args, ctx),
            Func::BetaDistOld => distributions::betadist(args, ctx),
            Func::BetaInv => distributions::beta_inv(args, ctx),
            Func::Erf => distributions::erf(args, ctx),
            Func::ErfPrecise => distributions::erf_precise(args, ctx),
            Func::Erfc => distributions::erfc(args, ctx),
            Func::NormInv => distributions::norm_inv(args, ctx),
            Func::NormSDist => distributions::norm_s_dist(args, ctx),
            Func::NormSDistOld => distributions::normsdist(args, ctx),
            Func::NormSInv => distributions::norm_s_inv(args, ctx),
            Func::Phi => distributions::phi(args, ctx),
            Func::Gauss => distributions::gauss(args, ctx),
            Func::LogNormDist => distributions::lognorm_dist(args, ctx),
            Func::LogNormDistOld => distributions::lognormdist(args, ctx),
            Func::LogNormInv => distributions::lognorm_inv(args, ctx),
            Func::ChisqDist => distributions::chisq_dist(args, ctx),
            Func::ChisqDistRt => distributions::chisq_dist_rt(args, ctx),
            Func::ChisqInv => distributions::chisq_inv(args, ctx),
            Func::ChisqInvRt => distributions::chisq_inv_rt(args, ctx),
            Func::ChisqTest => distributions::chisq_test(args, ctx),
            Func::TDist => distributions::t_dist(args, ctx),
            Func::TDistRt => distributions::t_dist_rt(args, ctx),
            Func::TDist2T => distributions::t_dist_2t(args, ctx),
            Func::TDistOld => distributions::tdist(args, ctx),
            Func::TInv => distributions::t_inv(args, ctx),
            Func::TInv2T => distributions::t_inv_2t(args, ctx),
            Func::TTest => distributions::t_test(args, ctx),
            Func::FDist => distributions::f_dist(args, ctx),
            Func::FDistRt => distributions::f_dist_rt(args, ctx),
            Func::FInv => distributions::f_inv(args, ctx),
            Func::FInvRt => distributions::f_inv_rt(args, ctx),
            Func::FTest => distributions::f_test(args, ctx),
            Func::ConfidenceNorm => distributions::confidence_norm(args, ctx),
            Func::ConfidenceT => distributions::confidence_t(args, ctx),
            Func::BinomDist => statistics_extra::binom_dist(args, ctx),
            Func::BinomDistRange => statistics_extra::binom_dist_range(args, ctx),
            Func::BinomInv => statistics_extra::binom_inv(args, ctx),
            Func::NegBinomDist => statistics_extra::negbinom_dist(args, ctx),
            Func::NegBinomDistOld => statistics_extra::negbinomdist(args, ctx),
            Func::HypGeomDist => statistics_extra::hypgeom_dist(args, ctx),
            Func::HypGeomDistOld => statistics_extra::hypgeomdist(args, ctx),
            Func::PoissonDist => statistics_extra::poisson_dist(args, ctx),
            Func::ExponDist => statistics_extra::expon_dist(args, ctx),
            Func::WeibullDist => statistics_extra::weibull_dist(args, ctx),
            Func::Fisher => statistics_extra::fisher(args, ctx),
            Func::FisherInv => statistics_extra::fisherinv(args, ctx),
            Func::Standardize => statistics_extra::standardize(args, ctx),
            Func::Permut => statistics_extra::permut(args, ctx),
            Func::Permutationa => statistics_extra::permutationa(args, ctx),
            Func::Steyx => statistics_extra::steyx(args, ctx),
            Func::SkewP => statistics_extra::skew_p(args, ctx),
            Func::VarA => statistics_extra::vara(args, ctx),
            Func::VarPA => statistics_extra::varpa(args, ctx),
            Func::StdevPA => statistics_extra::stdevpa(args, ctx),
            Func::PercentileExc => statistics_extra::percentile_exc_fn(args, ctx),
            Func::QuartileExc => statistics_extra::quartile_exc(args, ctx),
            Func::PercentRankInc => statistics_extra::percentrank_inc(args, ctx),
            Func::PercentRankExc => statistics_extra::percentrank_exc(args, ctx),
            Func::Prob => statistics_extra::prob(args, ctx),
            Func::ZTest => statistics_extra::z_test(args, ctx),
            Func::Bin2Dec => engineering::bin2dec(args, ctx),
            Func::Bin2Hex => engineering::bin2hex(args, ctx),
            Func::Bin2Oct => engineering::bin2oct(args, ctx),
            Func::Dec2Bin => engineering::dec2bin(args, ctx),
            Func::Dec2Hex => engineering::dec2hex(args, ctx),
            Func::Dec2Oct => engineering::dec2oct(args, ctx),
            Func::Hex2Bin => engineering::hex2bin(args, ctx),
            Func::Hex2Dec => engineering::hex2dec(args, ctx),
            Func::Hex2Oct => engineering::hex2oct(args, ctx),
            Func::Oct2Bin => engineering::oct2bin(args, ctx),
            Func::Oct2Dec => engineering::oct2dec(args, ctx),
            Func::Oct2Hex => engineering::oct2hex(args, ctx),
            Func::BitAnd => engineering::bitand(args, ctx),
            Func::BitOr => engineering::bitor(args, ctx),
            Func::BitXor => engineering::bitxor(args, ctx),
            Func::BitLshift => engineering::bitlshift(args, ctx),
            Func::BitRshift => engineering::bitrshift(args, ctx),
            Func::Delta => engineering::delta(args, ctx),
            Func::GeStep => engineering::gestep(args, ctx),
            Func::Complex => engineering::complex(args, ctx),
            Func::ImAbs => engineering::imabs(args, ctx),
            Func::Imaginary => engineering::imaginary(args, ctx),
            Func::ImArgument => engineering::imargument(args, ctx),
            Func::ImConjugate => engineering::imconjugate(args, ctx),
            Func::ImCos => engineering::imcos(args, ctx),
            Func::ImCosh => engineering::imcosh(args, ctx),
            Func::ImCot => engineering::imcot(args, ctx),
            Func::ImCsc => engineering::imcsc(args, ctx),
            Func::ImCsch => engineering::imcsch(args, ctx),
            Func::ImDiv => engineering::imdiv(args, ctx),
            Func::ImExp => engineering::imexp(args, ctx),
            Func::ImLn => engineering::imln(args, ctx),
            Func::ImLog10 => engineering::imlog10(args, ctx),
            Func::ImLog2 => engineering::imlog2(args, ctx),
            Func::ImPower => engineering::impower(args, ctx),
            Func::ImProduct => engineering::improduct(args, ctx),
            Func::ImReal => engineering::imreal(args, ctx),
            Func::ImSec => engineering::imsec(args, ctx),
            Func::ImSech => engineering::imsech(args, ctx),
            Func::ImSin => engineering::imsin(args, ctx),
            Func::ImSinh => engineering::imsinh(args, ctx),
            Func::ImSqrt => engineering::imsqrt(args, ctx),
            Func::ImSub => engineering::imsub(args, ctx),
            Func::ImSum => engineering::imsum(args, ctx),
            Func::ImTan => engineering::imtan(args, ctx),
            Func::BesselI => engineering::besseli(args, ctx),
            Func::BesselJ => engineering::besselj(args, ctx),
            Func::BesselK => engineering::besselk(args, ctx),
            Func::BesselY => engineering::bessely(args, ctx),
            Func::If => logical::if_(args, ctx),
            Func::IfError => logical::iferror(args, ctx),
            Func::IfNa => logical::ifna(args, ctx),
            Func::Ifs => logical::ifs(args, ctx),
            Func::Switch => logical::switch(args, ctx),
            Func::And => logical::and(args, ctx),
            Func::Or => logical::or(args, ctx),
            Func::Not => logical::not(args, ctx),
            Func::Xor => logical::xor(args, ctx),
            Func::True => logical::constant(args, true),
            Func::False => logical::constant(args, false),
            Func::Vlookup => lookups::vlookup(args, ctx),
            Func::Hlookup => lookups::hlookup(args, ctx),
            Func::Index => lookups::index(args, ctx),
            Func::Offset => lookups::offset(args, ctx),
            Func::Match => lookups::match_(args, ctx),
            Func::Xlookup => lookups::xlookup(args, ctx),
            Func::XMatch => lookups::xmatch(args, ctx),
            Func::Subtotal => stats::subtotal(args, ctx),
            Func::Aggregate => stats::aggregate(args, ctx),
            Func::Lookup => lookups::lookup_fn(args, ctx),
            Func::Indirect => lookups::indirect(args, ctx),
            Func::Choose => lookups::choose(args, ctx),
            Func::Row => lookups::row(args, ctx),
            Func::Column => lookups::column(args, ctx),
            Func::Rows => lookups::rows(args, ctx),
            Func::Columns => lookups::columns(args, ctx),
            Func::Areas => lookups::areas(args, ctx),
            Func::Transpose => lookups::transpose(args, ctx),
            Func::IsBlank => info::isblank(args, ctx),
            Func::IsNumber => info::isnumber(args, ctx),
            Func::IsText => info::istext(args, ctx),
            Func::IsLogical => info::islogical(args, ctx),
            Func::IsError => info::iserror(args, ctx),
            Func::IsErr => info::iserr(args, ctx),
            Func::IsNa => info::isna(args, ctx),
            Func::IsEven => info::iseven(args, ctx),
            Func::IsOdd => info::isodd(args, ctx),
            Func::Na => info::na(args, ctx),
            Func::N => info::n(args, ctx),
            Func::ErrorType => info_extra::error_type(args, ctx),
            Func::Info => info_extra::info(args, ctx),
            Func::IsFormula => info_extra::isformula(args, ctx),
            Func::IsNonText => info_extra::isnontext(args, ctx),
            Func::IsOmitted => info_extra::isomitted(args, ctx),
            Func::IsRef => info_extra::isref(args, ctx),
            Func::Sheet => info_extra::sheet(args, ctx),
            Func::Sheets => info_extra::sheets(args, ctx),
            Func::Type => info_extra::type_(args, ctx),
            Func::Unichar => text_extra::unichar(args, ctx),
            Func::Unicode => text_extra::unicode(args, ctx),
            Func::Dollar => text_extra::dollar(args, ctx),
            Func::ValueToText => text_extra::valuetotext(args, ctx),
            Func::ArrayToText => text_extra::arraytotext(args, ctx),
            Func::Asc => text_extra::asc(args, ctx),
            Func::Jis => text_extra::jis(args, ctx),
            Func::BahtText => text_extra::bahttext(args, ctx),
            Func::Phonetic => text_extra::phonetic(args, ctx),
            Func::EncodeUrl => text_extra::encodeurl(args, ctx),
            Func::LongText => text_extra::longtext(args, ctx),
            Func::DAverage => database::daverage(args, ctx),
            Func::DCount => database::dcount(args, ctx),
            Func::DCountA => database::dcounta(args, ctx),
            Func::DGet => database::dget(args, ctx),
            Func::DMax => database::dmax(args, ctx),
            Func::DMin => database::dmin(args, ctx),
            Func::DProduct => database::dproduct(args, ctx),
            Func::DStdev => database::dstdev(args, ctx),
            Func::DStdevP => database::dstdevp(args, ctx),
            Func::DSum => database::dsum(args, ctx),
            Func::DVar => database::dvar(args, ctx),
            Func::DVarP => database::dvarp(args, ctx),
            Func::Union => err(ErrorValue::Value),
        }
    }
}

/// what one argument contributes, and whether it came from the sheet: a
/// reference lends its own cells, anything else the block it evaluates to, so
/// `{1;2;3}` reads like `A1:A3`. a lone computed value still counts as typed
/// into the call, where excel coerces instead of skipping.
pub(crate) fn argument_cells(
    arg: &Expr,
    ctx: &EvalContext<'_>,
) -> Result<(Vec<CellValue>, bool), ErrorValue> {
    if let Some(areas) = union_areas(arg, ctx) {
        return Ok((area_cells(&areas?, ctx)?, true));
    }
    if let Some(area) = as_area(arg, ctx) {
        return Ok((area_cells(&[area], ctx)?, true));
    }
    match crate::array::evaluate_array(arg, ctx) {
        crate::array::Value::Array(array) => Ok((array.into_values(), true)),
        value => {
            let cells = value.into_array().into_values();
            let from_sheet = cells.len() > 1;
            Ok((cells, from_sheet))
        }
    }
}

fn area_cells(areas: &[Area], ctx: &EvalContext<'_>) -> Result<Vec<CellValue>, ErrorValue> {
    let mut cells = Vec::new();
    for area in areas {
        for cell in area.values_ref(ctx)? {
            if !ctx.keep_text(&cell) {
                return Err(ErrorValue::Num);
            }
            cells.push(cell.into_owned());
        }
    }
    Ok(cells)
}

/// like [`collect_numbers`], but a computed block contributes every numeric
/// cell instead of only its first, so `MEDIAN(IF(..))` sees the whole block.
pub(crate) fn collect_numbers_deep(
    args: &[Expr],
    ctx: &EvalContext<'_>,
) -> Result<Vec<f64>, ErrorValue> {
    let mut nums = Vec::new();
    for arg in args {
        if omitted(arg) {
            nums.push(0.0);
            continue;
        }
        let (cells, from_sheet) = argument_cells(arg, ctx)?;
        for value in cells {
            if from_sheet {
                push_reference_number(&mut nums, &value)?;
                continue;
            }
            match value {
                CellValue::Number { value } => nums.push(value),
                CellValue::Bool { value } => nums.push(if value { 1.0 } else { 0.0 }),
                CellValue::Empty => {}
                CellValue::Text { value } => match ctx.parse_number(&value) {
                    Some(n) => nums.push(n),
                    None => return Err(ErrorValue::Value),
                },
                CellValue::Error { value } => return Err(value),
            }
        }
    }
    Ok(nums)
}

/// the values the `-A` aggregates see: text counts as zero and logicals as
/// one or zero, where the plain forms skip both. blanks are still skipped,
/// and text typed straight into the call must still be a number.
pub(crate) fn collect_numbers_anytype(
    args: &[Expr],
    ctx: &EvalContext<'_>,
) -> Result<Vec<f64>, ErrorValue> {
    let mut nums = Vec::new();
    for arg in args {
        if omitted(arg) {
            nums.push(0.0);
            continue;
        }
        let (cells, from_sheet) = argument_cells(arg, ctx)?;
        for value in cells {
            match value {
                CellValue::Number { value } => nums.push(value),
                CellValue::Bool { value } => nums.push(if value { 1.0 } else { 0.0 }),
                CellValue::Error { value } => return Err(value),
                CellValue::Empty => {}
                CellValue::Text { .. } if from_sheet => nums.push(0.0),
                CellValue::Text { value } => match ctx.parse_number(&value) {
                    Some(n) => nums.push(n),
                    None => return Err(ErrorValue::Value),
                },
            }
        }
    }
    Ok(nums)
}

/// collect numbers for aggregation: referenced cells contribute only numeric
/// values, literal/computed arguments coerce, errors propagate. an omitted
/// argument, as in `AVERAGE(1,)`, is a zero to excel in all three forms.
pub(crate) fn collect_numbers(
    args: &[Expr],
    ctx: &EvalContext<'_>,
) -> Result<Vec<f64>, ErrorValue> {
    let mut nums = Vec::new();
    for arg in args {
        if omitted(arg) {
            nums.push(0.0);
            continue;
        }
        if let Some(areas) = union_areas(arg, ctx) {
            for area in areas? {
                for value in area.values_ref(ctx)? {
                    push_reference_number(&mut nums, &value)?;
                }
            }
            continue;
        }
        match as_area(arg, ctx) {
            Some(area) => {
                for value in area.values_ref(ctx)? {
                    push_reference_number(&mut nums, &value)?;
                }
            }
            None => match crate::array::evaluate_array(arg, ctx) {
                crate::array::Value::Array(array) => {
                    for row in 0..array.rows() {
                        for col in 0..array.cols() {
                            push_reference_number(&mut nums, &array.at(row, col))?;
                        }
                    }
                }
                value => match value.into_scalar() {
                    CellValue::Number { value } => nums.push(value),
                    CellValue::Bool { value } => nums.push(if value { 1.0 } else { 0.0 }),
                    CellValue::Empty => {}
                    CellValue::Text { value } => match ctx.parse_number(&value) {
                        Some(n) => nums.push(n),
                        None => return Err(ErrorValue::Value),
                    },
                    CellValue::Error { value } => return Err(value),
                },
            },
        }
    }
    Ok(nums)
}

/// a referenced cell contributes to aggregation only when numeric; errors
/// propagate, text/bool/blank are silently skipped.
fn push_reference_number(nums: &mut Vec<f64>, v: &CellValue) -> Result<(), ErrorValue> {
    match v {
        CellValue::Number { value } => nums.push(*value),
        CellValue::Error { value } => return Err(*value),
        _ => {}
    }
    Ok(())
}

/// whether an argument was written as a gap, as in `OFFSET(a,,,n,)`. excel
/// reads those as absent, not as zero, but for the numbers of an aggregate.
pub(crate) fn omitted(arg: &Expr) -> bool {
    matches!(arg, Expr::Literal(CellValue::Empty))
}

/// evaluate one argument and coerce it to a number, propagating errors.
pub(crate) fn nth_number(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    i: usize,
) -> Result<f64, ErrorValue> {
    coerce_number(&evaluate(&args[i], ctx), ctx)
}

/// an argument as a number, reading text that spells a date, a time or both as
/// its serial the way excel does anywhere a number is wanted.
pub(crate) fn coerce_number(value: &CellValue, ctx: &EvalContext<'_>) -> Result<f64, ErrorValue> {
    match (ctx.number(value), value) {
        (Err(ErrorValue::Value), CellValue::Text { value }) => {
            let date = || datetime::parse_date_text(value, ctx).map(|serial| serial as f64);
            let serial = datetime::moment_text(value, ctx).or_else(date);
            serial.ok_or(ErrorValue::Value)
        }
        (result, _) => result,
    }
}

/// evaluate one argument, coerce to a number, truncate toward zero.
pub(crate) fn nth_int(args: &[Expr], ctx: &EvalContext<'_>, i: usize) -> Result<i64, ErrorValue> {
    Ok(nth_number(args, ctx, i)?.trunc() as i64)
}

/// like [`nth_int`], but a computed index that scalar evaluation cannot read
/// is retried in array mode. the reference builtins resolve inside array
/// formulas too, where `MATCH(0,LEN(range),0)` only means anything
/// elementwise. a reference argument keeps its scalar answer, the implicit
/// intersection a scalar formula reads, never a silent first-cell read.
pub(crate) fn nth_int_lifted(
    args: &[Expr],
    ctx: &EvalContext<'_>,
    i: usize,
) -> Result<i64, ErrorValue> {
    let scalar = match nth_number(args, ctx, i) {
        Ok(value) => return Ok(value.trunc() as i64),
        Err(error) => error,
    };
    if as_area(&args[i], ctx).is_some() {
        return Err(scalar);
    }
    let value = crate::array::evaluate_array(&args[i], ctx).into_scalar();
    ctx.number(&value)
        .map(|value| value.trunc() as i64)
        .map_err(|_| scalar)
}

/// finalize a computed float: non-finite results become `#NUM!`.
pub(crate) fn finite(x: f64) -> CellValue {
    if x.is_finite() {
        num(x)
    } else {
        err(ErrorValue::Num)
    }
}

#[cfg(test)]
mod tests {
    use super::{
        Func, UNCOMPUTABLE, UNION_NAME, may_call_uncomputable, resolve, unanswerable, uncomputable,
    };

    #[test]
    fn formula_text_filters_for_uncomputable_calls() {
        for formula in [
            "IFERROR(_xlfn.WEBSERVICE(A1),0)",
            "cubevalue(\"c\",A1)",
            "_xll.Quote(1)",
            "_XLUDF.mine()",
            "_xlfn.WEBSERVICE (\"x\")",
            "RTD\t\r\n(\"x\",,\"y\")",
        ] {
            assert!(may_call_uncomputable(formula), "{formula}");
        }
        for formula in [
            "SUM(A1:A3)",
            "WEBSERVICES",
            "A1&\"RTD\"",
            "_xlfn.LET(_xlpm.x,1,_xlpm.x)",
            "LOG10 (100)",
            "\"TYPO(1)\"&'Odd (1)'!A1",
            "'it''s (1)'!A1",
            "Sales[[#This Row],[Cost (USD)]]",
        ] {
            assert!(!may_call_uncomputable(formula), "{formula}");
        }
    }

    #[test]
    fn formula_text_filters_for_unknown_calls() {
        for formula in [
            "REPRO_UNKNOWN_FUNCTION(1)",
            "IFERROR(TYPO (A1),0)",
            "_xlfn.FUTURE(1)",
            "_xlfn._xlws.FUTURE(1)",
            "MyLambda(1)",
            "\"x\"&Fünf(1)",
            "[1]!Foo(1)",
            "Sheet1!Foo(1)",
            "'Odd (1)'!Foo(1)",
            "Sales[[#This Row],[Cost]]+TYPO(1)",
        ] {
            assert!(may_call_uncomputable(formula), "{formula}");
        }
    }

    #[test]
    fn unanswerable_names_read_as_excel_shows_them() {
        for (stored, reported) in [
            ("_xlfn.WEBSERVICE", Some("WEBSERVICE")),
            ("_xll.Quote", Some("_xll.Quote")),
            ("REPRO_UNKNOWN_FUNCTION", Some("REPRO_UNKNOWN_FUNCTION")),
            ("_xlfn.FUTURE", Some("FUTURE")),
            ("_xlfn._xlws.FUTURE", Some("FUTURE")),
            ("[1]!Foo", Some("[1]!Foo")),
            ("_xlfn.LET", None),
            ("LAMBDA", None),
        ] {
            assert_eq!(unanswerable(stored).as_deref(), reported, "{stored}");
        }
    }

    #[test]
    fn uncomputable_names_resolve_through_their_stored_prefixes() {
        for name in UNCOMPUTABLE {
            assert!(resolve(name).is_none(), "{name}");
            assert_eq!(uncomputable(name).as_deref(), Some(name));
        }
        for (stored, reported) in [
            ("_xlfn.WEBSERVICE", "WEBSERVICE"),
            ("_xlfn._xlws.PY", "PY"),
            ("cubevalue", "CUBEVALUE"),
            ("register.id", "REGISTER.ID"),
            ("_xll.Quote", "_xll.Quote"),
            ("_xludf.MyFn", "_xludf.MyFn"),
        ] {
            assert_eq!(uncomputable(stored).as_deref(), Some(reported), "{stored}");
        }
        for name in ["SUM", "REPRO_UNKNOWN_FUNCTION", "_xlfn.SUM", "REGISTER"] {
            assert_eq!(uncomputable(name), None, "{name}");
        }
    }

    #[test]
    fn every_builtin_name_and_alias_resolves_to_its_variant() {
        let canonical: &[(Func, &str)] = &[
            (Func::Sum, "SUM"),
            (Func::SumIf, "SUMIF"),
            (Func::SumIfs, "SUMIFS"),
            (Func::SumProduct, "SUMPRODUCT"),
            (Func::Mmult, "MMULT"),
            (Func::Product, "PRODUCT"),
            (Func::Abs, "ABS"),
            (Func::Sign, "SIGN"),
            (Func::Round, "ROUND"),
            (Func::RoundUp, "ROUNDUP"),
            (Func::RoundDown, "ROUNDDOWN"),
            (Func::Mround, "MROUND"),
            (Func::Quotient, "QUOTIENT"),
            (Func::SeriesSum, "SERIESSUM"),
            (Func::Ceiling, "CEILING"),
            (Func::Floor, "FLOOR"),
            (Func::Acosh, "ACOSH"),
            (Func::Asinh, "ASINH"),
            (Func::Atanh, "ATANH"),
            (Func::Acot, "ACOT"),
            (Func::Acoth, "ACOTH"),
            (Func::Cot, "COT"),
            (Func::Coth, "COTH"),
            (Func::Csc, "CSC"),
            (Func::Csch, "CSCH"),
            (Func::Sec, "SEC"),
            (Func::Sech, "SECH"),
            (Func::Arabic, "ARABIC"),
            (Func::Roman, "ROMAN"),
            (Func::Base, "BASE"),
            (Func::Decimal, "DECIMAL"),
            (Func::CeilingMath, "CEILING.MATH"),
            (Func::CeilingPrecise, "CEILING.PRECISE"),
            (Func::FloorMath, "FLOOR.MATH"),
            (Func::FloorPrecise, "FLOOR.PRECISE"),
            (Func::Combina, "COMBINA"),
            (Func::FactDouble, "FACTDOUBLE"),
            (Func::Multinomial, "MULTINOMIAL"),
            (Func::SqrtPi, "SQRTPI"),
            (Func::SumX2My2, "SUMX2MY2"),
            (Func::SumX2Py2, "SUMX2PY2"),
            (Func::SumXMy2, "SUMXMY2"),
            (Func::Mdeterm, "MDETERM"),
            (Func::PercentOf, "PERCENTOF"),
            (Func::Days360, "DAYS360"),
            (Func::Int, "INT"),
            (Func::Trunc, "TRUNC"),
            (Func::Mod, "MOD"),
            (Func::Power, "POWER"),
            (Func::Sqrt, "SQRT"),
            (Func::Exp, "EXP"),
            (Func::Ln, "LN"),
            (Func::Log, "LOG"),
            (Func::Log10, "LOG10"),
            (Func::Pi, "PI"),
            (Func::Tanh, "TANH"),
            (Func::Randbetween, "RANDBETWEEN"),
            (Func::Rand, "RAND"),
            (Func::Forecast, "FORECAST"),
            (Func::EuroConvert, "EUROCONVERT"),
            (Func::Gcd, "GCD"),
            (Func::Lcm, "LCM"),
            (Func::Even, "EVEN"),
            (Func::Odd, "ODD"),
            (Func::Fact, "FACT"),
            (Func::Combin, "COMBIN"),
            (Func::Fixed, "FIXED"),
            (Func::Average, "AVERAGE"),
            (Func::Count, "COUNT"),
            (Func::CountA, "COUNTA"),
            (Func::CountBlank, "COUNTBLANK"),
            (Func::CountIf, "COUNTIF"),
            (Func::CountIfs, "COUNTIFS"),
            (Func::AverageIf, "AVERAGEIF"),
            (Func::AverageIfs, "AVERAGEIFS"),
            (Func::MaxIfs, "MAXIFS"),
            (Func::MinIfs, "MINIFS"),
            (Func::Min, "MIN"),
            (Func::Max, "MAX"),
            (Func::Median, "MEDIAN"),
            (Func::Mode, "MODE"),
            (Func::StdevS, "STDEV"),
            (Func::StdevP, "STDEVP"),
            (Func::VarS, "VAR"),
            (Func::VarP, "VARP"),
            (Func::Large, "LARGE"),
            (Func::Small, "SMALL"),
            (Func::Rank, "RANK"),
            (Func::RankAvg, "RANK.AVG"),
            (Func::AverageA, "AVERAGEA"),
            (Func::MaxA, "MAXA"),
            (Func::MinA, "MINA"),
            (Func::StdevA, "STDEVA"),
            (Func::GeoMean, "GEOMEAN"),
            (Func::HarMean, "HARMEAN"),
            (Func::AveDev, "AVEDEV"),
            (Func::DevSq, "DEVSQ"),
            (Func::Skew, "SKEW"),
            (Func::Kurt, "KURT"),
            (Func::TrimMean, "TRIMMEAN"),
            (Func::SumSq, "SUMSQ"),
            (Func::Len, "LEN"),
            (Func::Left, "LEFT"),
            (Func::Right, "RIGHT"),
            (Func::Mid, "MID"),
            (Func::Find, "FIND"),
            (Func::Search, "SEARCH"),
            (Func::Substitute, "SUBSTITUTE"),
            (Func::Replace, "REPLACE"),
            (Func::Trim, "TRIM"),
            (Func::Upper, "UPPER"),
            (Func::Lower, "LOWER"),
            (Func::Proper, "PROPER"),
            (Func::Clean, "CLEAN"),
            (Func::Rept, "REPT"),
            (Func::Exact, "EXACT"),
            (Func::T, "T"),
            (Func::Char, "CHAR"),
            (Func::Code, "CODE"),
            (Func::Value, "VALUE"),
            (Func::NumberValue, "NUMBERVALUE"),
            (Func::Text, "TEXT"),
            (Func::TextJoin, "TEXTJOIN"),
            (Func::Concat, "CONCATENATE"),
            (Func::Date, "DATE"),
            (Func::Year, "YEAR"),
            (Func::Month, "MONTH"),
            (Func::Day, "DAY"),
            (Func::Weekday, "WEEKDAY"),
            (Func::Edate, "EDATE"),
            (Func::Eomonth, "EOMONTH"),
            (Func::Today, "TODAY"),
            (Func::Now, "NOW"),
            (Func::Hour, "HOUR"),
            (Func::Minute, "MINUTE"),
            (Func::Second, "SECOND"),
            (Func::Time, "TIME"),
            (Func::DateDif, "DATEDIF"),
            (Func::DateValue, "DATEVALUE"),
            (Func::Days, "DAYS"),
            (Func::TimeValue, "TIMEVALUE"),
            (Func::YearFrac, "YEARFRAC"),
            (Func::WorkdayIntl, "WORKDAY.INTL"),
            (Func::Convert, "CONVERT"),
            (Func::FormulaText, "FORMULATEXT"),
            (Func::Networkdays, "NETWORKDAYS"),
            (Func::NetworkdaysIntl, "NETWORKDAYS.INTL"),
            (Func::Workday, "WORKDAY"),
            (Func::Address, "ADDRESS"),
            (Func::Hyperlink, "HYPERLINK"),
            (Func::Fv, "FV"),
            (Func::Pmt, "PMT"),
            (Func::Pv, "PV"),
            (Func::Nper, "NPER"),
            (Func::Npv, "NPV"),
            (Func::Rate, "RATE"),
            (Func::Irr, "IRR"),
            (Func::Mirr, "MIRR"),
            (Func::Xnpv, "XNPV"),
            (Func::Xirr, "XIRR"),
            (Func::Ipmt, "IPMT"),
            (Func::Ppmt, "PPMT"),
            (Func::CumIpmt, "CUMIPMT"),
            (Func::CumPrinc, "CUMPRINC"),
            (Func::Ispmt, "ISPMT"),
            (Func::Db, "DB"),
            (Func::Ddb, "DDB"),
            (Func::Vdb, "VDB"),
            (Func::Sln, "SLN"),
            (Func::Syd, "SYD"),
            (Func::Effect, "EFFECT"),
            (Func::Nominal, "NOMINAL"),
            (Func::Pduration, "PDURATION"),
            (Func::Rri, "RRI"),
            (Func::FvSchedule, "FVSCHEDULE"),
            (Func::DollarDe, "DOLLARDE"),
            (Func::DollarFr, "DOLLARFR"),
            (Func::CoupDayBs, "COUPDAYBS"),
            (Func::CoupDays, "COUPDAYS"),
            (Func::CoupDaysNc, "COUPDAYSNC"),
            (Func::CoupNcd, "COUPNCD"),
            (Func::CoupNum, "COUPNUM"),
            (Func::CoupPcd, "COUPPCD"),
            (Func::AccrInt, "ACCRINT"),
            (Func::AccrIntM, "ACCRINTM"),
            (Func::Price, "PRICE"),
            (Func::PriceDisc, "PRICEDISC"),
            (Func::PriceMat, "PRICEMAT"),
            (Func::Yield, "YIELD"),
            (Func::YieldDisc, "YIELDDISC"),
            (Func::YieldMat, "YIELDMAT"),
            (Func::Disc, "DISC"),
            (Func::IntRate, "INTRATE"),
            (Func::Received, "RECEIVED"),
            (Func::Duration, "DURATION"),
            (Func::MDuration, "MDURATION"),
            (Func::TbillEq, "TBILLEQ"),
            (Func::TbillPrice, "TBILLPRICE"),
            (Func::TbillYield, "TBILLYIELD"),
            (Func::OddFPrice, "ODDFPRICE"),
            (Func::OddFYield, "ODDFYIELD"),
            (Func::OddLPrice, "ODDLPRICE"),
            (Func::OddLYield, "ODDLYIELD"),
            (Func::AmorDegrc, "AMORDEGRC"),
            (Func::AmorLinc, "AMORLINC"),
            (Func::Rsq, "RSQ"),
            (Func::NormDist, "NORM.DIST"),
            (Func::Cell, "CELL"),
            (Func::Gamma, "GAMMA"),
            (Func::GammaLn, "GAMMALN"),
            (Func::GammaDist, "GAMMA.DIST"),
            (Func::GammaInv, "GAMMA.INV"),
            (Func::BetaDist, "BETA.DIST"),
            (Func::BetaDistOld, "BETADIST"),
            (Func::BetaInv, "BETA.INV"),
            (Func::Erf, "ERF"),
            (Func::ErfPrecise, "ERF.PRECISE"),
            (Func::Erfc, "ERFC"),
            (Func::NormInv, "NORM.INV"),
            (Func::NormSDist, "NORM.S.DIST"),
            (Func::NormSDistOld, "NORMSDIST"),
            (Func::NormSInv, "NORM.S.INV"),
            (Func::Phi, "PHI"),
            (Func::Gauss, "GAUSS"),
            (Func::LogNormDist, "LOGNORM.DIST"),
            (Func::LogNormDistOld, "LOGNORMDIST"),
            (Func::LogNormInv, "LOGNORM.INV"),
            (Func::ChisqDist, "CHISQ.DIST"),
            (Func::ChisqDistRt, "CHISQ.DIST.RT"),
            (Func::ChisqInv, "CHISQ.INV"),
            (Func::ChisqInvRt, "CHISQ.INV.RT"),
            (Func::ChisqTest, "CHISQ.TEST"),
            (Func::TDist, "T.DIST"),
            (Func::TDistRt, "T.DIST.RT"),
            (Func::TDist2T, "T.DIST.2T"),
            (Func::TDistOld, "TDIST"),
            (Func::TInv, "T.INV"),
            (Func::TInv2T, "T.INV.2T"),
            (Func::TTest, "T.TEST"),
            (Func::FDist, "F.DIST"),
            (Func::FDistRt, "F.DIST.RT"),
            (Func::FInv, "F.INV"),
            (Func::FInvRt, "F.INV.RT"),
            (Func::FTest, "F.TEST"),
            (Func::ConfidenceNorm, "CONFIDENCE.NORM"),
            (Func::ConfidenceT, "CONFIDENCE.T"),
            (Func::BinomDist, "BINOM.DIST"),
            (Func::BinomDistRange, "BINOM.DIST.RANGE"),
            (Func::BinomInv, "BINOM.INV"),
            (Func::NegBinomDist, "NEGBINOM.DIST"),
            (Func::NegBinomDistOld, "NEGBINOMDIST"),
            (Func::HypGeomDist, "HYPGEOM.DIST"),
            (Func::HypGeomDistOld, "HYPGEOMDIST"),
            (Func::PoissonDist, "POISSON.DIST"),
            (Func::ExponDist, "EXPON.DIST"),
            (Func::WeibullDist, "WEIBULL.DIST"),
            (Func::Fisher, "FISHER"),
            (Func::FisherInv, "FISHERINV"),
            (Func::Standardize, "STANDARDIZE"),
            (Func::Permut, "PERMUT"),
            (Func::Permutationa, "PERMUTATIONA"),
            (Func::Steyx, "STEYX"),
            (Func::SkewP, "SKEW.P"),
            (Func::VarA, "VARA"),
            (Func::VarPA, "VARPA"),
            (Func::StdevPA, "STDEVPA"),
            (Func::PercentileExc, "PERCENTILE.EXC"),
            (Func::QuartileExc, "QUARTILE.EXC"),
            (Func::PercentRankInc, "PERCENTRANK.INC"),
            (Func::PercentRankExc, "PERCENTRANK.EXC"),
            (Func::Prob, "PROB"),
            (Func::ZTest, "Z.TEST"),
            (Func::Bin2Dec, "BIN2DEC"),
            (Func::Bin2Hex, "BIN2HEX"),
            (Func::Bin2Oct, "BIN2OCT"),
            (Func::Dec2Bin, "DEC2BIN"),
            (Func::Dec2Hex, "DEC2HEX"),
            (Func::Dec2Oct, "DEC2OCT"),
            (Func::Hex2Bin, "HEX2BIN"),
            (Func::Hex2Dec, "HEX2DEC"),
            (Func::Hex2Oct, "HEX2OCT"),
            (Func::Oct2Bin, "OCT2BIN"),
            (Func::Oct2Dec, "OCT2DEC"),
            (Func::Oct2Hex, "OCT2HEX"),
            (Func::BitAnd, "BITAND"),
            (Func::BitOr, "BITOR"),
            (Func::BitXor, "BITXOR"),
            (Func::BitLshift, "BITLSHIFT"),
            (Func::BitRshift, "BITRSHIFT"),
            (Func::Delta, "DELTA"),
            (Func::GeStep, "GESTEP"),
            (Func::Complex, "COMPLEX"),
            (Func::ImAbs, "IMABS"),
            (Func::Imaginary, "IMAGINARY"),
            (Func::ImArgument, "IMARGUMENT"),
            (Func::ImConjugate, "IMCONJUGATE"),
            (Func::ImCos, "IMCOS"),
            (Func::ImCosh, "IMCOSH"),
            (Func::ImCot, "IMCOT"),
            (Func::ImCsc, "IMCSC"),
            (Func::ImCsch, "IMCSCH"),
            (Func::ImDiv, "IMDIV"),
            (Func::ImExp, "IMEXP"),
            (Func::ImLn, "IMLN"),
            (Func::ImLog10, "IMLOG10"),
            (Func::ImLog2, "IMLOG2"),
            (Func::ImPower, "IMPOWER"),
            (Func::ImProduct, "IMPRODUCT"),
            (Func::ImReal, "IMREAL"),
            (Func::ImSec, "IMSEC"),
            (Func::ImSech, "IMSECH"),
            (Func::ImSin, "IMSIN"),
            (Func::ImSinh, "IMSINH"),
            (Func::ImSqrt, "IMSQRT"),
            (Func::ImSub, "IMSUB"),
            (Func::ImSum, "IMSUM"),
            (Func::ImTan, "IMTAN"),
            (Func::BesselI, "BESSELI"),
            (Func::BesselJ, "BESSELJ"),
            (Func::BesselK, "BESSELK"),
            (Func::BesselY, "BESSELY"),
            (Func::If, "IF"),
            (Func::IfError, "IFERROR"),
            (Func::IfNa, "IFNA"),
            (Func::Ifs, "IFS"),
            (Func::Switch, "SWITCH"),
            (Func::And, "AND"),
            (Func::Or, "OR"),
            (Func::Not, "NOT"),
            (Func::Xor, "XOR"),
            (Func::Vlookup, "VLOOKUP"),
            (Func::Hlookup, "HLOOKUP"),
            (Func::Index, "INDEX"),
            (Func::Offset, "OFFSET"),
            (Func::Match, "MATCH"),
            (Func::Xlookup, "XLOOKUP"),
            (Func::Lookup, "LOOKUP"),
            (Func::Indirect, "INDIRECT"),
            (Func::Choose, "CHOOSE"),
            (Func::Row, "ROW"),
            (Func::Column, "COLUMN"),
            (Func::Rows, "ROWS"),
            (Func::Columns, "COLUMNS"),
            (Func::Areas, "AREAS"),
            (Func::Transpose, "TRANSPOSE"),
            (Func::IsBlank, "ISBLANK"),
            (Func::IsNumber, "ISNUMBER"),
            (Func::IsText, "ISTEXT"),
            (Func::IsLogical, "ISLOGICAL"),
            (Func::IsError, "ISERROR"),
            (Func::IsErr, "ISERR"),
            (Func::IsNa, "ISNA"),
            (Func::IsEven, "ISEVEN"),
            (Func::IsOdd, "ISODD"),
            (Func::Na, "NA"),
            (Func::N, "N"),
            (Func::ErrorType, "ERROR.TYPE"),
            (Func::Info, "INFO"),
            (Func::IsFormula, "ISFORMULA"),
            (Func::IsNonText, "ISNONTEXT"),
            (Func::IsOmitted, "ISOMITTED"),
            (Func::IsRef, "ISREF"),
            (Func::Sheet, "SHEET"),
            (Func::Sheets, "SHEETS"),
            (Func::Type, "TYPE"),
            (Func::Unichar, "UNICHAR"),
            (Func::Unicode, "UNICODE"),
            (Func::Dollar, "DOLLAR"),
            (Func::ValueToText, "VALUETOTEXT"),
            (Func::ArrayToText, "ARRAYTOTEXT"),
            (Func::Asc, "ASC"),
            (Func::Jis, "JIS"),
            (Func::BahtText, "BAHTTEXT"),
            (Func::Phonetic, "PHONETIC"),
            (Func::EncodeUrl, "ENCODEURL"),
            (Func::LongText, "_LONGTEXT"),
            (Func::DAverage, "DAVERAGE"),
            (Func::DCount, "DCOUNT"),
            (Func::DCountA, "DCOUNTA"),
            (Func::DGet, "DGET"),
            (Func::DMax, "DMAX"),
            (Func::DMin, "DMIN"),
            (Func::DProduct, "DPRODUCT"),
            (Func::DStdev, "DSTDEV"),
            (Func::DStdevP, "DSTDEVP"),
            (Func::DSum, "DSUM"),
            (Func::DVar, "DVAR"),
            (Func::DVarP, "DVARP"),
            (Func::Union, UNION_NAME),
        ];
        for &(func, name) in canonical {
            assert_eq!(resolve(name), Some(func), "{name}");
            assert_eq!(resolve(&name.to_ascii_lowercase()), Some(func), "{name}");
        }
        let aliases: &[(&str, Func)] = &[
            ("MODE.SNGL", Func::Mode),
            ("STDEV.S", Func::StdevS),
            ("STDEV.P", Func::StdevP),
            ("VAR.S", Func::VarS),
            ("VAR.P", Func::VarP),
            ("RANK.EQ", Func::Rank),
            ("FORECAST.LINEAR", Func::Forecast),
            ("CONCAT", Func::Concat),
            ("NORMDIST", Func::NormDist),
            ("DBCS", Func::Jis),
            ("LENB", Func::Len),
            ("LEFTB", Func::Left),
            ("RIGHTB", Func::Right),
            ("MIDB", Func::Mid),
            ("FINDB", Func::Find),
            ("SEARCHB", Func::Search),
            ("REPLACEB", Func::Replace),
            ("_xlfn._LONGTEXT", Func::LongText),
            ("GAMMALN.PRECISE", Func::GammaLn),
            ("GAMMADIST", Func::GammaDist),
            ("GAMMAINV", Func::GammaInv),
            ("BETAINV", Func::BetaInv),
            ("ERFC.PRECISE", Func::Erfc),
            ("NORMINV", Func::NormInv),
            ("NORMSINV", Func::NormSInv),
            ("CHIDIST", Func::ChisqDistRt),
            ("CHIINV", Func::ChisqInvRt),
            ("CHITEST", Func::ChisqTest),
            ("TINV", Func::TInv2T),
            ("TTEST", Func::TTest),
            ("FDIST", Func::FDistRt),
            ("FINV", Func::FInvRt),
            ("FTEST", Func::FTest),
            ("CONFIDENCE", Func::ConfidenceNorm),
            ("LOGNORMDIST", Func::LogNormDistOld),
            ("LOGINV", Func::LogNormInv),
            ("BINOMDIST", Func::BinomDist),
            ("CRITBINOM", Func::BinomInv),
            ("POISSON", Func::PoissonDist),
            ("EXPONDIST", Func::ExponDist),
            ("WEIBULL", Func::WeibullDist),
            ("PERCENTRANK", Func::PercentRankInc),
            ("ZTEST", Func::ZTest),
            ("PEARSON", Func::Correl),
            ("ISO.CEILING", Func::CeilingPrecise),
        ];
        for &(name, func) in aliases {
            assert_eq!(resolve(name), Some(func), "{name}");
        }
    }
}
