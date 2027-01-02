//! The answers of this crate beside those of the npm package `@betteroffice/agents` to the same
//! calls. `tests/npm` holds the calls and its answers, and its own tests keep them exact:
//! `UPDATE_ANSWERS=1 bun test packages/agents/test/rust-crate-answers.test.ts` writes them.

use std::collections::BTreeMap;
use std::path::Path;

use betteroffice_agents::{Result, open_docx, open_pptx, open_xlsx};
use serde::de::DeserializeOwned;
use serde_json::{Value, json};

/// What `given` names of the earlier `answers`: `{ "$": "/1/matches/0/ref" }` is a place in them.
fn filled(given: &Value, answers: &Value) -> Value {
    match given {
        Value::Array(given) => given.iter().map(|one| filled(one, answers)).collect(),
        Value::Object(given) => match given.get("$").and_then(Value::as_str) {
            Some(place) => answers.pointer(place).unwrap_or(&Value::Null).clone(),
            None => json!(
                given
                    .iter()
                    .map(|(key, one)| (key, filled(one, answers)))
                    .collect::<BTreeMap<_, _>>()
            ),
        },
        _ => given.clone(),
    }
}

/// How the answers differ.
#[derive(Default)]
struct Beside {
    /// How often each object was looked at, by its path.
    objects: BTreeMap<String, usize>,
    /// How often a field was missing on the other side.
    only_npm: BTreeMap<String, usize>,
    only_here: BTreeMap<String, usize>,
    /// The names that a document gave, each with the one of the other side, both ways.
    names: [BTreeMap<String, String>; 2],
    /// What both have, with other values.
    other: Vec<String>,
}

impl Beside {
    fn look(&mut self, path: &str, npm: &Value, here: &Value) {
        let same = match (npm, here) {
            (Value::Object(npm), Value::Object(here)) => {
                *self.objects.entry(path.to_owned()).or_default() += 1;
                for (key, value) in npm {
                    let path = format!("{path}.{key}");
                    match here.get(key) {
                        Some(here) => self.look(&path, value, here),
                        None => *self.only_npm.entry(path).or_default() += 1,
                    }
                }
                for key in here.keys().filter(|key| !npm.contains_key(*key)) {
                    let path = format!("{path}.{key}");
                    *self.only_here.entry(path).or_default() += 1;
                }
                return;
            }
            (Value::Array(npm), Value::Array(here)) if npm.len() == here.len() => {
                for (npm, here) in npm.iter().zip(here) {
                    self.look(path, npm, here);
                }
                return;
            }
            // A text that begins with the sign of a name has one more of them.
            (Value::String(text), here) if text.starts_with("……") => {
                here.as_str() == text.strip_prefix('…')
            }
            (Value::String(name), here) if name.starts_with('…') => {
                let empty = here.is_null() || here.as_str() == Some("");
                !empty && (name == "…" || self.named(name, here.to_string()))
            }
            (Value::Number(npm), Value::Number(here)) => npm.as_f64() == here.as_f64(),
            _ => npm == here,
        };
        if !same {
            self.other.push(format!("{path}: {npm} | {here}"));
        }
    }

    /// Whether this document uses `here` exactly where the other one uses `name`.
    fn named(&mut self, name: &str, here: String) -> bool {
        let [to_here, to_npm] = &mut self.names;
        let known = to_here
            .entry(name.to_owned())
            .or_insert_with(|| here.clone());
        *known == here && to_npm.entry(here).or_insert_with(|| name.to_owned()) == name
    }

    /// The fields of one side. One that is missing on the other in some answers and not in all,
    /// or that its own side has not in all, ends with `?`.
    fn alone(&self, fields: &BTreeMap<String, usize>) -> Vec<String> {
        let fields = fields.iter().map(|(path, count)| {
            let object = path.rsplit_once('.').unwrap().0;
            let always = *count == self.objects[object];
            format!("{path}{}", if always { "" } else { "?" })
        });
        fields.collect()
    }
}

/// The fields that an answer has in the npm package alone, and those it has here alone, by method.
type Alone = (&'static [&'static str], &'static [&'static str]);

const TABLE_IN_WORD: Alone = (
    &[
        "list.items.table",
        "overview.capabilities",
        "overview.name",
        "overview.workflow",
        "read.runs",
        "read.table",
    ],
    &[
        "grep.matches.anchor",
        "list.items.anchor",
        "propose.changes.kind",
        "propose.stale",
        "propose.version",
        "read.anchor",
        "read.version",
    ],
);

const WORD: Alone = (
    &[
        "list.items.table?",
        "overview.capabilities",
        "overview.name",
        "overview.workflow",
        "read.runs",
        "read.table?",
        "verify.structure?",
    ],
    &[
        "grep.matches.anchor",
        "list.items.anchor",
        "listProposals.stale",
        "listProposals.staleRefs",
        "propose refused.details?",
        "propose refused.details.pointer",
        "propose.changes.kind",
        "propose.stale",
        "propose.version",
        "read.anchor",
        "read.version",
        "review.changes.kind",
        "review.stale",
        "review.version",
        "verify.lost?",
        "verify.parts?",
    ],
);

const EXCEL: Alone = (
    &[
        "grep.truncated",
        "outline.definedNames",
        "outline.items.autoFilter",
        "outline.items.dimensions",
        "outline.items.editable",
        "outline.items.metadataTruncated",
        "outline.items.nextTableOffset",
        "outline.items.tables",
        "outline.metadataTruncated",
        "outline.nextNameOffset",
        "overview.capabilities",
        "overview.name",
        "overview.workflow",
    ],
    &[
        "accept refused.details",
        "accept.changes",
        "grep.matches.anchor",
        "grep.matches.formula",
        "listProposals.staleRefs",
        "outline.items.anchor",
        "outline.items.chartCount",
        "outline.items.definedNameCount",
        "outline.items.formulaCount",
        "proposeCells refused.details",
        "proposeCells.changes.valueAfter",
        "proposeCells.staleRefs",
        "read.anchor",
        "review refused.details",
        "review.changes.valueAfter",
        "review.staleRefs",
        "verify refused.details",
    ],
);

const POWERPOINT: Alone = (
    &[
        "grep.truncated",
        "outline.ids",
        "outline.layouts",
        "outline.nextLayoutOffset",
        "outline.size",
        "outline.slides.nextShapeOffset",
        "outline.slides.shapes",
        "overview.capabilities",
        "overview.name",
        "overview.workflow",
        "propose.changes.kind?",
        "review.changes.kind?",
    ],
    &[
        "accept.changes",
        "grep.matches.anchor",
        "grep.matches.contextStart",
        "grep.matches.end",
        "list.items.anchor",
        "listProposals.staleRefs",
        "outline.slides.hasNotes",
        "outline.slides.hidden",
        "propose refused.details",
        "propose.changes.slideId?",
        "propose.staleRefs",
        "read.anchor",
        "review refused.details",
        "review.changes.slideId?",
        "review.staleRefs",
        "verify refused.details",
    ],
);

const COLUMN_IN_EXCEL: Alone = (
    &["grep.truncated"],
    &[
        "accept.changes",
        "grep.matches.anchor",
        "grep.matches.formula",
        "proposeCells.changes.valueAfter",
        "proposeCells.staleRefs",
        "read.anchor",
    ],
);

const WITHOUT_RESULTS_IN_EXCEL: Alone = (
    &[
        "grep.truncated",
        "outline.definedNames",
        "outline.items.autoFilter",
        "outline.items.dimensions",
        "outline.items.editable",
        "outline.items.metadataTruncated",
        "outline.items.nextTableOffset",
        "outline.items.tables",
        "outline.metadataTruncated",
        "outline.nextNameOffset",
    ],
    &[
        "accept.changes",
        "grep.matches.anchor",
        "grep.matches.formula",
        "outline.items.anchor",
        "outline.items.chartCount",
        "outline.items.definedNameCount",
        "outline.items.formulaCount",
        "proposeCells.changes.valueAfter",
        "proposeCells.staleRefs",
        "read.anchor",
    ],
);

const COMMENTS_IN_WORD: Alone = (&[], &[]);

const COMMENTS_IN_POWERPOINT: Alone = (
    &[
        "edit.applied",
        "edit.results",
        "overview.capabilities",
        "overview.name",
        "overview.workflow",
    ],
    &["list.items.anchor?"],
);

fn compare(format: &str, (only_npm, only_here): Alone, open: fn(&[u8]) -> Asked) {
    let own = Path::new(env!("CARGO_MANIFEST_DIR"));
    let held = std::fs::read(own.join(format!("tests/npm/{format}.json"))).unwrap();
    let held: Value = serde_json::from_slice(&held).unwrap();
    let file = own.join("../..").join(held["file"].as_str().unwrap());
    let mut ask = open(&std::fs::read(file).unwrap());
    let (mut answers, mut beside) = (json!([]), Beside::default());
    for call in held["calls"].as_array().unwrap() {
        let given = filled(&call["with"], &answers);
        let method = call["method"].as_str().unwrap();
        let answer = match ask(method, given.as_array().unwrap()) {
            Ok(answer) => answer,
            Err(error) => match error.details {
                Some(details) => json!({ "refused": error.code, "details": details }),
                None => json!({ "refused": error.code }),
            },
        };
        let refused = call["answer"].get("refused").or(answer.get("refused"));
        let path = format!("{method}{}", refused.map_or("", |_| " refused"));
        beside.look(&path, &call["answer"], &answer);
        answers.as_array_mut().unwrap().push(answer);
    }
    assert_eq!(beside.other, [""; 0]);
    let found = [&beside.only_npm, &beside.only_here].map(|fields| beside.alone(fields));
    assert_eq!(found.each_ref().map(Vec::as_slice), [only_npm, only_here]);
}

fn read<T: DeserializeOwned>(given: &[Value], at: usize) -> T {
    let given = given.get(at).cloned().unwrap_or_else(|| json!({}));
    serde_json::from_value(given).unwrap()
}

type Asked = Box<dyn FnMut(&str, &[Value]) -> Result<Value>>;

fn word_file(file: &[u8]) -> Asked {
    let mut file = open_docx(file).unwrap();
    Box::new(move |method, given| {
        let id = || given[0].as_str().unwrap();
        Ok(match method {
            "overview" => json!(file.overview(&read(given, 0))?),
            "list" => json!(file.list(&read(given, 0))?),
            "grep" => json!(file.grep(&read(given, 0))?),
            "read" => json!(file.read(id(), &read(given, 1))?),
            "propose" => json!(file.propose(read(given, 0))?),
            "listProposals" => json!(file.list_proposals()?),
            "review" => json!(file.review(id())?),
            "accept" => json!(file.accept(id(), &read(given, 1))?),
            "reject" => json!(file.reject(id())?),
            "discard" => json!(file.discard(id())?),
            "verify" => json!(file.verify(given.first().and_then(Value::as_str), &read(given, 1))?),
            _ => panic!("no method {method}"),
        })
    })
}

fn excel_file(file: &[u8]) -> Asked {
    let mut file = open_xlsx(file).unwrap();
    Box::new(move |method, given| {
        let id = || given[0].as_str().unwrap();
        Ok(match method {
            "overview" => json!(file.overview()),
            "outline" => json!(file.outline(&read(given, 0))?),
            "list" => json!(file.list(&read(given, 0))?),
            "grep" => json!(file.grep(&read(given, 0))?),
            "read" => json!(file.read(id(), &read(given, 1))?),
            "proposeCells" => json!(file.propose_cells(read(given, 0))?),
            "listProposals" => json!(file.list_proposals()?),
            "review" => json!(file.review(id())?),
            "accept" => json!(file.accept(id())?),
            "reject" => json!(file.reject(id())?),
            "discard" => json!(file.discard(id())?),
            "verify" => json!(file.verify(given.first().and_then(Value::as_str))?),
            _ => panic!("no method {method}"),
        })
    })
}

fn powerpoint_file(file: &[u8]) -> Asked {
    let mut file = open_pptx(file).unwrap();
    Box::new(move |method, given| {
        let id = || given[0].as_str().unwrap();
        Ok(match method {
            "overview" => json!(file.overview()?),
            "outline" => json!(file.outline(&read(given, 0))?),
            "list" => json!(file.list(&read(given, 0))?),
            "grep" => json!(file.grep(&read(given, 0))?),
            "read" => json!(file.read(id(), &read(given, 1))?),
            "propose" => json!(file.propose(read(given, 0))?),
            "listProposals" => json!(file.list_proposals()?),
            "review" => json!(file.review(id())?),
            "accept" => json!(file.accept(id())?),
            "reject" => json!(file.reject(id())?),
            "discard" => json!(file.discard(id())?),
            "verify" => json!(file.verify(given.first().and_then(Value::as_str))?),
            "edit" => {
                // A step of a batch there is a call of its own here.
                for step in given[0]["edits"].as_array().unwrap() {
                    let mut step = step.as_object().unwrap().clone();
                    assert_eq!(step.remove("op"), Some(json!("add_comment")));
                    file.add_comment(&serde_json::from_value(json!(step)).unwrap())?;
                }
                json!({ "version": file.presentation().version().to_string() })
            }
            _ => panic!("no method {method}"),
        })
    })
}

#[test]
fn a_wide_table_in_word() {
    compare("docx-table", TABLE_IN_WORD, word_file);
}

#[test]
fn word() {
    compare("docx", WORD, word_file);
}

#[test]
fn comments_in_word() {
    compare("docx-comments", COMMENTS_IN_WORD, word_file);
}

#[test]
fn excel() {
    compare("xlsx", EXCEL, excel_file);
}

#[test]
fn another_name_of_a_column_in_excel() {
    compare("xlsx-table", COLUMN_IN_EXCEL, excel_file);
}

#[test]
fn a_workbook_without_results() {
    compare("xlsx-no-results", WITHOUT_RESULTS_IN_EXCEL, excel_file);
}

#[test]
fn powerpoint() {
    compare("pptx", POWERPOINT, powerpoint_file);
}

#[test]
fn comments_in_powerpoint() {
    compare("pptx-comments", COMMENTS_IN_POWERPOINT, powerpoint_file);
}
