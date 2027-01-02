//! The methods of this crate as its source has them.

use std::collections::BTreeSet;
use std::path::Path;

/// The text at `path`, with the line ends it has in the repository.
fn text(path: &Path) -> String {
    let text = std::fs::read_to_string(path).unwrap();
    text.replace("\r\n", "\n")
}

/// The Rust files under `folder`, and in the folders in it if `deep`.
pub fn sources(folder: &Path, deep: bool) -> Vec<String> {
    let mut all = Vec::new();
    for entry in std::fs::read_dir(folder).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() && deep {
            all.extend(sources(&path, deep));
        } else if path.extension().is_some_and(|end| end == "rs") {
            all.push(text(&path));
        }
    }
    all
}

/// The methods of a format that take a request, with those of the feature `raster` or without.
pub fn methods(format: &str, raster: bool) -> BTreeSet<String> {
    let folder = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("src")
        .join(format);
    let start = text(&folder.join("mod.rs"));
    let gated = start.split("#[cfg(feature = \"raster\")]\nmod ").skip(1);
    let gated = gated.map(|rest| {
        folder
            .join(rest.split(';').next().unwrap())
            .with_extension("rs")
    });
    let gated: Vec<_> = gated.map(|path| text(&path)).collect();
    assert!(gated.len() > 3);
    let mut texts = sources(&folder, false);
    texts.retain(|text| raster || !gated.contains(text));
    let owner = match format {
        "docx" => "DocxAgentDocument",
        "xlsx" => "XlsxAgentWorkbook",
        _ => "PptxAgentPresentation",
    };
    let start = format!("\nimpl {owner} {{");
    for text in sources(folder.parent().unwrap(), false) {
        let own = text.split(&start).skip(1);
        texts.extend(own.map(|rest| rest.split("\n}\n").next().unwrap().to_owned()));
    }
    let mut found = BTreeSet::new();
    for text in texts {
        for method in text.split("\n    pub fn ").skip(1) {
            let (name, rest) = method.split_once('(').unwrap();
            let arguments = rest.split(" {\n").next().unwrap();
            if ["request: ", "options: ", "edits: "]
                .iter()
                .any(|one| arguments.contains(one))
            {
                let mut words = name.split('_').map(str::to_owned);
                let first = words.next().unwrap();
                let rest = words.map(|word| word[..1].to_uppercase() + &word[1..]);
                found.insert(first + &rest.collect::<String>());
            }
        }
    }
    found
}
