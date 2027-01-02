use super::quote::quote;
use super::{Face, Manifest, SliceFile, Slices};

fn object(fields: Vec<(&str, String)>) -> String {
    let fields = fields
        .into_iter()
        .map(|(key, value)| format!("\"{key}\": {value}"))
        .collect::<Vec<_>>();
    format!("{{\n  {}\n}}", fields.join(",\n").replace('\n', "\n  "))
}

fn array(entries: impl Iterator<Item = String>) -> String {
    let entries = entries.collect::<Vec<_>>();
    if entries.is_empty() {
        return "[]".into();
    }
    format!("[\n  {}\n]", entries.join(",\n").replace('\n', "\n  "))
}

impl Manifest {
    pub(super) fn json(&self) -> String {
        object(vec![
            ("format", self.format.to_string()),
            ("schema", self.schema.to_string()),
            ("pack", quote(&self.pack)),
            ("version", quote(&self.version)),
            ("faces", array(self.faces.iter().map(Face::json))),
        ]) + "\n"
    }
}

impl Face {
    fn json(&self) -> String {
        let mut fields = vec![
            ("file", quote(&self.file)),
            ("source", quote(&self.source)),
            ("family", quote(&self.family)),
            ("codec", quote(&self.codec)),
            ("encodedLength", self.encoded_length.to_string()),
            ("byteLength", self.byte_length.to_string()),
            ("sha256", quote(&self.sha256)),
            (
                "dict",
                self.dict.as_deref().map_or_else(|| "null".into(), quote),
            ),
        ];
        if let Some(slices) = &self.slices {
            let reference = object(vec![
                ("format", slices.format.to_string()),
                ("index", quote(&slices.index)),
                ("indexSha256", quote(&slices.index_sha256)),
            ]);
            fields.push(("slices", reference));
        }
        object(fields)
    }
}

impl Slices {
    pub(super) fn json(&self) -> String {
        object(vec![
            ("format", self.format.to_string()),
            ("skeleton", self.skeleton.json()),
            ("core", self.core.json()),
            ("chunks", array(self.chunks.iter().map(SliceFile::json))),
            ("byteLength", self.byte_length.to_string()),
            ("sha256", quote(&self.sha256)),
        ]) + "\n"
    }
}

impl SliceFile {
    fn json(&self) -> String {
        let mut fields = Vec::new();
        if let Some(id) = self.id {
            fields.push(("id", id.to_string()));
        }
        fields.extend([
            ("file", quote(&self.file)),
            ("encodedLength", self.encoded_length.to_string()),
            ("byteLength", self.byte_length.to_string()),
            ("sha256", quote(&self.sha256)),
        ]);
        object(fields)
    }
}

#[cfg(test)]
mod tests {
    use std::fs;
    use std::path::Path;

    use super::*;

    #[test]
    fn published_manifests_and_slice_indexes_match_byte_for_byte() {
        for pack in ["latin", "intl", "cjk"] {
            let assets = Path::new(env!("CARGO_MANIFEST_DIR"))
                .join(format!("../../packages/fonts-{pack}/assets"));
            let bytes = fs::read(assets.join("manifest.json")).unwrap();
            let manifest: Manifest = serde_json::from_slice(&bytes).unwrap();
            let old = serde_json::to_string_pretty(&manifest).unwrap() + "\n";
            assert_eq!(manifest.json(), old);
            for face in manifest.faces {
                if let Some(pointer) = face.slices {
                    let bytes = fs::read(assets.join(pointer.index)).unwrap();
                    let index: Slices = serde_json::from_slice(&bytes).unwrap();
                    let old = serde_json::to_string_pretty(&index).unwrap() + "\n";
                    assert_eq!(index.json(), old);
                    assert_eq!(old.as_bytes(), bytes);
                }
            }
        }
    }

    #[test]
    fn empty_pack_and_escaped_strings_match() {
        let manifest = Manifest {
            format: 1,
            schema: 1,
            pack: (0u8..=127).map(char::from).collect(),
            version: "עברית🐝".into(),
            faces: vec![],
        };
        let old = serde_json::to_string_pretty(&manifest).unwrap() + "\n";
        assert_eq!(manifest.json(), old);
    }
}
