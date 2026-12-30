use serde_json::Value;

pub fn cases() -> Vec<(Vec<u8>, Value, usize)> {
    let fixture: Value = serde_json::from_str(include_str!("../fixtures/page-end.json")).unwrap();
    let mut cases = Vec::new();
    for case in fixture["cases"].as_array().unwrap() {
        let mut files = fixture["parts"].clone();
        files["word/footnotes.xml"] = case["footnotes"].clone();
        let parts: Vec<_> = files
            .as_object()
            .unwrap()
            .iter()
            .map(|(name, xml)| (name.clone(), xml.as_str().unwrap().as_bytes().to_vec()))
            .collect();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let pages = case["pages"].as_u64().unwrap() as usize;
        cases.push((bytes, fixture["input"].clone(), pages));
    }
    cases
}
