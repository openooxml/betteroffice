//! A build without pictures offers the methods it has, and no others.

#![cfg(not(feature = "raster"))]

#[path = "schemas/source.rs"]
mod source;

use std::collections::BTreeSet;

use betteroffice_agents::{GrepOptions, docx_schemas, pptx_schemas, read_request, xlsx_schemas};
use serde_json::Value;

#[test]
fn only_methods_of_this_build_are_offered() {
    for (format, schemas) in [
        ("docx", docx_schemas()),
        ("xlsx", xlsx_schemas()),
        ("pptx", pptx_schemas()),
    ] {
        let file: Value = serde_json::from_str(schemas).unwrap();
        let requests = file["requests"].as_object().unwrap();
        let offered: BTreeSet<String> = requests.keys().cloned().collect();
        assert_eq!(offered, source::methods(format, false));
        assert!(!offered.contains("check") && !offered.contains("renderAround"));
        for example in requests["grep"]["examples"].as_array().unwrap() {
            read_request::<GrepOptions>(schemas, "grep", example.clone()).unwrap();
        }
    }
}
