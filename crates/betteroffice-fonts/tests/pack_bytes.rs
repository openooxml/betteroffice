use std::fs;
use std::path::Path;

use serde_json::Value;

#[test]
fn family_manifests_match_the_filtered_pack() {
    let source = include_str!("../../../packages/fonts-cjk/assets/manifest.json");
    for (suffix, family) in [
        ("jp", "NotoSansJP"),
        ("kr", "NotoSansKR"),
        ("sc", "NotoSansSC"),
        ("serif-sc", "NotoSerifSC"),
        ("tc", "NotoSansTC"),
    ] {
        let mut old: Value = serde_json::from_str(source).unwrap();
        old["faces"]
            .as_array_mut()
            .unwrap()
            .retain(|face| face["family"].as_str() == Some(family));
        let path = Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
            "../betteroffice-fonts-cjk-{suffix}/src/manifest.json"
        ));
        assert!(
            fs::read(path).unwrap() == serde_json::to_vec(&old).unwrap(),
            "{suffix}: run `bun scripts/rust-font-packs.mjs --manifests`"
        );
    }
}

#[cfg(all(feature = "fonts-latin", feature = "fonts-intl", feature = "fonts-cjk"))]
#[test]
fn embedded_packs_match_every_shipped_byte() {
    fn check(pack: &str, manifest: &str, face: fn(&str) -> Option<&'static [u8]>) {
        let assets = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join(format!("../../packages/fonts-{pack}/assets"));
        let source = fs::read(assets.join("manifest.json")).unwrap();
        assert_eq!(manifest.as_bytes(), source);
        let old: Value = serde_json::from_slice(&source).unwrap();
        for entry in old["faces"].as_array().unwrap() {
            let file = entry["file"].as_str().unwrap();
            assert!(
                face(file).unwrap() == fs::read(assets.join(file)).unwrap(),
                "{file}"
            );
        }
    }

    use betteroffice_fonts_cjk as cjk;
    use betteroffice_fonts_intl as intl;
    use betteroffice_fonts_latin as latin;

    check("latin", latin::MANIFEST, latin::face);
    check("intl", intl::MANIFEST, intl::face);
    check("cjk", cjk::MANIFEST, cjk::face);
}
