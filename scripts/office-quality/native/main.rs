mod docx;

use std::collections::BTreeMap;
use std::fs;
use std::path::Path;

use docx::{Result, whole_numbers_as_integers};
use docx_raster::{ImageMap, RenderResources};
use serde_json::{Value, json};
use sha2::{Digest, Sha256};

fn main() {
    if let Err(error) = run() {
        eprintln!(
            "{}",
            json!({"status": "failed", "error": error.to_string()})
        );
        std::process::exit(1);
    }
}

fn run() -> Result<()> {
    let args: Vec<_> = std::env::args_os().skip(1).collect();
    if args.len() != 3 && args.len() != 4 {
        return Err(
            "usage: docx-native-bench input.docx page.png fonts/manifest.json [chains.json]".into(),
        );
    }
    let bytes = fs::read(&args[0])?;
    let (engine, fonts, notes_converged) = docx::layout(
        &bytes,
        Path::new(&args[2]),
        args.get(3).map(Path::new),
    )?;
    let mut extras = json!({"fontChains": fonts.ids});
    if let Some(bands) = engine.retained_headers_footers_json()? {
        let mut bands: Value = serde_json::from_str(&bands)?;
        whole_numbers_as_integers(&mut bands);
        extras["headersFooters"] = bands;
    }
    engine.build_display_list_frame(&extras.to_string(), 0)?;
    let images = ImageMap::new();
    let resources = RenderResources::new(&fonts.store, &fonts.chains, &images);
    let (rendered, pages, width, height) = engine
        .with_display_list(|list| {
            let page = list.pages.first().ok_or("document has no pages")?;
            let rendered = docx_raster::render_page(list, 0, &resources)?;
            Ok::<_, Box<dyn std::error::Error>>((
                rendered,
                list.pages.len(),
                page.width.clone(),
                page.height.clone(),
            ))
        })
        .ok_or("engine did not retain a display list")??;
    if rendered.skipped_images != 0 {
        return Err(format!("renderer skipped {} images", rendered.skipped_images).into());
    }
    fs::write(&args[1], &rendered.bytes)?;
    println!(
        "{}",
        json!({
            "schema_version": 1, "status": "ok", "pages": pages, "notes_converged": notes_converged, "page": 1, "dpi": 96,
            "width": width, "height": height, "skipped_images": rendered.skipped_images,
            "source_sha256": format!("{:x}", Sha256::digest(&bytes)),
            "png_sha256": format!("{:x}", Sha256::digest(&rendered.bytes)),
            "font_path": if args.len() == 4 { "product-registry" } else { "bench-manifest" },
            "faces": fonts.faces,
            "font_faces": fonts.ids.iter().map(|(key, chain)| {
                (key.clone(), chain.iter().map(|id| fonts.faces[*id as usize].clone()).collect::<Vec<_>>())
            }).collect::<BTreeMap<_, _>>()
        })
    );
    Ok(())
}
