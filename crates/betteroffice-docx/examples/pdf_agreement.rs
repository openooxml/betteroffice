use std::env;
use std::fs;
use std::path::{Path, PathBuf};
use std::process::ExitCode;

use betteroffice_docx::{Document, PdfOptions, PdfWarningKind};
use serde_json::json;

fn open(bytes: &[u8]) -> betteroffice_docx::Result<Document> {
    #[cfg(feature = "fonts")]
    {
        Document::open_with_options(
            bytes,
            &betteroffice_docx::OpenOptions {
                font_source: betteroffice_docx::fonts::FontSource::Backstop,
                ..Default::default()
            },
        )
    }
    #[cfg(not(feature = "fonts"))]
    {
        Document::open(bytes)
    }
}

fn collect(
    path: &Path,
    root: &Path,
    index: usize,
    files: &mut Vec<(PathBuf, String)>,
    failed: &mut bool,
) {
    if path.is_file() {
        if path
            .extension()
            .is_some_and(|extension| extension.to_string_lossy().eq_ignore_ascii_case("docx"))
        {
            let relative = path.strip_prefix(root).unwrap_or(path);
            let relative = if relative.as_os_str().is_empty() {
                path.file_name().unwrap_or_default()
            } else {
                relative.as_os_str()
            };
            let relative = relative.to_string_lossy();
            let relative = if relative
                .get(relative.len().saturating_sub(5)..)
                .is_some_and(|suffix| suffix.eq_ignore_ascii_case(".docx"))
            {
                &relative[..relative.len() - 5]
            } else {
                &relative
            };
            let name = format!("{index}__{}", relative.replace('/', "__"));
            files.push((path.to_path_buf(), name));
        }
        return;
    }
    let entries = match fs::read_dir(path) {
        Ok(entries) => entries,
        Err(error) => {
            eprintln!("{}: {error}", path.display());
            *failed = true;
            return;
        }
    };
    for entry in entries {
        match entry {
            Ok(entry) => collect(&entry.path(), root, index, files, failed),
            Err(error) => {
                eprintln!("{}: {error}", path.display());
                *failed = true;
            }
        }
    }
}

fn main() -> ExitCode {
    let args: Vec<PathBuf> = env::args_os().skip(1).map(PathBuf::from).collect();
    let Some((output, inputs)) = args.split_first() else {
        eprintln!("usage: pdf_agreement OUTPUT_DIRECTORY INPUT_DIRECTORY...");
        return ExitCode::from(2);
    };
    if inputs.is_empty() {
        eprintln!("usage: pdf_agreement OUTPUT_DIRECTORY INPUT_DIRECTORY...");
        return ExitCode::from(2);
    }
    if let Err(error) = fs::create_dir_all(output) {
        eprintln!("{}: {error}", output.display());
        return ExitCode::FAILURE;
    }
    let mut files = Vec::new();
    let mut failed = false;
    for (index, input) in inputs.iter().enumerate() {
        collect(input, input, index, &mut files, &mut failed);
    }
    files.sort();
    let (mut total_pages, mut total_runs, mut total_pages_unmapped) = (0usize, 0usize, 0usize);
    let (mut open_failures, mut exported) = (0usize, 0usize);
    for (path, name) in &files {
        let bytes = match fs::read(path) {
            Ok(bytes) => bytes,
            Err(error) => {
                eprintln!("{name}: read failed: {error}");
                failed = true;
                continue;
            }
        };
        let document = match open(&bytes) {
            Ok(document) => document,
            Err(error) => {
                eprintln!("{name}: open failed: {error}");
                open_failures += 1;
                continue;
            }
        };
        let (pdf, agreement, runs, unmapped_pages, text_counts) =
            match document.pdf_agreement_data(&PdfOptions::default()) {
                Ok(data) => data,
                Err(error) => {
                    eprintln!("{name}: export failed: {error}");
                    failed = true;
                    continue;
                }
            };
        let warned_unmapped: Vec<bool> = match document.export_pdf(&PdfOptions::default()) {
            Ok(export) => {
                let mut warned = vec![false; agreement.len()];
                for warning in export.warnings {
                    if warning.kind == PdfWarningKind::TextUnmapped
                        && let Some(page) = warning.page
                        && let Some(warned) = warned.get_mut(page as usize)
                    {
                        *warned = true;
                    }
                }
                warned
            }
            Err(error) => {
                eprintln!("{name}: export failed: {error}");
                failed = true;
                continue;
            }
        };
        let mut counts_failed = false;
        for (page, [source, written, soft_hyphens, unmapped]) in
            text_counts.iter().copied().enumerate()
        {
            if source != written + soft_hyphens + unmapped
                || (unmapped > 0 && !warned_unmapped[page])
            {
                eprintln!(
                    "{name}: page {} text_counts source={source} written={written} soft_hyphens={soft_hyphens} unmapped={unmapped}",
                    page + 1
                );
                counts_failed = true;
            }
        }
        if counts_failed {
            failed = true;
            continue;
        }
        let pages = agreement.len();
        let mut fixture = json!({
            "pages": vec![Vec::<i64>::new(); pages],
            "text": agreement.iter().map(|(text, _)| text.clone()).collect::<Vec<_>>(),
            "text_whitespace": "words",
            "max_added_spaces": 1000000,
            "ink": agreement.iter().map(|(_, ink)| ink.clone()).collect::<Vec<_>>(),
            "text_counts": text_counts,
        });
        let max_joined_words = if name.ends_with("paragraph-mark-spacing__visible") {
            Some(5)
        } else if name.ends_with("wordprocessingml-comprehensive") {
            Some(7)
        } else if name.ends_with("paragraph-mark-spacing__spaces")
            || name.ends_with("paragraph-mark-spacing__grid")
            || name.ends_with("paragraph-mark-spacing__formatted-spaces")
            || name.ends_with("textbox-text__styles")
        {
            Some(1)
        } else {
            None
        };
        if let Some(max_joined_words) = max_joined_words {
            fixture["max_joined_words"] = json!(max_joined_words);
        }
        if name.ends_with("page-fragments__pages") {
            fixture["unordered_text_pages"] = json!([4]);
        }
        if let Err(error) = fs::write(output.join(format!("{name}.pdf")), &pdf)
            .and_then(|()| fs::write(output.join(format!("{name}.json")), format!("{fixture}\n")))
        {
            eprintln!("{name}: write failed: {error}");
            failed = true;
            continue;
        }
        #[cfg(feature = "raster")]
        {
            let mut raster_failed = false;
            for page in 0..pages {
                let rendered = match document.render_png(
                    betteroffice_docx::PngTarget { page },
                    &betteroffice_docx::RenderOptions {
                        scale: 72.0 / 96.0,
                        ..Default::default()
                    },
                ) {
                    Ok(rendered) => rendered,
                    Err(error) => {
                        eprintln!("{name}: raster page {} failed: {error}", page + 1);
                        raster_failed = true;
                        break;
                    }
                };
                if let Err(error) = fs::write(
                    output.join(format!("{name}.page{}.png", page + 1)),
                    &rendered.bytes,
                ) {
                    eprintln!("{name}: write failed: {error}");
                    raster_failed = true;
                    break;
                }
            }
            if raster_failed {
                failed = true;
                continue;
            }
        }
        println!("{name} pages={pages} unmapped_runs={runs} unmapped_pages={unmapped_pages}");
        exported += 1;
        total_pages += pages;
        total_runs += runs;
        total_pages_unmapped += unmapped_pages;
    }
    println!("open_failures={open_failures}");
    println!(
        "total pages={total_pages} unmapped_runs={total_runs} unmapped_pages={total_pages_unmapped}"
    );
    if failed || exported == 0 {
        ExitCode::FAILURE
    } else {
        ExitCode::SUCCESS
    }
}
