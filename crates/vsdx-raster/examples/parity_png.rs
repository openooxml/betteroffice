use std::env;
use std::error::Error;
use std::fs;
use std::path::Path;

use skrifa::FontRef;
use skrifa::raw::TableProvider;
use skrifa::raw::tables::os2::SelectionFlags;
use vsdx_parse::parse_vsdx;
use vsdx_raster::render_page;
use vsdx_render::Renderer;

fn parse_font_manifest(manifest: &str) -> Result<Vec<(&str, &str)>, String> {
    let padding = |ch: char| ch.is_whitespace() || ch == '\u{feff}';
    let valid_field =
        |field: &str| !field.is_empty() && !field.starts_with(padding) && !field.ends_with(padding);
    let mut families = Vec::new();
    for (index, line) in manifest.split('\n').enumerate() {
        let line = line.strip_suffix('\r').unwrap_or(line);
        if line.is_empty() {
            continue;
        }
        let Some((family, file)) = line.split_once('\t').filter(|(family, file)| {
            valid_field(family) && valid_field(file) && !file.contains('\t')
        }) else {
            return Err(format!("invalid fonts.txt line {}: {line:?}", index + 1));
        };
        families.push((family, file));
    }
    Ok(families)
}

fn main() -> Result<(), Box<dyn Error>> {
    let args: Vec<_> = env::args_os().skip(1).collect();
    let [fixtures, out, scale, fonts @ ..] = args.as_slice() else {
        return Err("usage: parity_png <fixtures dir> <out dir> <scale> <font files...>".into());
    };
    if fonts.is_empty() {
        return Err("no font files".into());
    }
    let scale = scale.to_str().ok_or("invalid PNG scale")?.parse::<f32>()?;
    let out = Path::new(out);
    let manifest = fs::read_to_string(Path::new(fixtures).join("fonts.txt"))?;
    let families = parse_font_manifest(&manifest)?;
    let mut renderer = Renderer::default();
    for path in fonts {
        let name = Path::new(path).file_name().and_then(|name| name.to_str());
        let family = families
            .iter()
            .copied()
            .find_map(|(family, file)| (Some(file) == name).then_some(family))
            .ok_or_else(|| format!("{path:?}: not listed in fonts.txt"))?;
        let bytes = fs::read(path)?;
        let font = FontRef::new(&bytes).map_err(|error| format!("{path:?}: {error}"))?;
        let os2 = font.os2().ok();
        let bold = os2
            .as_ref()
            .is_some_and(|os2| os2.fs_selection().contains(SelectionFlags::BOLD));
        let italic = os2
            .as_ref()
            .is_some_and(|os2| os2.fs_selection().contains(SelectionFlags::ITALIC))
            || font
                .post()
                .ok()
                .is_some_and(|post| post.italic_angle().to_f64() != 0.0);
        renderer.register_font(family, bold, italic, bytes)?;
    }

    fs::create_dir_all(out)?;
    let mut rendered = 0;
    for entry in fs::read_dir(fixtures)? {
        let path = entry?.path();
        if !path
            .extension()
            .is_some_and(|extension| extension == "vsdx")
        {
            continue;
        }
        let package =
            parse_vsdx(&fs::read(&path)?).map_err(|error| format!("{path:?}: {error}"))?;
        let page = render_page(&renderer, &package, 0, scale)
            .map_err(|error| format!("{path:?}: {error}"))?;
        if page.skipped_images != 0 {
            return Err(format!("{path:?}: skipped {} images", page.skipped_images).into());
        }
        let name = path.file_name().ok_or("missing fixture name")?;
        fs::write(out.join(name).with_extension("png"), page.bytes)?;
        rendered += 1;
    }
    if rendered == 0 {
        return Err(format!("no .vsdx fixtures in {fixtures:?}").into());
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::parse_font_manifest;

    #[test]
    fn font_manifest_accepts_crlf_and_rejects_malformed_rows() {
        let sample = concat!(
            "Arial\tComicRelief-Regular.ttf\r\n",
            "\r\n",
            "Noto Sans Hebrew\tNotoSansHebrew-Regular.ttf\r\n",
        );
        assert_eq!(
            parse_font_manifest(sample).unwrap(),
            [
                ("Arial", "ComicRelief-Regular.ttf"),
                ("Noto Sans Hebrew", "NotoSansHebrew-Regular.ttf"),
            ]
        );
        for line in [
            "\u{feff}Arial\tComicRelief-Regular.ttf\r\n",
            "Arial\tComicRelief-Regular.ttf\textra\r\n",
            "Arial\t ComicRelief-Regular.ttf\r\n",
            "Arial\r\n",
            "Arial\t\r\n",
            " \r\n",
            "Arial\tComicRelief-Regular.ttf\r\r\n",
        ] {
            let row = line.strip_suffix("\r\n").unwrap();
            assert_eq!(
                parse_font_manifest(line).unwrap_err(),
                format!("invalid fonts.txt line 1: {row:?}")
            );
        }
    }
}
