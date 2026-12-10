use std::env;
use std::error::Error;
use std::fs;
use std::path::Path;

use rustybuzz::ttf_parser::Face;
use vsdx_parse::parse_vsdx;
use vsdx_raster::render_page;
use vsdx_render::Renderer;

fn parse_font_manifest(manifest: &str) -> impl Iterator<Item = (&str, &str)> {
    manifest.lines().filter_map(|line| {
        if line.trim().is_empty() {
            return None;
        }
        let mut fields = line.split('\t').map(str::trim);
        Some((fields.next()?, fields.next()?))
    })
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
    let families = fs::read_to_string(Path::new(fixtures).join("fonts.txt"))?;
    let mut renderer = Renderer::default();
    for path in fonts {
        let name = Path::new(path).file_name().and_then(|name| name.to_str());
        let family = parse_font_manifest(&families)
            .find_map(|(family, file)| (Some(file) == name).then_some(family))
            .ok_or_else(|| format!("{path:?}: not listed in fonts.txt"))?;
        let bytes = fs::read(path)?;
        let face = Face::parse(&bytes, 0).map_err(|error| format!("{path:?}: {error}"))?;
        let (bold, italic) = (face.is_bold(), face.is_italic());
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
    fn font_manifest_accepts_crlf_padding_and_blank_lines() {
        let sample = concat!(
            "\r\n Arial \t ComicRelief-Regular.ttf \r\n",
            " \t \r\n Noto Sans Hebrew \t NotoSansHebrew-Regular.ttf \r\n",
        );
        assert_eq!(
            parse_font_manifest(sample).collect::<Vec<_>>(),
            [
                ("Arial", "ComicRelief-Regular.ttf"),
                ("Noto Sans Hebrew", "NotoSansHebrew-Regular.ttf"),
            ]
        );
    }
}
