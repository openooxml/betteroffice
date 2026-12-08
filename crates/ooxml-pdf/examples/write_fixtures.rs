//! Writes synthetic PDFs and top-left color probes.

use std::error::Error;
use std::fmt::Write;
use std::fs;
use std::io;
use std::path::Path as FilePath;

use ooxml_pdf::{
    Color, Document, FillRule, Op, Page, Paint, Path, PathSeg, Point, WriteOptions, write,
};

const RED: [u8; 3] = [255, 0, 0];
const GREEN: [u8; 3] = [0, 255, 0];
const BLUE: [u8; 3] = [0, 0, 255];
const WHITE: [u8; 3] = [255, 255, 255];
const HALF_RED: [u8; 3] = [255, 127, 127];
const HALF_BLUE: [u8; 3] = [127, 127, 255];

fn main() -> Result<(), Box<dyn Error>> {
    let directory = std::env::args_os().nth(1).ok_or_else(|| {
        io::Error::new(
            io::ErrorKind::InvalidInput,
            "usage: write_fixtures OUTPUT_DIRECTORY",
        )
    })?;
    let directory = FilePath::new(&directory);
    fs::create_dir_all(directory)?;
    fixture(
        directory,
        "solid_shapes",
        vec![
            fill(rectangle(8.0, 8.0, 44.0, 30.0), RED, 255),
            fill(rectangle(68.0, 53.0, 111.0, 85.0), GREEN, 255),
        ],
        &[(20, 15, RED), (88, 65, GREEN), (20, 80, WHITE)],
    )?;
    fixture(
        directory,
        "translucent_overlap",
        vec![
            fill(rectangle(8.0, 8.0, 68.0, 60.0), RED, 255),
            fill(rectangle(40.0, 28.0, 100.0, 78.0), BLUE, 128),
        ],
        &[
            (20, 20, RED),
            (50, 40, [127, 0, 128]),
            (90, 50, HALF_BLUE),
            (90, 20, WHITE),
        ],
    )?;
    fixture(
        directory,
        "clipped_group",
        vec![
            Op::PushState,
            Op::Clip {
                path: rectangle(24.0, 20.0, 92.0, 76.0),
                rule: FillRule::NonZero,
            },
            Op::Group {
                opacity: 0.5,
                ops: vec![
                    fill(rectangle(10.0, 12.0, 70.0, 62.0), RED, 255),
                    fill(rectangle(45.0, 30.0, 112.0, 88.0), BLUE, 255),
                ],
            },
            Op::PopState,
        ],
        &[
            (32, 32, HALF_RED),
            (56, 44, HALF_BLUE),
            (80, 66, HALF_BLUE),
            (16, 32, WHITE),
            (96, 50, WHITE),
        ],
    )?;
    Ok(())
}

fn rectangle(left: f32, top: f32, right: f32, bottom: f32) -> Path {
    Path(vec![
        PathSeg::MoveTo(Point { x: left, y: top }),
        PathSeg::LineTo(Point { x: right, y: top }),
        PathSeg::LineTo(Point {
            x: right,
            y: bottom,
        }),
        PathSeg::LineTo(Point { x: left, y: bottom }),
        PathSeg::Close,
    ])
}

fn fill(path: Path, [r, g, b]: [u8; 3], a: u8) -> Op {
    Op::FillPath {
        path,
        rule: FillRule::NonZero,
        paint: Paint::Solid(Color { r, g, b, a }),
    }
}

fn fixture(
    directory: &FilePath,
    name: &str,
    ops: Vec<Op>,
    probes: &[(u32, u32, [u8; 3])],
) -> Result<(), Box<dyn Error>> {
    let doc = Document {
        pages: vec![Page {
            width: 128.0,
            height: 96.0,
            label: None,
            ops,
            artifacts: Vec::new(),
        }],
        fonts: Vec::new(),
        images: Vec::new(),
        outline: Vec::new(),
        lang: None,
        metadata: None,
    };
    let output = write(&doc, &WriteOptions::default())?;
    let mut json = String::from("{\"pages\": [[\n");
    for (index, &(x, y, [r, g, b])) in probes.iter().enumerate() {
        if index > 0 {
            json.push_str(",\n");
        }
        write!(json, "  [{x}, {y}, [{r}, {g}, {b}]]")?;
    }
    json.push_str("\n]]}\n");
    fs::write(directory.join(format!("{name}.pdf")), output.bytes)?;
    fs::write(directory.join(format!("{name}.json")), json)?;
    Ok(())
}
