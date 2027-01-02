//! The small geometry and colour surface the PDF text layout uses. The raster
//! backend gets the same shapes from `tiny-skia`; keeping our own copies here
//! lets this crate compile for wasm without a rasterizer.

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Point {
    pub x: f32,
    pub y: f32,
}

impl Point {
    pub const fn new(x: f32, y: f32) -> Self {
        Self { x, y }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct ColorU8 {
    r: u8,
    g: u8,
    b: u8,
    a: u8,
}

impl ColorU8 {
    pub const fn red(self) -> u8 {
        self.r
    }
    pub const fn green(self) -> u8 {
        self.g
    }
    pub const fn blue(self) -> u8 {
        self.b
    }
    pub const fn alpha(self) -> u8 {
        self.a
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Color {
    r: u8,
    g: u8,
    b: u8,
    a: u8,
}

impl Color {
    pub const fn from_rgba8(r: u8, g: u8, b: u8, a: u8) -> Self {
        Self { r, g, b, a }
    }
    pub const fn to_color_u8(self) -> ColorU8 {
        ColorU8 {
            r: self.r,
            g: self.g,
            b: self.b,
            a: self.a,
        }
    }
}

/// Parses hexadecimal RGB, RGBA, short RGB and short RGBA digits.
pub fn parse_hex_rgba(hex: &str) -> Option<[u8; 4]> {
    let expanded;
    let hex = match hex.len() {
        3 | 4 => {
            expanded = hex
                .chars()
                .flat_map(|character| [character, character])
                .collect::<String>();
            expanded.as_str()
        }
        6 | 8 => hex,
        _ => return None,
    };
    let byte = |index: usize| u8::from_str_radix(hex.get(index..index + 2)?, 16).ok();
    Some([
        byte(0)?,
        byte(2)?,
        byte(4)?,
        if hex.len() == 8 { byte(6)? } else { 255 },
    ])
}

pub fn parse_color(s: &str) -> Result<Color, String> {
    let hex = s
        .strip_prefix('#')
        .ok_or_else(|| format!("bad color: {s}"))?;
    if hex.len() != 6 && hex.len() != 8 {
        return Err(format!("bad color: {s}"));
    }
    let [r, g, b, a] = parse_hex_rgba(hex).ok_or_else(|| format!("bad color: {s}"))?;
    Ok(Color::from_rgba8(r, g, b, a))
}

/// Paint is a solid colour in this crate; the PDF target only reads the style
/// colour through `Color`, never the shader.
#[derive(Clone, Copy, Debug, Default)]
pub struct Paint {
    pub color: Color,
    pub anti_alias: bool,
}

impl Default for Color {
    fn default() -> Self {
        Self::from_rgba8(0, 0, 0, 255)
    }
}

impl Paint {
    pub fn set_color(&mut self, color: Color) {
        self.color = color;
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Rect {
    left: f32,
    top: f32,
    right: f32,
    bottom: f32,
}

impl Rect {
    pub fn from_xywh(x: f32, y: f32, w: f32, h: f32) -> Option<Self> {
        if !x.is_finite()
            || !y.is_finite()
            || !w.is_finite()
            || !h.is_finite()
            || w < 0.0
            || h < 0.0
        {
            return None;
        }
        Some(Self {
            left: x,
            top: y,
            right: x + w,
            bottom: y + h,
        })
    }
    pub const fn left(self) -> f32 {
        self.left
    }
    pub const fn top(self) -> f32 {
        self.top
    }
    pub const fn right(self) -> f32 {
        self.right
    }
    pub const fn width(self) -> f32 {
        self.right - self.left
    }
    pub const fn height(self) -> f32 {
        self.bottom - self.top
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Transform {
    pub sx: f32,
    pub ky: f32,
    pub kx: f32,
    pub sy: f32,
    pub tx: f32,
    pub ty: f32,
}

impl Transform {
    pub const fn identity() -> Self {
        Self {
            sx: 1.0,
            ky: 0.0,
            kx: 0.0,
            sy: 1.0,
            tx: 0.0,
            ty: 0.0,
        }
    }
    pub const fn from_row(sx: f32, ky: f32, kx: f32, sy: f32, tx: f32, ty: f32) -> Self {
        Self {
            sx,
            ky,
            kx,
            sy,
            tx,
            ty,
        }
    }
    pub const fn from_translate(tx: f32, ty: f32) -> Self {
        Self {
            sx: 1.0,
            ky: 0.0,
            kx: 0.0,
            sy: 1.0,
            tx,
            ty,
        }
    }
    pub fn is_identity(&self) -> bool {
        self.sx == 1.0
            && self.ky == 0.0
            && self.kx == 0.0
            && self.sy == 1.0
            && self.tx == 0.0
            && self.ty == 0.0
    }
    pub fn post_translate(&self, tx: f32, ty: f32) -> Self {
        Self {
            tx: self.tx + tx,
            ty: self.ty + ty,
            ..*self
        }
    }
    fn map(&self, p: Point) -> Point {
        Point {
            x: self.sx * p.x + self.kx * p.y + self.tx,
            y: self.ky * p.x + self.sy * p.y + self.ty,
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum PathSeg {
    MoveTo(Point),
    LineTo(Point),
    QuadTo(Point, Point),
    CubicTo(Point, Point, Point),
    Close,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Path(pub Vec<PathSeg>);

impl Path {
    pub fn transform(&self, transform: Transform) -> Option<Path> {
        if !transform.sx.is_finite()
            || !transform.ky.is_finite()
            || !transform.kx.is_finite()
            || !transform.sy.is_finite()
            || !transform.tx.is_finite()
            || !transform.ty.is_finite()
        {
            return None;
        }
        let t = |p: &Point| transform.map(*p);
        Some(Path(
            self.0
                .iter()
                .map(|seg| match seg {
                    PathSeg::MoveTo(p) => PathSeg::MoveTo(t(p)),
                    PathSeg::LineTo(p) => PathSeg::LineTo(t(p)),
                    PathSeg::QuadTo(a, b) => PathSeg::QuadTo(t(a), t(b)),
                    PathSeg::CubicTo(a, b, c) => PathSeg::CubicTo(t(a), t(b), t(c)),
                    PathSeg::Close => PathSeg::Close,
                })
                .collect(),
        ))
    }

    pub fn bounds(&self) -> Rect {
        let mut left = f32::INFINITY;
        let mut top = f32::INFINITY;
        let mut right = f32::NEG_INFINITY;
        let mut bottom = f32::NEG_INFINITY;
        let mut add = |p: Point| {
            left = left.min(p.x);
            top = top.min(p.y);
            right = right.max(p.x);
            bottom = bottom.max(p.y);
        };
        for seg in &self.0 {
            match seg {
                PathSeg::MoveTo(p) | PathSeg::LineTo(p) => add(*p),
                PathSeg::QuadTo(a, b) => {
                    add(*a);
                    add(*b);
                }
                PathSeg::CubicTo(a, b, c) => {
                    add(*a);
                    add(*b);
                    add(*c);
                }
                PathSeg::Close => {}
            }
        }
        if left > right {
            Rect {
                left: 0.0,
                top: 0.0,
                right: 0.0,
                bottom: 0.0,
            }
        } else {
            Rect {
                left,
                top,
                right,
                bottom,
            }
        }
    }
}
