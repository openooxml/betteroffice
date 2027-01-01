use std::{ops::Range, sync::Arc};

/// A document with ordered pages and shared resources.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Document {
    /// Pages in document order.
    pub pages: Vec<Page>,
    /// Fonts indexed by `FontId`.
    pub fonts: Vec<Font>,
    /// Images indexed by `ImageId`.
    pub images: Vec<ImageData>,
    /// Top-level outline entries.
    pub outline: Vec<OutlineItem>,
    /// The document's BCP 47 language tag. Anything else is left out of the file.
    pub lang: Option<String>,
    /// Optional document metadata.
    pub metadata: Option<Metadata>,
    /// What the content is and in which order it reads, for a tagged PDF.
    #[doc(hidden)]
    pub structure: Option<Structure>,
}

/// The logical structure of a document. What no element holds is written as an artifact.
#[doc(hidden)]
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Structure {
    /// The elements by [`ElementId`]. An element comes before those it holds.
    pub elements: Vec<Element>,
    /// The elements that stand directly in the document, in reading order.
    pub kids: Vec<ElementId>,
    /// The parts of glyph runs in another language than the element that holds the run. They change
    /// nothing in what is painted.
    pub languages: Vec<Language>,
}

/// The language of a part of a left-to-right glyph run.
#[doc(hidden)]
#[derive(Debug, Clone, PartialEq)]
pub struct Language {
    /// The zero-based page index.
    pub page: u32,
    /// The index of the glyph run among the page's top-level operations.
    pub op: usize,
    /// The byte range into the run's text.
    pub text: Range<u32>,
    /// The BCP 47 language tag.
    pub lang: String,
}

/// An index into the elements of a structure.
#[doc(hidden)]
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, PartialOrd, Ord)]
pub struct ElementId(
    /// The zero-based element index.
    pub u32,
);

/// A part of a document with a role, such as a heading.
#[doc(hidden)]
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub struct Element {
    /// What the element is.
    pub role: Role,
    /// The BCP 47 language tag, where it is not the one around the element.
    pub lang: Option<String>,
    /// The text that stands for the element's content.
    pub alt: Option<String>,
    /// The words of the element as they are read, where its content is drawn in another order.
    pub words: Option<String>,
    /// How many rows a table cell takes.
    pub row_span: u32,
    /// How many columns a table cell takes.
    pub col_span: u32,
    /// What the element holds, in reading order.
    pub kids: Vec<Kid>,
}

impl Element {
    /// An element without content.
    pub fn new(role: Role) -> Self {
        Self {
            role,
            lang: None,
            alt: None,
            words: None,
            row_span: 1,
            col_span: 1,
            kids: Vec::new(),
        }
    }
}

/// The role of an element.
#[doc(hidden)]
#[non_exhaustive]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Role {
    /// A heading of a level from 1. Levels past 6 are written as 6.
    Heading(u8),
    /// A paragraph.
    Paragraph,
    /// A part of a paragraph.
    Span,
    /// A picture or drawing.
    Figure,
    /// A footnote or endnote.
    Note,
    /// A link, which holds what is shown of it and its places.
    Link,
    /// A table, which holds rows.
    Table,
    /// A row, which holds cells.
    Row,
    /// A cell that heads its columns.
    ColumnHeader,
    /// A cell that heads its rows.
    RowHeader,
    /// Any other cell.
    Cell,
}

/// Something an element holds.
#[doc(hidden)]
#[derive(Debug, Clone, PartialEq)]
pub enum Kid {
    /// Another element. Each element has one place.
    Element(ElementId),
    /// Operations of a page.
    Content {
        /// The zero-based page index.
        page: u32,
        /// The range into the page's top-level operations.
        ops: Range<usize>,
    },
    /// The place of a link: an [`Op::Link`] among the page's top-level operations.
    Link {
        /// The zero-based page index.
        page: u32,
        /// The index of the operation.
        op: usize,
    },
}

/// An index into the document's fonts.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct FontId(
    /// The zero-based font index.
    pub u32,
);

/// An index into the document's images.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct ImageId(
    /// The zero-based image index.
    pub u32,
);

/// The font face used to shape glyph runs.
#[derive(Debug, Clone, PartialEq)]
pub struct Font {
    /// The original TTF, OTF, or TTC bytes.
    pub data: Arc<[u8]>,
    /// The zero-based face index within a collection.
    pub index: u32,
    /// Variation axis coordinates used for shaping.
    pub coords: Vec<(Tag4, f32)>,
}

/// A four-byte OpenType tag.
pub type Tag4 = [u8; 4];

/// An image registered in the document.
#[derive(Debug, Clone, PartialEq)]
pub struct ImageData {
    /// The image's encoded bytes or raw pixels.
    pub source: ImageSource,
}

/// The byte representation of an image.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub enum ImageSource {
    /// Encoded image bytes whose format is detected from their contents.
    Encoded(Arc<[u8]>),
    /// Eight-bit RGBA pixels with straight alpha.
    Rgba8 {
        /// Width in pixels.
        width: u32,
        /// Height in pixels.
        height: u32,
        /// The packed pixel bytes.
        pixels: Arc<[u8]>,
    },
}

/// A page with a top-left origin and downward y-axis.
#[derive(Debug, Clone, PartialEq)]
pub struct Page {
    /// Width in PDF points.
    pub width: f32,
    /// Height in PDF points.
    pub height: f32,
    /// An optional page label.
    pub label: Option<String>,
    /// Drawing operations in painter's order.
    pub ops: Vec<Op>,
    /// Ranges of operations that draw page artifacts.
    pub artifacts: Vec<Artifact>,
}

/// A range of page operations that form an artifact.
#[derive(Debug, Clone, PartialEq)]
pub struct Artifact {
    /// The range into the page's top-level operations.
    pub ops: Range<usize>,
    /// The type of artifact drawn by these operations.
    pub kind: ArtifactKind,
}

/// The kind of page artifact.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub enum ArtifactKind {
    /// Page header content.
    Header,
    /// Page footer content.
    Footer,
    /// Page number content.
    PageNumber,
    /// Other artifact content.
    Other,
}

/// A drawing, graphics state, or annotation operation.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub enum Op {
    /// Saves the current graphics state.
    PushState,
    /// Restores the saved graphics state.
    PopState,
    /// Concatenates an affine transform onto the current transform.
    Transform(Affine),
    /// Intersects the current clip with a path until the state is restored.
    Clip {
        /// The clipping path.
        path: Path,
        /// The rule for determining the path interior.
        rule: FillRule,
    },
    /// Fills a path with paint.
    FillPath {
        /// The path to fill.
        path: Path,
        /// The rule for determining the path interior.
        rule: FillRule,
        /// The paint applied to the path interior.
        paint: Paint,
    },
    /// Strokes a path with paint.
    StrokePath {
        /// The path to stroke.
        path: Path,
        /// The stroke geometry.
        stroke: Stroke,
        /// The paint applied to the stroke.
        paint: Paint,
    },
    /// Draws an image, which can be cropped with a preceding clip.
    Image {
        /// The registered image to draw.
        image: ImageId,
        /// The image placement rectangle.
        rect: Rect,
        /// The image opacity.
        opacity: f32,
        /// Optional alternative text.
        alt: Option<String>,
    },
    /// Draws a shaped glyph run.
    GlyphRun(GlyphRun),
    /// Draws an isolated transparency group.
    Group {
        /// The opacity applied to the composited group.
        opacity: f32,
        /// The group's operations in painter's order.
        ops: Vec<Op>,
    },
    /// Adds a link annotation.
    Link {
        /// The clickable rectangles, one per line.
        rects: Vec<Rect>,
        /// The destination of the link.
        target: LinkTarget,
    },
    /// Defines a named destination at a point.
    Dest {
        /// The name used to refer to the destination.
        name: String,
        /// The destination position.
        point: Point,
    },
}

/// A point with coordinates in PDF points.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Point {
    /// The horizontal coordinate.
    pub x: f32,
    /// The downward vertical coordinate.
    pub y: f32,
}

/// A rectangle positioned by its top-left corner.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Rect {
    /// The horizontal coordinate of the left edge.
    pub x: f32,
    /// The downward vertical coordinate of the top edge.
    pub y: f32,
    /// The width in PDF points.
    pub width: f32,
    /// The height in PDF points.
    pub height: f32,
}

/// An affine transform that maps `(x, y)` to `(a*x + c*y + e, b*x + d*y + f)` in y-down space.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Affine(
    /// The coefficients in `[a, b, c, d, e, f]` order.
    pub [f32; 6],
);

/// A path composed of ordered segments.
#[derive(Debug, Clone, PartialEq)]
pub struct Path(
    /// The segments in drawing order.
    pub Vec<PathSeg>,
);

/// A command in a path.
#[derive(Debug, Clone, PartialEq)]
pub enum PathSeg {
    /// Starts a subpath at the given point.
    MoveTo(Point),
    /// Draws a line to the given point.
    LineTo(Point),
    /// Draws a cubic Bézier curve given two control points and an endpoint.
    CubicTo(Point, Point, Point),
    /// Closes the current subpath.
    Close,
}

/// The rule for determining a path's interior.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum FillRule {
    /// Fills points with a nonzero winding number.
    NonZero,
    /// Fills points with an odd number of crossings.
    EvenOdd,
}

/// The geometry of a path or text stroke.
#[derive(Debug, Clone, PartialEq)]
pub struct Stroke {
    /// The stroke width in PDF points.
    pub width: f32,
    /// The cap at each open stroke endpoint.
    pub cap: LineCap,
    /// The join between adjacent segments.
    pub join: LineJoin,
    /// The maximum miter length as a multiple of stroke width.
    pub miter_limit: f32,
    /// An optional dash pattern.
    pub dash: Option<Dash>,
}

/// A repeating pattern of dashes and gaps.
#[derive(Debug, Clone, PartialEq)]
pub struct Dash {
    /// Alternating dash and gap lengths in PDF points.
    pub array: Vec<f32>,
    /// The starting offset in the pattern.
    pub offset: f32,
}

/// The shape of an open stroke endpoint.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum LineCap {
    /// Ends the stroke at the path endpoint.
    Butt,
    /// Adds a semicircle at the endpoint.
    Round,
    /// Extends the stroke by half its width at the endpoint.
    Square,
}

/// The shape of a corner between stroke segments.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum LineJoin {
    /// Extends the outer edges to form a point within the miter limit.
    Miter,
    /// Rounds the outer corner.
    Round,
    /// Connects the outer edges with a straight segment.
    Bevel,
}

/// An eight-bit sRGB color with straight alpha.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct Color {
    /// The red channel.
    pub r: u8,
    /// The green channel.
    pub g: u8,
    /// The blue channel.
    pub b: u8,
    /// The alpha channel.
    pub a: u8,
}

/// A color or gradient used for painting.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub enum Paint {
    /// A uniform color.
    Solid(Color),
    /// A linear gradient.
    Linear(LinearGradient),
    /// A radial gradient.
    Radial(RadialGradient),
}

/// A color at a position along a gradient.
#[derive(Debug, Clone, PartialEq)]
pub struct GradientStop {
    /// The position along the gradient.
    pub offset: f32,
    /// The stop color, including alpha.
    pub color: Color,
}

/// A linear gradient in current user space with pad extension at both ends.
#[derive(Debug, Clone, PartialEq)]
pub struct LinearGradient {
    /// The gradient start point.
    pub start: Point,
    /// The gradient end point.
    pub end: Point,
    /// The gradient color stops.
    pub stops: Vec<GradientStop>,
}

/// A radial gradient in current user space with pad extension at both ends.
#[derive(Debug, Clone, PartialEq)]
pub struct RadialGradient {
    /// The center of the start circle.
    pub start: Point,
    /// The radius of the start circle.
    pub start_radius: f32,
    /// The center of the end circle.
    pub end: Point,
    /// The radius of the end circle.
    pub end_radius: f32,
    /// The gradient color stops.
    pub stops: Vec<GradientStop>,
}

/// A shaped text run with positioned glyphs and logical source text.
#[derive(Debug, Clone, PartialEq)]
pub struct GlyphRun {
    /// The font used to shape the run.
    pub font: FontId,
    /// The em size in PDF points.
    pub size: f32,
    /// The baseline pen origin in page space.
    pub origin: Point,
    /// The glyphs in drawing order.
    pub glyphs: Vec<Glyph>,
    /// Clusters covering all glyphs in glyph order.
    pub clusters: Vec<Cluster>,
    /// The source text in logical order.
    pub text: String,
    /// The bidirectional embedding level, with odd values indicating right-to-left text.
    pub level: u8,
    /// The paint used to draw the glyphs.
    pub paint: Paint,
    /// The text rendering mode.
    pub mode: TextMode,
    /// The run's logical reading order across the page.
    pub reading_index: u32,
}

/// A shaped glyph positioned relative to its run origin.
#[derive(Debug, Clone, PartialEq)]
pub struct Glyph {
    /// The glyph ID in the font face.
    pub id: u16,
    /// The horizontal offset in PDF points.
    pub x: f32,
    /// The downward vertical offset in PDF points.
    pub y: f32,
    /// The glyph advance in PDF points.
    pub advance: f32,
}

/// A mapping between glyphs and the source text they represent.
#[derive(Debug, Clone, PartialEq)]
pub struct Cluster {
    /// The index range into the run's glyphs.
    pub glyphs: Range<u32>,
    /// The UTF-8 byte range into the run's text.
    pub text: Range<u32>,
}

/// How a glyph run is painted.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub enum TextMode {
    /// Fills the glyph outlines.
    Fill,
    /// Strokes the glyph outlines.
    Stroke(Stroke),
    /// Fills and strokes the glyph outlines.
    FillStroke(Stroke),
    /// Emits text without painting the glyphs.
    Invisible,
}

/// The target of a link annotation.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
pub enum LinkTarget {
    /// An external URI using the HTTP, HTTPS, or mailto scheme.
    Uri(String),
    /// An internal named destination.
    Dest(String),
}

/// An entry in the document outline.
#[derive(Debug, Clone, PartialEq)]
pub struct OutlineItem {
    /// The displayed entry title.
    pub title: String,
    /// The name of the destination.
    pub dest: String,
    /// The nested outline entries.
    pub children: Vec<OutlineItem>,
}

/// Metadata supplied by the caller.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Metadata {
    /// The document title.
    pub title: Option<String>,
    /// The document author.
    pub author: Option<String>,
    /// The document subject.
    pub subject: Option<String>,
    /// The document keywords.
    pub keywords: Option<String>,
    /// The application that created the document.
    pub creator: Option<String>,
    /// The caller-supplied creation date in ISO 8601 format.
    pub creation_date: Option<String>,
}
