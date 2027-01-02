//! The stored text of the workbook model. See [`crate::old_text`].

use crate::old_text::{OldText, ReadOldText, Record, TextReader, unknown};
use crate::styles::*;
use crate::workbook::{
    AutoFilter, ColStyle, ConditionalFormatRule, ConditionalFormatting, DefinedName, Hyperlink,
};
use crate::{
    AnchorCell, AnchorEditAs, AnchorExtent, AnchorPos, CellRange, CellRef, ChartAnchor, ChartRef,
    ChartRefKind, DateSystem, RunUnderline, SheetChart, SheetId,
};
use crate::{old_text_fields, old_text_record, old_text_words};

old_text_record!(CellRef { row "row", col "col", abs_row "abs_row" omit, abs_col "abs_col" omit });
old_text_record!(CellRange { start "start", end "end" });
old_text_record!(write Hyperlink {
    range "range", external_target "external_target", location "location", tooltip "tooltip",
    display "display",
});
old_text_record!(AutoFilter {
    range "range", raw_xml "raw_xml", source_count "source_count",
    filter_columns "filter_columns", has_sort_state "has_sort_state",
});
old_text_record!(write ColStyle { first "first", last "last", xf "xf" });
old_text_record!(write DefinedName {
    name "name", formula "formula", local_sheet "local_sheet", hidden "hidden",
});
old_text_record!(ConditionalFormatting { sqref "sqref", rules "rules" default });
old_text_record!(ConditionalFormatRule {
    id "id", rule_type "type", operator "operator" omit, formulas "formulas" default,
    priority "priority", dxf_id "dxfId" omit, format "format" default, raw_xml "rawXml" omit,
});
old_text_record!(DifferentialFormat {
    font_color "fontColor" omit, bold "bold" omit, italic "italic" omit, fill "fill" omit,
});
old_text_record!(write SheetChart {
    part "part", drawing "drawing", anchor_index "anchorIndex", anchor "anchor", refs "refs",
    raw_xml "rawXml" omit,
});
old_text_record!(write ChartRef { kind "kind", formula "formula" });
old_text_record!(AnchorCell { col "col", col_off "colOff", row "row", row_off "rowOff" });
old_text_record!(AnchorExtent { cx "cx", cy "cy" });
old_text_record!(AnchorPos { x "x", y "y" });
old_text_record!(BorderEdge { style "style", color "color" });
old_text_record!(Border { left "left", right "right", top "top", bottom "bottom" });
old_text_record!(Alignment {
    h "h", v "v", wrap_text "wrap_text", shrink_to_fit "shrink_to_fit",
    text_rotation "text_rotation" omit, indent "indent" omit,
    relative_indent "relative_indent" omit, justify_last_line "justify_last_line" omit,
    reading_order "reading_order" omit,
});
old_text_record!(Protection { locked "locked" own, hidden "hidden" own });
old_text_record!(Xf {
    font "font", fill "fill", border "border", num_fmt_id "num_fmt_id", alignment "alignment",
    protection "protection" omit, xf_id "xf_id" omit, quote_prefix "quote_prefix" omit,
    pivot_button "pivot_button" omit,
});
old_text_record!(Theme { colors "colors" });
old_text_record!(CellFormat {
    font "font", fill "fill", border "border", number_format "numberFormat",
    alignment "alignment", protection "protection" omit, xf_id "xfId" omit,
    quote_prefix "quotePrefix" omit, pivot_button "pivotButton" omit,
});

old_text_words!(DateSystem { V1900 "V1900", V1904 "V1904" });
old_text_words!(AnchorEditAs { TwoCell "twoCell", OneCell "oneCell", Absolute "absolute" });
old_text_words!(ChartRefKind {
    SeriesName "seriesName", Categories "categories", Values "values", BubbleSize "bubbleSize",
    Title "title", DataLabels "dataLabels", Other "other",
});
old_text_words!(RunUnderline {
    None "none", Single "single", Double "double", SingleAccounting "singleAccounting",
    DoubleAccounting "doubleAccounting",
});
old_text_words!(HAlign {
    General "General", Left "Left", Center "Center", Right "Right", Fill "Fill",
    Justify "Justify", CenterContinuous "CenterContinuous", Distributed "Distributed",
});
old_text_words!(VAlign {
    Top "Top", Center "Center", Bottom "Bottom", Justify "Justify", Distributed "Distributed",
});
old_text_words!(BorderStyle {
    Thin "Thin", Medium "Medium", Thick "Thick", Dashed "Dashed", Dotted "Dotted",
    Double "Double", Hair "Hair", MediumDashed "MediumDashed", DashDot "DashDot",
    MediumDashDot "MediumDashDot", DashDotDot "DashDotDot", MediumDashDotDot "MediumDashDotDot",
    SlantDashDot "SlantDashDot",
});
old_text_words!(PatternType {
    Gray125 "gray125", Gray0625 "gray0625", MediumGray "mediumGray", DarkGray "darkGray",
    LightGray "lightGray", DarkHorizontal "darkHorizontal", DarkVertical "darkVertical",
    DarkDown "darkDown", DarkUp "darkUp", DarkGrid "darkGrid", DarkTrellis "darkTrellis",
    LightHorizontal "lightHorizontal", LightVertical "lightVertical", LightDown "lightDown",
    LightUp "lightUp", LightGrid "lightGrid", LightTrellis "lightTrellis",
});

impl OldText for SheetId {
    fn write_text(&self, out: &mut String) {
        self.0.write_text(out);
    }
}

/// `underline` is a yes or no; `underline_style` names a kind that this cannot carry.
impl OldText for Font {
    fn write_text(&self, out: &mut String) {
        let Self {
            name,
            size_pt,
            bold,
            italic,
            underline,
            strike,
            color,
        } = self;
        let mut record = Record::new(out);
        record.field("name", name);
        record.field("size_pt", size_pt);
        record.field("bold", bold);
        record.field("italic", italic);
        record.field("underline", &(*underline != RunUnderline::None));
        record.field_unless_default("underline_style", &self.underline_style());
        record.field("strike", strike);
        record.field("color", color);
        record.end();
    }
}

impl ReadOldText for Font {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        struct Fields {
            name: Option<String>,
            size_pt: Option<f64>,
            bold: bool,
            italic: bool,
            underline: bool,
            underline_style: Option<RunUnderline>,
            strike: bool,
            color: Option<Color>,
        }
        let fields = old_text_fields!(r => Fields {
            name "name", size_pt "size_pt", bold "bold", italic "italic", underline "underline",
            underline_style "underline_style", strike "strike", color "color",
        });
        Ok(Font {
            underline: match (fields.underline, fields.underline_style) {
                (false, _) => RunUnderline::None,
                (true, Some(style)) if style != RunUnderline::None => style,
                (true, _) => RunUnderline::Single,
            },
            name: fields.name,
            size_pt: fields.size_pt,
            bold: fields.bold,
            italic: fields.italic,
            strike: fields.strike,
            color: fields.color,
        })
    }
}

/// Reads a choice that is the word `word` or a record of one field, its name.
fn choice<T>(
    r: &mut TextReader<'_>,
    (word, plain): (&str, T),
    mut value: impl FnMut(&mut TextReader<'_>, &str) -> Result<T, String>,
) -> Result<T, String> {
    if r.is_text() {
        let name = r.str()?;
        return if name == word {
            Ok(plain)
        } else {
            Err(unknown("variant", &name))
        };
    }
    let mut found = None;
    r.record(|r, name| {
        if found.is_some() {
            return Err("expected one variant".to_owned());
        }
        found = Some(value(r, name)?);
        Ok(())
    })?;
    found.ok_or_else(|| "expected one variant".to_owned())
}

impl OldText for Color {
    fn write_text(&self, out: &mut String) {
        if matches!(self, Self::Auto) {
            return out.push_str("\"Auto\"");
        }
        let mut record = Record::new(out);
        match self {
            Self::Rgb(rgb) => record.field("Rgb", rgb),
            Self::Theme { idx, tint } => {
                let mut theme = Record::new(record.named("Theme"));
                theme.field("idx", idx);
                theme.field("tint", tint);
                theme.end();
            }
            Self::Indexed(index) => record.field("Indexed", index),
            Self::Auto => {}
        }
        record.end();
    }
}

impl ReadOldText for Color {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        choice(r, ("Auto", Self::Auto), |r, name| match name {
            "Rgb" => ReadOldText::read(r).map(Self::Rgb),
            "Indexed" => ReadOldText::read(r).map(Self::Indexed),
            "Theme" => Ok(old_text_fields!(r => Self::Theme { idx "idx", tint "tint" })),
            _ => Err(unknown("variant", name)),
        })
    }
}

impl OldText for Fill {
    fn write_text(&self, out: &mut String) {
        if matches!(self, Self::None) {
            return out.push_str("\"None\"");
        }
        let mut record = Record::new(out);
        match self {
            Self::None => {}
            Self::Solid(color) => record.field("Solid", color),
            Self::Pattern { pattern, fg, bg } => {
                let mut fill = Record::new(record.named("Pattern"));
                fill.field("pattern", pattern);
                fill.field("fg", fg);
                fill.field("bg", bg);
                fill.end();
            }
        }
        record.end();
    }
}

impl ReadOldText for Fill {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        choice(r, ("None", Self::None), |r, name| match name {
            "Solid" => ReadOldText::read(r).map(Self::Solid),
            "Pattern" => Ok(old_text_fields!(r => Self::Pattern {
                pattern "pattern", fg "fg", bg "bg",
            })),
            _ => Err(unknown("variant", name)),
        })
    }
}

impl OldText for NumberFormat {
    fn write_text(&self, out: &mut String) {
        let mut record = Record::new(out);
        match self {
            Self::Builtin { id } => {
                record.field("kind", &"builtin");
                record.field("id", id);
            }
            Self::Custom { pattern } => {
                record.field("kind", &"custom");
                record.field("pattern", pattern);
            }
        }
        record.end();
    }
}

impl ReadOldText for NumberFormat {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        Ok(match r.kind()?.as_str() {
            "builtin" => old_text_fields!(r => Self::Builtin { id "id" }),
            "custom" => old_text_fields!(r => Self::Custom { pattern "pattern" }),
            other => return Err(unknown("variant", other)),
        })
    }
}

impl OldText for ChartAnchor {
    fn write_text(&self, out: &mut String) {
        let mut record = Record::new(out);
        match self {
            Self::TwoCell { from, to, edit_as } => {
                record.field("kind", &"twoCell");
                record.field("from", from);
                record.field("to", to);
                record.field("edit_as", edit_as);
            }
            Self::OneCell { from, extent } => {
                record.field("kind", &"oneCell");
                record.field("from", from);
                record.field("extent", extent);
            }
            Self::Absolute { pos, extent } => {
                record.field("kind", &"absolute");
                record.field("pos", pos);
                record.field("extent", extent);
            }
        }
        record.end();
    }
}

/// Every field is checked, also one the kind has no use for.
impl ReadOldText for ChartAnchor {
    fn read(r: &mut TextReader<'_>) -> Result<Self, String> {
        struct Fields {
            kind: String,
            from: Option<AnchorCell>,
            to: Option<AnchorCell>,
            edit_as: Option<AnchorEditAs>,
            extent: Option<AnchorExtent>,
            pos: Option<AnchorPos>,
        }
        fn some<T: ReadOldText>(r: &mut TextReader<'_>) -> Result<Option<T>, String> {
            T::read(r).map(Some)
        }
        fn needed<T>(field: Option<T>, name: &str) -> Result<T, String> {
            field.ok_or_else(|| format!("missing field `{name}`"))
        }
        let Fields {
            kind,
            from,
            to,
            edit_as,
            extent,
            pos,
        } = old_text_fields!(r => Fields {
            kind "kind", from "from" = some default, to "to" = some default,
            edit_as "edit_as" = some default, extent "extent" = some default,
            pos "pos" = some default,
        });
        let from = || needed(from, "from");
        let extent = || needed(extent, "extent");
        Ok(match kind.as_str() {
            "twoCell" => Self::TwoCell {
                from: from()?,
                to: needed(to, "to")?,
                edit_as: needed(edit_as, "edit_as")?,
            },
            "oneCell" => Self::OneCell {
                from: from()?,
                extent: extent()?,
            },
            "absolute" => Self::Absolute {
                pos: needed(pos, "pos")?,
                extent: extent()?,
            },
            _ => return Err(unknown("variant", &kind)),
        })
    }
}
