use std::borrow::Cow;
use std::collections::HashSet;
use std::io::BufRead;

use quick_xml::events::BytesStart;
use quick_xml::name::QName;
use quick_xml::{Decoder, Reader};
use xlsx_model::addr::MAX_COLS;

use crate::ParseError;
use crate::marks::{Marks, first_block};
use crate::xml::{attr, resolve_entity};

#[derive(Default)]
pub(crate) struct RowRuns {
    refused: u32,
    pause: u32,
}

impl RowRuns {
    pub(crate) fn ready(&mut self, decoder: Decoder) -> bool {
        if !reads_utf8(decoder) {
            return false;
        }
        if self.pause > 0 {
            self.pause -= 1;
            return false;
        }
        true
    }

    pub(crate) fn advance(&mut self, reader: &mut Reader<&[u8]>, consumed: usize) {
        reader.stream().consume(consumed);
        // Each refusal in a row doubles the rows that the XML reader gets before the next try.
        self.refused = if consumed == 0 {
            (self.refused + 1).min(6)
        } else {
            0
        };
        self.pause = (1 << self.refused) - 1;
    }
}

/// Whether the XML reader takes text for UTF-8. It decodes by the first bytes of a part and by
/// any declaration it passes; every other encoding gives these two bytes another meaning.
fn reads_utf8(decoder: Decoder) -> bool {
    decoder.decode("é".as_bytes()).is_ok_and(|text| text == "é")
}

pub(crate) trait Attributes<'a> {
    fn value(&self, name: &[u8]) -> Result<Option<Cow<'a, str>>, ParseError>;
}

impl<'a> Attributes<'a> for BytesStart<'_> {
    fn value(&self, name: &[u8]) -> Result<Option<Cow<'a, str>>, ParseError> {
        Ok(attr(self, name)?.map(Cow::Owned))
    }
}

fn normalized(value: &str) -> Cow<'_, str> {
    if value.as_bytes().iter().any(|&b| matches!(b, b'\t' | b'\n')) {
        Cow::Owned(value.replace(['\t', '\n'], " "))
    } else {
        Cow::Borrowed(value)
    }
}

type AttributeList<'a> = Vec<(&'a [u8], &'a str)>;

fn distinct_names(attrs: &[(&[u8], &str)]) -> bool {
    if attrs.len() <= 8 {
        return attrs
            .iter()
            .enumerate()
            .all(|(i, &(key, _))| !attrs[..i].iter().any(|&(name, _)| name == key));
    }
    let mut names = HashSet::with_capacity(attrs.len());
    attrs.iter().all(|&(key, _)| names.insert(key))
}

#[derive(Default)]
pub(crate) struct Row<'a, C = Cell<'a>> {
    attributes: AttributeList<'a>,
    scratch: AttributeList<'a>,
    pub(crate) cells: Vec<C>,
    overflow: Option<Scanner<'a>>,
}

impl<'a> Row<'a> {
    pub(crate) fn drain_cells(&mut self) -> impl Iterator<Item = Cell<'a>> + '_ {
        let mut overflow = self.overflow.take();
        let scratch = &mut self.scratch;
        self.cells.drain(..).chain(std::iter::from_fn(move || {
            let scan = overflow.as_mut()?;
            if scan.take(b"<c") {
                scan.cell::<Cell<'a>>(scratch)
            } else {
                None
            }
        }))
    }
}

impl<'a, C> Attributes<'a> for Row<'a, C> {
    fn value(&self, name: &[u8]) -> Result<Option<Cow<'a, str>>, ParseError> {
        Ok(self.attributes.iter().find_map(|&(key, value)| {
            (QName(key).local_name().as_ref() == name).then(|| normalized(value))
        }))
    }
}

#[derive(Default)]
pub(crate) struct CellAttributes<'a> {
    reference: Option<&'a str>,
    style: Option<&'a str>,
    ty: Option<&'a str>,
}

#[derive(Default)]
pub(crate) struct Cell<'a> {
    pub(crate) attrs: CellAttributes<'a>,
    pub(crate) formula: Option<(&'a str, Cow<'a, str>)>,
    pub(crate) value_text: Option<Cow<'a, str>>,
    pub(crate) inline_text: Option<Cow<'a, str>>,
}

impl<'a> Attributes<'a> for CellAttributes<'a> {
    fn value(&self, name: &[u8]) -> Result<Option<Cow<'a, str>>, ParseError> {
        let value = match name {
            b"r" => self.reference,
            b"s" => self.style,
            b"t" => self.ty,
            _ => None,
        };
        Ok(value.map(normalized))
    }
}

#[derive(Default)]
pub(crate) struct Position {
    pub(crate) start: usize,
    pub(crate) tag_end: usize,
    pub(crate) end: usize,
}

#[derive(Default)]
pub(crate) struct LocatedCell<'a> {
    pub(crate) attrs: CellAttributes<'a>,
    pub(crate) position: Position,
    pub(crate) formula: Option<(&'a str, bool)>,
}

trait Capture<'a>: Default {
    const VALUES: bool;
    fn capture(cell: Cell<'a>, position: Position, formula_empty: bool) -> Self;
}

impl<'a> Capture<'a> for Cell<'a> {
    const VALUES: bool = true;

    fn capture(cell: Self, _: Position, _: bool) -> Self {
        cell
    }
}

impl<'a> Capture<'a> for LocatedCell<'a> {
    const VALUES: bool = false;

    fn capture(cell: Cell<'a>, position: Position, formula_empty: bool) -> Self {
        Self {
            attrs: cell.attrs,
            position,
            formula: cell.formula.map(|(tag, _)| (tag, formula_empty)),
        }
    }
}

pub(crate) fn consume<'a>(
    input: &'a [u8],
    mut store: impl FnMut(&mut Row<'a>) -> Result<(), ParseError>,
) -> Result<usize, ParseError> {
    scan(input, |row, _| {
        store(row)?;
        Ok(true)
    })
}

pub(crate) type LocatedRow<'a> = Row<'a, LocatedCell<'a>>;

pub(crate) fn consume_positions<'a>(
    input: &'a [u8],
    store: impl FnMut(&mut LocatedRow<'a>, Position) -> Result<bool, ParseError>,
) -> Result<usize, ParseError> {
    scan(input, store)
}

fn scan<'a, C: Capture<'a>>(
    input: &'a [u8],
    mut store: impl FnMut(&mut Row<'a, C>, Position) -> Result<bool, ParseError>,
) -> Result<usize, ParseError> {
    if !input.starts_with(b"<row") {
        return Ok(0);
    }
    let mut scan = Scanner {
        input,
        pos: 0,
        base: 0,
        marks: first_block(input),
    };
    let mut row = Row::default();
    let mut consumed = 0;
    while let Some(tag_end) = scan.row(&mut row) {
        let position = Position {
            start: consumed,
            tag_end,
            end: scan.pos,
        };
        if !store(&mut row, position)? {
            break;
        }
        consumed = scan.pos;
        row.cells.clear();
        row.overflow = None;
    }
    Ok(consumed)
}

#[derive(Clone, Copy)]
struct Scanner<'a> {
    input: &'a [u8],
    pos: usize,
    base: usize,
    marks: Marks,
}

impl<'a> Scanner<'a> {
    fn take(&mut self, literal: &[u8]) -> bool {
        if self.input[self.pos..].starts_with(literal) {
            self.pos += literal.len();
            true
        } else {
            false
        }
    }

    fn until(&mut self, select: impl Fn(Marks) -> u64) -> Option<&'a [u8]> {
        let start = self.pos;
        let mut offset = start - self.base;
        loop {
            if offset < 64 {
                let found = (select(self.marks) | self.marks.not_plain) & (u64::MAX << offset);
                if found != 0 {
                    self.pos = self.base + found.trailing_zeros() as usize;
                    return Some(&self.input[start..self.pos]);
                }
            }
            if self.input.len() - self.base <= 64 {
                return None;
            }
            self.base += 64;
            self.marks = first_block(&self.input[self.base..]);
            offset = start.saturating_sub(self.base);
        }
    }

    fn attribute_value(&mut self) -> Option<&'a str> {
        let value = self.until(|m| m.quote | m.lt)?;
        if !self.take(b"\"") {
            return None;
        }
        std::str::from_utf8(value).ok()
    }

    fn spaces(&mut self) {
        while self.take(b" ") {}
    }

    fn attributes(&mut self, attrs: &mut AttributeList<'a>) -> Option<()> {
        attrs.clear();
        while self.take(b" ") {
            if matches!(self.input.get(self.pos), Some(b' ' | b'/' | b'>')) {
                self.spaces();
                break;
            }
            let key = self.until(|m| m.quote | m.lt | m.gt)?.strip_suffix(b"=")?;
            if !self.take(b"\"") || !valid_name(key) {
                return None;
            }
            attrs.push((key, self.attribute_value()?));
        }
        distinct_names(attrs).then_some(())
    }

    fn row<C: Capture<'a>>(&mut self, row: &mut Row<'a, C>) -> Option<usize> {
        if !self.take(b"<row") {
            return None;
        }
        self.attributes(&mut row.attributes)?;
        if self.take(b"/>") {
            return Some(self.pos);
        }
        if !self.take(b">") {
            return None;
        }
        let tag_end = self.pos;
        while self.take(b"<c") {
            row.cells.push(self.cell::<C>(&mut row.scratch)?);
            if row.cells.len() == MAX_COLS as usize {
                // Repeated addresses can exceed the sheet width. Validate and replay the excess.
                if !C::VALUES {
                    break;
                }
                row.overflow = Some(*self);
                while self.take(b"<c") {
                    self.cell::<C>(&mut row.scratch)?;
                }
                break;
            }
        }
        self.take(b"</row>").then_some(tag_end)
    }

    fn cell<C: Capture<'a>>(&mut self, attrs: &mut AttributeList<'a>) -> Option<C> {
        let start = self.pos - 2;
        let mut cell = Cell::default();
        self.attributes(attrs)?;
        for &(key, value) in attrs.iter() {
            let slot = match QName(key).local_name().as_ref() {
                b"r" => &mut cell.attrs.reference,
                b"s" => &mut cell.attrs.style,
                b"t" => &mut cell.attrs.ty,
                _ => continue,
            };
            slot.get_or_insert(value);
        }
        let empty = self.take(b"/>");
        if !empty && !self.take(b">") {
            return None;
        }
        let tag_end = self.pos;
        let mut formula_empty = false;
        if !empty && self.take(b"<is") {
            self.spaces();
            if !self.take(b"><t") {
                return None;
            }
            self.take(b" xml:space=\"preserve\"");
            cell.inline_text = Some(self.text::<C>(b"</t>")?);
            if !self.take(b"</is>") {
                return None;
            }
        } else if !empty {
            if self.take(b"<f") {
                let start = self.pos - 1;
                self.attributes(attrs)?;
                let tag = std::str::from_utf8(&self.input[start..self.pos]).ok()?;
                formula_empty = self.input[self.pos..].starts_with(b"/>");
                cell.formula = Some((tag, self.text::<C>(b"</f>")?));
            }
            if self.take(b"<v") {
                cell.value_text = Some(self.text::<C>(b"</v>")?);
            }
        }
        if !empty && !self.take(b"</c>") {
            return None;
        }
        let position = Position {
            start,
            tag_end,
            end: self.pos,
        };
        Some(C::capture(cell, position, formula_empty))
    }

    fn text<C: Capture<'a>>(&mut self, end: &[u8]) -> Option<Cow<'a, str>> {
        self.spaces();
        if self.take(b"/>") {
            return Some(Cow::Borrowed(""));
        }
        if !self.take(b">") {
            return None;
        }
        let mut text = Cow::Borrowed(std::str::from_utf8(self.until(|m| m.lt)?).ok()?);
        while self.take(b"&") {
            let part = std::str::from_utf8(self.until(|m| m.lt)?).ok()?;
            let (name, rest) = part.split_once(';')?;
            if !C::VALUES {
                continue;
            }
            let entity = resolve_entity(name).ok()?;
            let out = text.to_mut();
            out.push_str(&entity);
            out.push_str(rest);
        }
        self.take(end).then_some(text)
    }
}

fn valid_name(key: &[u8]) -> bool {
    let Some((&first, rest)) = key.split_first() else {
        return false;
    };
    let initial = |b: u8| b.is_ascii_alphabetic() || matches!(b, b'_' | b':');
    initial(first)
        && rest
            .iter()
            .all(|&b| initial(b) || b.is_ascii_digit() || matches!(b, b'.' | b'-'))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn consumes_only_complete_rows_across_blocks() {
        for pad in 0..128 {
            let padding = "a".repeat(pad);
            let cell = format!(r#"<c s="3" r="C2" t="str"><f>A1>"a"</f><v>{padding}</v></c>"#);
            let rows = format!(r#"<row/><row x:a=">{padding}">{cell}<c/></row>"#);
            let input = format!("{rows}<row><c/><c><v>1</v></c></row");
            let mut count = 0;
            let used = consume(input.as_bytes(), |row| {
                if count == 0 {
                    assert_eq!(row.drain_cells().count(), 0);
                } else {
                    let mut cells = row.drain_cells();
                    let first = cells.next().unwrap();
                    assert_eq!(first.attrs.reference, Some("C2"));
                    assert_eq!(first.formula, Some(("f", Cow::Borrowed("A1>\"a\""))));
                    assert_eq!(first.value_text, Some(Cow::Borrowed(padding.as_str())));
                    assert_eq!(cells.count(), 1);
                }
                count += 1;
                Ok(())
            })
            .unwrap();
            assert_eq!(count, 2);
            assert_eq!(used, rows.len());
        }
    }

    #[test]
    fn consumes_ordinary_tags_alone_and_together() {
        let cells = [
            r#"<c r="A1" s="2" />"#,
            "<c   ><v  >1</v></c>",
            "<c><v/></c>",
            "<c><v /></c>",
            "<c><v></v></c>",
            "<c><f/></c>",
            "<c><f /></c>",
            r#"<c t="inlineStr"><is><t>text</t></is></c>"#,
            r#"<c t="inlineStr"><is><t xml:space="preserve"> text </t></is></c>"#,
            "<c><is><t/></is></c>",
            "<c><is><t></t></is></c>",
            r#"<c t="str"><v>café</v></c>"#,
            r#"<c t="str"><v>'</v></c>"#,
            r#"<c extra="l'été"/>"#,
            "<c><f>A1&lt;2</f><v>&#49;</v></c>",
            "<c><is><t>a&amp;b</t></is></c>",
            r#"<c><f t="shared" ref="B2:B9" si="0">B1+1</f></c>"#,
            r#"<c><f t="shared" si="0"/></c>"#,
            r#"<c><f t="shared" si="bad"/></c>"#,
            r#"<c><f t="array" ref="A1:A3">A2</f></c>"#,
            r#"<c><f ca="1">2</f></c>"#,
            r#"<c cm="1" vm="2" ph="0"/>"#,
            r#"<c a="" b="" c="" d="" e="" f="" g="" h="" i=""/>"#,
        ];
        let check = |input: &str, count| {
            let used = consume(input.as_bytes(), |row| {
                assert_eq!(row.drain_cells().count(), count, "{input}");
                Ok(())
            })
            .unwrap();
            assert_eq!(used, input.len(), "{input}");
        };
        check(r#"<row r="1" />"#, 0);
        for cell in cells {
            check(&format!("<row>{cell}</row>"), 1);
        }
        let mixed = format!(r#"<row r="1" >{}</row>"#, cells.concat());
        check(&mixed, cells.len());
    }

    #[test]
    fn keeps_empty_text_and_the_original_formula_tag() {
        let input = concat!(
            r#"<row><c><f t="shared" si="0"  /><v /></c>"#,
            r#"<c><is ><t xml:space="preserve" /></is></c>"#,
            r#"<c><is><t> l'été </t></is></c></row>"#
        );
        let used = consume(input.as_bytes(), |row| {
            let mut cells = row.drain_cells();
            let first = cells.next().unwrap();
            let (tag, text) = first.formula.unwrap();
            assert_eq!(tag, r#"f t="shared" si="0"  "#);
            assert!(matches!(text, Cow::Borrowed("")));
            assert_eq!(first.value_text, Some(Cow::Borrowed("")));
            assert_eq!(cells.next().unwrap().inline_text, Some(Cow::Borrowed("")));
            let inline = cells.next().unwrap().inline_text.unwrap();
            assert!(matches!(inline, Cow::Borrowed(" l'été ")));
            Ok(())
        })
        .unwrap();
        assert_eq!(used, input.len());
    }

    #[test]
    fn consumes_entities_and_utf8_across_blocks() {
        for pad in 0..64 {
            let padding = "a".repeat(pad);
            let input = format!(
                concat!(
                    r#"<row a="{}é'"><c cm="表"><f ca="1" >'表'!A1&lt;2</f><v>&#49;</v></c>"#,
                    "<c><is><t>é&amp;&#x1F600;&apos;</t></is></c></row>"
                ),
                padding
            );
            let used = consume(input.as_bytes(), |row| {
                let mut cells = row.drain_cells();
                let first = cells.next().unwrap();
                let (tag, text) = first.formula.unwrap();
                assert_eq!(tag, r#"f ca="1" "#);
                assert_eq!(text, "'表'!A1<2");
                assert_eq!(first.value_text.as_deref(), Some("1"));
                assert_eq!(cells.next().unwrap().inline_text.as_deref(), Some("é&😀'"));
                Ok(())
            })
            .unwrap();
            assert_eq!(used, input.len());
        }
    }

    #[test]
    fn rejects_the_whole_row_before_storing_anything() {
        for row in [
            "<x:row/>",
            "<row r='1'/>",
            r#"<row  r="1"/>"#,
            r#"<row r ="1"/>"#,
            r#"<row a="1" a="2"/>"#,
            r#"<row a="" b="" c="" d="" e="" f="" g="" h="" a=""/>"#,
            "<row><c/><c s=\"1\" s=\"2\"/></row>",
            r#"<row><c/><c extra="1" extra="2"/></row>"#,
            r#"<row><c a="" b="" c="" d="" e="" f="" g="" h="" a=""/></row>"#,
            r#"<row><c><f ca="1" ca="0"/></c></row>"#,
            r#"<row><c cm="&amp;"/></row>"#,
            r#"<row><c><f ca="&amp;"/></c></row>"#,
            r#"<row a="&amp;"/>"#,
            r#"<row><c é="1"/></row>"#,
            r#"<row><c  r="A1"/></row>"#,
            r#"<row><c><f t="shared"  si="1"/></c></row>"#,
            "<row><c t='str'/></row>",
            "<row><c><f ca='1'/></c></row>",
            "<row><c cm=\"\r\"/></row>",
            "<row><c><v\t/></c></row>",
            "<row><c><x:v>1</x:v></c></row>",
            "<row><c/> </row>",
            "<row><c/><!--comment--></row>",
            "<row><c/><?pi?></row>",
            "<row><c/><c><v><![CDATA[1]]></v></c></row>",
            "<row><c/><c><v>1</v><f>2</f></c></row>",
            "<row><c/><c><f>1</f><f>2</f></c></row>",
            "<row><c/><c><v>1</v><v>2</v></c></row>",
            "<row><c/><c><v>&unknown;</v></c></row>",
            "<row><c/><c><f>&amp;&</f></c></row>",
            "<row><c/><c><is><t>&#x110000;</t></is></c></row>",
            "<row><c><v>&bad&amp;</v></c></row>",
            "<row><c/><c><v>\r</v></c></row>",
            "<row><c><is><t>&amp;\r</t></is></c></row>",
            "<row><c><is><t/></is><is><t/></is></c></row>",
            "<row><c><is><t/></is><v/></c></row>",
            "<row><c><f/><is><t/></is></c></row>",
            "<row><c><is><t/><t/></is></c></row>",
            "<row><c><is><r><t>rich</t></r></is></c></row>",
            "<row><c><is><rPh><t>p</t></rPh></is></c></row>",
            "<row><c><is><t/> </is></c></row>",
            r#"<row><c><is><t xml:space="default"/></is></c></row>"#,
            "<row><c><v>1</v ></c></row>",
            "<row><c><f>1</f ></c></row>",
            "<row><c><is><t>1</t ></is></c></row>",
            "<row><c/></row >",
            "<row><c/></c>",
        ] {
            let used = consume(row.as_bytes(), |_| panic!("stored {row}")).unwrap();
            assert_eq!(used, 0, "{row}");
        }
    }

    #[test]
    fn rejects_invalid_utf8_in_text_and_attributes() {
        for input in [
            &b"<row><c><v>\xff</v></c></row>"[..],
            b"<row><c><f>&amp;\xc3</f></c></row>",
            b"<row><c><is><t>\x80</t></is></c></row>",
            b"<row><c cm=\"\xfe\"/></row>",
            b"<row><c><f ca=\"\xff\"/></c></row>",
        ] {
            assert_eq!(consume(input, |_| panic!("stored {input:?}")).unwrap(), 0);
        }
    }

    #[test]
    fn repeated_addresses_can_exceed_the_sheet_width() {
        let count = MAX_COLS as usize + 2;
        let cells = r#"<c r="A1"/>"#.repeat(count);
        let last = r#"<c r="A1" cm="2"><f ca="1">A1&lt;2</f><v /></c>"#;
        let input = format!("<row>{cells}{last}</row>");
        let used = consume(input.as_bytes(), |row| {
            let mut cells = row.drain_cells();
            let extra = cells.nth(count).unwrap();
            assert_eq!(extra.formula.unwrap().1, "A1<2");
            assert_eq!(extra.value_text.as_deref(), Some(""));
            assert!(cells.next().is_none());
            Ok(())
        })
        .unwrap();
        assert_eq!(used, input.len());
        let bad = format!("<row>{cells}{last}<c><v>&bad;</v></c></row>");
        assert_eq!(
            consume(bad.as_bytes(), |_| panic!("stored row")).unwrap(),
            0
        );
    }
}
