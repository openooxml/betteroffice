use std::collections::HashSet;

use super::sfnt::{i16_at, read, u16_at};

const STANDARD_STRINGS: &str = "
.notdef space exclam quotedbl numbersign dollar percent ampersand quoteright parenleft
parenright asterisk plus comma hyphen period slash zero one two three four five six seven
eight nine colon semicolon less equal greater question at A B C D E F G H I J K L M N O
P Q R S T U V W X Y Z bracketleft backslash bracketright asciicircum underscore quoteleft
a b c d e f g h i j k l m n o p q r s t u v w x y z braceleft bar braceright asciitilde
exclamdown cent sterling fraction yen florin section currency quotesingle quotedblleft
guillemotleft guilsinglleft guilsinglright fi fl endash dagger daggerdbl periodcentered
paragraph bullet quotesinglbase quotedblbase quotedblright guillemotright ellipsis
perthousand questiondown grave acute circumflex tilde macron breve dotaccent dieresis ring
cedilla hungarumlaut ogonek caron emdash AE ordfeminine Lslash Oslash OE ordmasculine ae
dotlessi lslash oslash oe germandbls onesuperior logicalnot mu trademark Eth onehalf
plusminus Thorn onequarter divide brokenbar degree thorn threequarters twosuperior
registered minus eth multiply threesuperior copyright Aacute Acircumflex Adieresis Agrave
Aring Atilde Ccedilla Eacute Ecircumflex Edieresis Egrave Iacute Icircumflex Idieresis
Igrave Ntilde Oacute Ocircumflex Odieresis Ograve Otilde Scaron Uacute Ucircumflex Udieresis
Ugrave Yacute Ydieresis Zcaron aacute acircumflex adieresis agrave aring atilde ccedilla
eacute ecircumflex edieresis egrave iacute icircumflex idieresis igrave ntilde oacute
ocircumflex odieresis ograve otilde scaron uacute ucircumflex udieresis ugrave yacute
ydieresis zcaron exclamsmall Hungarumlautsmall dollaroldstyle dollarsuperior ampersandsmall
Acutesmall parenleftsuperior parenrightsuperior twodotenleader onedotenleader zerooldstyle
oneoldstyle twooldstyle threeoldstyle fouroldstyle fiveoldstyle sixoldstyle sevenoldstyle
eightoldstyle nineoldstyle commasuperior threequartersemdash periodsuperior questionsmall
asuperior bsuperior centsuperior dsuperior esuperior isuperior lsuperior msuperior nsuperior
osuperior rsuperior ssuperior tsuperior ff ffi ffl parenleftinferior parenrightinferior
Circumflexsmall hyphensuperior Gravesmall Asmall Bsmall Csmall Dsmall Esmall Fsmall Gsmall
Hsmall Ismall Jsmall Ksmall Lsmall Msmall Nsmall Osmall Psmall Qsmall Rsmall Ssmall
Tsmall Usmall Vsmall Wsmall Xsmall Ysmall Zsmall colonmonetary onefitted rupiah Tildesmall
exclamdownsmall centoldstyle Lslashsmall Scaronsmall Zcaronsmall Dieresissmall Brevesmall
Caronsmall Dotaccentsmall Macronsmall figuredash hypheninferior Ogoneksmall Ringsmall
Cedillasmall questiondownsmall oneeighth threeeighths fiveeighths seveneighths onethird
twothirds zerosuperior foursuperior fivesuperior sixsuperior sevensuperior eightsuperior
ninesuperior zeroinferior oneinferior twoinferior threeinferior fourinferior fiveinferior
sixinferior seveninferior eightinferior nineinferior centinferior dollarinferior
periodinferior commainferior Agravesmall Aacutesmall Acircumflexsmall Atildesmall
Adieresissmall Aringsmall AEsmall Ccedillasmall Egravesmall Eacutesmall Ecircumflexsmall
Edieresissmall Igravesmall Iacutesmall Icircumflexsmall Idieresissmall Ethsmall Ntildesmall
Ogravesmall Oacutesmall Ocircumflexsmall Otildesmall Odieresissmall OEsmall Oslashsmall
Ugravesmall Uacutesmall Ucircumflexsmall Udieresissmall Yacutesmall Thornsmall Ydieresissmall
001.000 001.001 001.002 001.003 Black Bold Book Light Medium Regular Roman Semibold
";

/// The glyph addressing of a CFF 1 outline program.
pub(super) struct Cff<'a> {
    pub(super) registry: &'a [u8],
    pub(super) ordering: &'a [u8],
    pub(super) supplement: i32,
    charset: Option<Vec<u16>>,
}

impl<'a> Cff<'a> {
    /// Reads the Top DICT and the CID charset of a single OpenType CFF font.
    pub(super) fn parse(data: &'a [u8], glyph_count: u16) -> Option<Self> {
        let [major, minor, header, off_size] = read(data, 0)?;
        if major != 1 || minor != 0 || header < 4 || !(1..=4).contains(&off_size) {
            return None;
        }
        let (names, rest) = Index::parse(data.get(usize::from(header)..)?)?;
        let (top, rest) = Index::parse(rest)?;
        let (strings, rest) = Index::parse(rest)?;
        let (_, after_indexes) = Index::parse(rest)?;
        if names.len() != 1 || top.len() != 1 {
            return None;
        }
        let dict = TopDict::parse(top.get(0)?)?;
        let index_end = data.len() - after_indexes.len();
        let charstrings_offset = dict.charstrings?;
        if charstrings_offset < index_end {
            return None;
        }
        let (charstrings, after_charstrings) = Index::parse(data.get(charstrings_offset..)?)?;
        if charstrings.len() != usize::from(glyph_count) {
            return None;
        }
        let charset = match dict.charset.unwrap_or_default() {
            offset @ 0..=2 if dict.ros.is_none() => {
                if glyph_count > [229, 166, 87][offset] {
                    return None;
                }
                None
            }
            offset if offset >= index_end => {
                let end = if offset < charstrings_offset {
                    charstrings_offset
                } else if offset >= data.len() - after_charstrings.len() {
                    data.len()
                } else {
                    return None;
                };
                Some(read_charset(data.get(offset..end)?, glyph_count)?)
            }
            _ => return None,
        };
        if let Some([registry, ordering, supplement]) = dict.ros {
            let registry = strings.string(registry)?;
            let ordering = strings.string(ordering)?;
            if registry.is_empty() || ordering.is_empty() || supplement < 0 {
                return None;
            }
            let charset = charset?;
            let mut used = HashSet::with_capacity(charset.len());
            if charset.iter().any(|&cid| !used.insert(cid)) {
                return None;
            }
            Some(Self {
                registry,
                ordering,
                supplement,
                charset: Some(charset),
            })
        } else {
            Some(Self {
                registry: b"Adobe",
                ordering: b"Identity",
                supplement: 0,
                charset: None,
            })
        }
    }

    pub(super) fn is_cid_keyed(&self) -> bool {
        self.charset.is_some()
    }

    /// Returns the native CFF CID of an original glyph.
    pub(super) fn cid(&self, gid: u16) -> u16 {
        self.charset
            .as_ref()
            .map_or(gid, |cids| cids[usize::from(gid)])
    }
}

struct Index<'a> {
    offsets: &'a [u8],
    size: usize,
    data: &'a [u8],
}

impl<'a> Index<'a> {
    fn parse(bytes: &'a [u8]) -> Option<(Self, &'a [u8])> {
        let count = usize::from(u16_at(bytes, 0)?);
        if count == 0 {
            return Some((
                Self {
                    offsets: &[],
                    size: 1,
                    data: &[],
                },
                bytes.get(2..)?,
            ));
        }
        let size = usize::from(*bytes.get(2)?);
        if !(1..=4).contains(&size) {
            return None;
        }
        let data_start = 3 + (count + 1) * size;
        let offsets = bytes.get(3..data_start)?;
        let mut previous = 1;
        for (index, chunk) in offsets.chunks_exact(size).enumerate() {
            let offset = index_offset(chunk)?;
            if offset < previous || (index == 0 && offset != 1) {
                return None;
            }
            previous = offset;
        }
        let end = data_start.checked_add(previous - 1)?;
        Some((
            Self {
                offsets,
                size,
                data: bytes.get(data_start..end)?,
            },
            bytes.get(end..)?,
        ))
    }

    fn len(&self) -> usize {
        (self.offsets.len() / self.size).saturating_sub(1)
    }

    fn get(&self, index: usize) -> Option<&'a [u8]> {
        if index >= self.len() {
            return None;
        }
        let offset = index * self.size;
        let first = index_offset(self.offsets.get(offset..offset + self.size)?)?;
        let last = index_offset(
            self.offsets
                .get(offset + self.size..offset + 2 * self.size)?,
        )?;
        self.data.get(first - 1..last - 1)
    }

    fn string(&self, sid: i32) -> Option<&'a [u8]> {
        let sid = usize::try_from(sid).ok()?;
        if sid < 391 {
            STANDARD_STRINGS
                .split_ascii_whitespace()
                .nth(sid)
                .map(str::as_bytes)
        } else {
            self.get(sid - 391)
        }
    }
}

fn index_offset(chunk: &[u8]) -> Option<usize> {
    let mut bytes = [0; 4];
    bytes
        .get_mut(4usize.checked_sub(chunk.len())?..)?
        .copy_from_slice(chunk);
    usize::try_from(u32::from_be_bytes(bytes)).ok()
}

#[derive(Default)]
struct TopDict {
    ros: Option<[i32; 3]>,
    charset: Option<usize>,
    charstrings: Option<usize>,
}

impl TopDict {
    fn parse(data: &[u8]) -> Option<Self> {
        let mut dict = Self::default();
        let mut args = Vec::new();
        let mut pos = 0;
        while let Some(&byte) = data.get(pos) {
            pos += 1;
            let operand = match byte {
                28 => {
                    let value = i16_at(data, pos)?;
                    pos += 2;
                    Some(i32::from(value))
                }
                29 => {
                    let value = read(data, pos).map(i32::from_be_bytes)?;
                    pos += 4;
                    Some(value)
                }
                30 => {
                    loop {
                        let byte = *data.get(pos)?;
                        pos += 1;
                        if byte >> 4 == 15 || byte & 15 == 15 {
                            break;
                        }
                    }
                    None
                }
                32..=246 => Some(i32::from(byte) - 139),
                247..=254 => {
                    let next = i32::from(*data.get(pos)?);
                    pos += 1;
                    Some(if byte <= 250 {
                        (i32::from(byte) - 247) * 256 + next + 108
                    } else {
                        -((i32::from(byte) - 251) * 256 + next + 108)
                    })
                }
                0..=21 => {
                    match byte {
                        12 => {
                            let op = *data.get(pos)?;
                            pos += 1;
                            if op == 30 {
                                let [Some(a), Some(b), Some(c)] = args.as_slice() else {
                                    return None;
                                };
                                dict.ros = Some([*a, *b, *c]);
                            }
                        }
                        15 | 17 => {
                            let [Some(offset)] = args.as_slice() else {
                                return None;
                            };
                            let offset = Some(usize::try_from(*offset).ok()?);
                            if byte == 15 {
                                dict.charset = offset;
                            } else {
                                dict.charstrings = offset;
                            }
                        }
                        _ => {}
                    }
                    args.clear();
                    continue;
                }
                _ => return None,
            };
            if args.len() == 48 {
                return None;
            }
            args.push(operand);
        }
        args.is_empty().then_some(dict)
    }
}

fn read_charset(data: &[u8], count: u16) -> Option<Vec<u16>> {
    let (&format, mut records) = data.split_first()?;
    let size = match format {
        0 => 2,
        1 => 3,
        2 => 4,
        _ => return None,
    };
    let count = usize::from(count);
    let mut cids = Vec::with_capacity(count);
    cids.push(0);
    while cids.len() < count {
        let record = records.get(..size)?;
        let first = u16_at(record, 0)?;
        let left = match format {
            0 => 0,
            1 => u16::from(record[2]),
            _ => u16_at(record, 2)?,
        };
        if cids.len() + usize::from(left) >= count {
            return None;
        }
        cids.extend(first..=first.checked_add(left)?);
        records = &records[size..];
    }
    Some(cids)
}
