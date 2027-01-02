//! The objects of a written file.

use std::collections::BTreeMap;
use std::io::Read;

pub fn find(bytes: &[u8], text: &str, from: usize) -> Option<usize> {
    let found = bytes[from..]
        .windows(text.len())
        .position(|part| part == text.as_bytes());
    found.map(|at| from + at)
}

pub fn number(text: &str, key: &str) -> usize {
    let rest = &text[text.find(key).unwrap() + key.len()..];
    let digits: String = rest
        .trim_start()
        .chars()
        .take_while(char::is_ascii_digit)
        .collect();
    digits.parse().unwrap()
}

/// The dictionary and the inflated data of the stream object that starts at `start`.
pub fn stream(bytes: &[u8], start: usize) -> (String, Vec<u8>) {
    let at = find(bytes, "stream\n", start).unwrap();
    let dict = String::from_utf8_lossy(&bytes[start..at]).into_owned();
    let data = &bytes[at + 7..][..number(&dict, "/Length")];
    let mut inflated = Vec::new();
    flate2::read::ZlibDecoder::new(data)
        .read_to_end(&mut inflated)
        .unwrap();
    (dict, inflated)
}

/// Every object of a file as its cross-reference stream finds it.
pub fn objects(bytes: &[u8]) -> BTreeMap<usize, String> {
    let tail = String::from_utf8_lossy(&bytes[bytes.len() - 40..]).into_owned();
    let (dict, entries) = stream(bytes, number(&tail, "startxref"));
    assert!(dict.contains("/XRef"), "{dict}");
    let size = number(&dict, "/Size");
    let width = entries.len() / size;
    assert_eq!(entries.len(), size * width);
    let field = |entry: &[u8]| {
        entry[1..width - 2]
            .iter()
            .fold(0, |value, &byte| value << 8 | usize::from(byte))
    };
    let entries: Vec<_> = entries.chunks_exact(width).collect();
    let mut found = BTreeMap::new();
    for (id, entry) in entries.iter().enumerate() {
        let index = usize::from(entry[width - 2]) << 8 | usize::from(entry[width - 1]);
        let text = match entry[0] {
            1 => {
                let start = field(entry);
                let end = find(bytes, "endobj", start).unwrap();
                let text = String::from_utf8_lossy(&bytes[start..end]).into_owned();
                let head = format!("{id} 0 obj");
                assert!(text.starts_with(&head), "object {id} at {start}: {text}");
                text[head.len()..].to_owned()
            }
            2 => {
                let holder = entries[field(entry)];
                assert_eq!(holder[0], 1);
                let (dict, data) = stream(bytes, field(holder));
                assert!(dict.contains("/ObjStm"), "{dict}");
                let first = number(&dict, "/First");
                let head: Vec<usize> = std::str::from_utf8(&data[..first])
                    .unwrap()
                    .split_whitespace()
                    .map(|part| part.parse().unwrap())
                    .collect();
                assert_eq!(head.len(), 2 * number(&dict, "/N"));
                assert_eq!(head[2 * index], id);
                let end = head
                    .get(2 * index + 3)
                    .map_or(data.len(), |end| first + end);
                String::from_utf8_lossy(&data[first + head[2 * index + 1]..end]).into_owned()
            }
            _ => {
                assert_eq!(id, 0, "every object has a place");
                assert_eq!(field(entry), 0);
                continue;
            }
        };
        let text = text.split_whitespace().collect::<Vec<_>>().join(" ");
        let text = text
            .replace(" /", "/")
            .replace(" [", "[")
            .replace("[ ", "[");
        found.insert(id, text);
    }
    found
}

pub fn with<'a>(objects: &'a BTreeMap<usize, String>, text: &str) -> (usize, &'a str) {
    let mut found = objects.iter().filter(|(_, object)| object.contains(text));
    let (&id, object) = found
        .next()
        .unwrap_or_else(|| panic!("no object with {text}"));
    assert!(found.next().is_none(), "two objects with {text}");
    (id, object)
}

pub fn page_content(bytes: &[u8], objects: &BTreeMap<usize, String>, page: usize) -> String {
    let pages: Vec<_> = objects
        .values()
        .filter(|object| object.contains("/Type/Page/"))
        .collect();
    let id = number(pages[page], "/Contents");
    let start = find(bytes, &format!("\n{id} 0 obj"), 0).unwrap();
    String::from_utf8(stream(bytes, start).1).unwrap()
}
