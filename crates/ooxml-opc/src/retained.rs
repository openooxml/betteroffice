use std::collections::HashSet;
use std::io::{Cursor, Read};
use std::sync::Arc;

use crate::part_names::{MAX_BYTES, PartNames, TooLarge, names_parts};
use crate::{MAX_ENTRY_COUNT, MAX_TOTAL_UNCOMPRESSED_BYTES, normalized_security_path};

/// The most a read reserves before the part's bytes arrive.
const PREALLOCATED: u64 = 32 * 1024 * 1024;

/// Shared package bytes, retaining owned buffers without copying.
#[derive(Clone, Debug)]
pub struct PackageBytes(PackageBacking);

#[derive(Clone, Debug)]
enum PackageBacking {
    Shared(Arc<[u8]>),
    Owned(Arc<Vec<u8>>),
}

impl From<Arc<[u8]>> for PackageBytes {
    fn from(bytes: Arc<[u8]>) -> Self {
        Self(PackageBacking::Shared(bytes))
    }
}

impl From<Vec<u8>> for PackageBytes {
    fn from(bytes: Vec<u8>) -> Self {
        Self(PackageBacking::Owned(Arc::new(bytes)))
    }
}

impl From<Box<[u8]>> for PackageBytes {
    fn from(bytes: Box<[u8]>) -> Self {
        Self::from(bytes.into_vec())
    }
}

impl From<&[u8]> for PackageBytes {
    fn from(bytes: &[u8]) -> Self {
        Self::from(Arc::<[u8]>::from(bytes))
    }
}

impl AsRef<[u8]> for PackageBytes {
    fn as_ref(&self) -> &[u8] {
        match &self.0 {
            PackageBacking::Shared(bytes) => bytes,
            PackageBacking::Owned(bytes) => bytes.as_slice(),
        }
    }
}

impl std::ops::Deref for PackageBytes {
    type Target = [u8];

    fn deref(&self) -> &Self::Target {
        self.as_ref()
    }
}

/// A package kept whole, its parts inflated one at a time when read. Opening
/// it checks every entry name as [`crate::unzip_parts`] does. A read inflates
/// at most the part's declared size, so a part whose size header lies fails
/// that read. Parts have the names that [`crate::unzip_parts_where`] hands them out under.
#[derive(Clone)]
pub struct RetainedPackage {
    archive: zip::ZipArchive<Cursor<PackageBytes>>,
    parts: Arc<[PackagePart]>,
}

#[derive(Clone, Debug)]
struct PackagePart {
    name: String,
    index: usize,
    size: u64,
    /// Its bytes where it names parts that are handed out under other names.
    renamed: Option<Arc<[u8]>>,
}

impl RetainedPackage {
    pub fn new(bytes: Arc<[u8]>) -> Result<Self, String> {
        Self::from_bytes(bytes.into())
    }

    pub fn from_bytes(bytes: PackageBytes) -> Result<Self, String> {
        let mut archive =
            zip::ZipArchive::new(Cursor::new(bytes)).map_err(|e| format!("bad zip: {e}"))?;
        if archive.len() > MAX_ENTRY_COUNT {
            return Err(format!("zip entry count exceeds {MAX_ENTRY_COUNT}"));
        }
        let mut parts = Vec::with_capacity(archive.len());
        let mut seen_paths = HashSet::new();
        for index in 0..archive.len() {
            let entry = archive
                .by_index_raw(index)
                .map_err(|e| format!("bad zip entry: {e}"))?;
            if entry.is_dir() {
                continue;
            }
            let name = entry
                .name()
                .map_err(|e| format!("bad zip entry name: {e}"))?
                .into_owned();
            let Some(security_path) = normalized_security_path(&name) else {
                return Err(format!("unsafe zip entry path: {name}"));
            };
            if !seen_paths.insert(security_path) {
                return Err(format!("duplicate normalized zip entry path: {name}"));
            }
            parts.push(PackagePart {
                name,
                index,
                size: entry.size(),
                renamed: None,
            });
        }
        let package = Self {
            archive,
            parts: parts.into(),
        };
        Ok(package.under_usual_names()?.unwrap_or(package))
    }

    /// `None` where every part has the name it is handed out under.
    fn under_usual_names(&self) -> Result<Option<Self>, String> {
        let listed: Vec<&str> = self.parts.iter().map(|part| part.name.as_str()).collect();
        let position = |name: &str| self.parts.iter().position(|part| part.name == name);
        let names = PartNames::of(&listed, |name| {
            let limit = usize::try_from(MAX_BYTES).unwrap_or(usize::MAX);
            self.read_prefix(position(name)?, limit).ok()
        });
        let Some(names) = names else {
            return Ok(None);
        };
        let mut left = MAX_BYTES;
        let parts = self.parts.iter().enumerate().map(|(position, part)| {
            let too_large = || format!("links with other names exceed {MAX_BYTES} bytes");
            let renamed = if !names_parts(&part.name) {
                None
            } else if part.size > left {
                return Err(too_large());
            } else if let Ok(bytes) = self.read(position) {
                (names.renamed(&part.name, &bytes, left)).map_err(|TooLarge| too_large())?
            } else {
                None
            };
            left -= renamed.as_ref().map_or(0, |bytes| bytes.len() as u64);
            Ok(PackagePart {
                name: names.of_part(&part.name).to_owned(),
                index: part.index,
                size: renamed
                    .as_ref()
                    .map_or(part.size, |bytes| bytes.len() as u64),
                renamed: renamed.map(Arc::from),
            })
        });
        Ok(Some(Self {
            archive: self.archive.clone(),
            parts: parts.collect::<Result<_, String>>()?,
        }))
    }

    /// The name and declared inflated size of every part, in archive order.
    pub fn parts(&self) -> impl ExactSizeIterator<Item = (&str, u64)> {
        self.parts
            .iter()
            .map(|part| (part.name.as_str(), part.size))
    }

    /// The inflated bytes of the part at `position` in [`RetainedPackage::parts`].
    pub fn read(&self, position: usize) -> Result<Vec<u8>, String> {
        let part = self.part(position)?;
        let mut bytes =
            Vec::with_capacity(usize::try_from(part.size.min(PREALLOCATED)).unwrap_or(0));
        self.inflate(part, part.size + 1, &mut bytes)?;
        if bytes.len() as u64 != part.size {
            return Err(format!(
                "{} inflates to other than its declared {} bytes",
                part.name, part.size
            ));
        }
        Ok(bytes)
    }

    /// At most the first `len` inflated bytes of the part at `position`.
    pub fn read_prefix(&self, position: usize, len: usize) -> Result<Vec<u8>, String> {
        let part = self.part(position)?;
        let limit = part.size.min(len as u64);
        let mut bytes = Vec::with_capacity(usize::try_from(limit.min(PREALLOCATED)).unwrap_or(0));
        self.inflate(part, limit, &mut bytes)?;
        Ok(bytes)
    }

    fn part(&self, position: usize) -> Result<&PackagePart, String> {
        let part = self
            .parts
            .get(position)
            .ok_or_else(|| format!("no package part at {position}"))?;
        if part.size > MAX_TOTAL_UNCOMPRESSED_BYTES {
            return Err(format!(
                "inflated size exceeds {MAX_TOTAL_UNCOMPRESSED_BYTES} bytes"
            ));
        }
        Ok(part)
    }

    fn inflate(&self, part: &PackagePart, limit: u64, out: &mut Vec<u8>) -> Result<(), String> {
        if let Some(bytes) = &part.renamed {
            let limit = usize::try_from(limit)
                .unwrap_or(usize::MAX)
                .min(bytes.len());
            out.extend_from_slice(&bytes[..limit]);
            return Ok(());
        }
        let mut archive = self.archive.clone();
        let entry = archive
            .by_index(part.index)
            .map_err(|e| format!("bad zip entry {}: {e}", part.name))?;
        entry
            .take(limit)
            .read_to_end(out)
            .map_err(|e| format!("read failed for {}: {e}", part.name))?;
        Ok(())
    }
}

impl std::fmt::Debug for RetainedPackage {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("RetainedPackage")
            .field("parts", &self.parts.len())
            .finish()
    }
}

#[cfg(test)]
mod tests {
    use std::io::Write;

    use super::*;
    use crate::{rezip_parts, unzip_parts};

    fn package(entries: &[(&str, &[u8])]) -> Arc<[u8]> {
        let entries: Vec<(String, Vec<u8>)> = entries
            .iter()
            .map(|(name, bytes)| ((*name).to_owned(), bytes.to_vec()))
            .collect();
        rezip_parts(&entries).unwrap().into()
    }

    #[test]
    fn reads_each_part_as_unzip_inflates_it() {
        let bytes = package(&[
            ("word/document.xml", b"<w:document/>"),
            ("word/media/image1.png", &[0x89, 0x50, 0x4e, 0x47, 1, 2, 3]),
        ]);
        let retained = RetainedPackage::new(Arc::clone(&bytes)).unwrap();
        let eager = unzip_parts(&bytes).unwrap();
        assert_eq!(
            retained.parts().map(|(name, _)| name).collect::<Vec<_>>(),
            ["word/document.xml", "word/media/image1.png"]
        );
        for (position, (name, data)) in eager.iter().enumerate() {
            assert_eq!(
                retained.parts().nth(position).unwrap(),
                (name.as_str(), data.len() as u64)
            );
            assert_eq!(&retained.read(position).unwrap(), data);
        }
        assert_eq!(
            retained.read_prefix(1, 4).unwrap(),
            [0x89, 0x50, 0x4e, 0x47]
        );
        assert_eq!(retained.read_prefix(0, 1024).unwrap(), b"<w:document/>");
        assert!(retained.read(2).is_err());
    }

    #[test]
    fn owned_buffers_keep_their_allocation_when_retained_and_cloned() {
        let entries = [("word/document.xml".to_owned(), b"<w:document/>".to_vec())];
        let mut bytes = rezip_parts(&entries).unwrap();
        bytes.reserve(1024);
        let pointer = bytes.as_ptr();
        let bytes = PackageBytes::from(bytes);
        assert_eq!(bytes.as_ptr(), pointer);
        let cloned = bytes.clone();
        drop(bytes);
        assert_eq!(cloned.as_ptr(), pointer);
        let retained = RetainedPackage::from_bytes(cloned).unwrap();
        assert_eq!(
            retained.archive.clone().into_inner().get_ref().as_ptr(),
            pointer
        );
        let cloned = retained.clone();
        drop(retained);
        assert_eq!(
            cloned.archive.clone().into_inner().get_ref().as_ptr(),
            pointer
        );
        assert_eq!(cloned.read(0).unwrap(), entries[0].1);
        assert_eq!(cloned.read_prefix(0, 4).unwrap(), b"<w:d");

        let bytes = b"boxed bytes".to_vec().into_boxed_slice();
        let pointer = bytes.as_ptr();
        let bytes = PackageBytes::from(bytes);
        assert_eq!(bytes.as_ptr(), pointer);
        assert_eq!(bytes.as_ref(), b"boxed bytes");
    }

    #[test]
    fn owned_and_shared_packages_return_identical_reads_and_errors() {
        let bytes = package(&[
            ("word/document.xml", b"<w:document/>"),
            ("word/media/image1.png", &[0x89, 0x50, 0x4e, 0x47, 1, 2, 3]),
        ]);
        let shared = RetainedPackage::new(bytes.clone()).unwrap();
        assert_eq!(
            shared.archive.clone().into_inner().get_ref().as_ptr(),
            bytes.as_ptr()
        );
        let owned = RetainedPackage::from_bytes(bytes.to_vec().into()).unwrap();
        assert_eq!(
            owned.parts().collect::<Vec<_>>(),
            shared.parts().collect::<Vec<_>>()
        );
        for position in 0..=shared.parts().len() {
            assert_eq!(owned.read(position), shared.read(position));
            for len in [0, 1, 4, 1024] {
                assert_eq!(
                    owned.read_prefix(position, len),
                    shared.read_prefix(position, len)
                );
            }
        }
        for bytes in [b"".as_slice(), b"not a zip", b"PK\x03\x04"] {
            assert_eq!(
                RetainedPackage::from_bytes(bytes.to_vec().into()).unwrap_err(),
                RetainedPackage::new(Arc::from(bytes)).unwrap_err()
            );
        }
    }

    #[test]
    fn refuses_what_unzip_refuses() {
        let mut cursor = Cursor::new(Vec::new());
        {
            let mut writer = zip::ZipWriter::new(&mut cursor);
            writer
                .start_file("../escape.xml", zip::write::SimpleFileOptions::default())
                .unwrap();
            writer.write_all(b"x").unwrap();
            writer.finish().unwrap();
        }
        let bytes: Arc<[u8]> = cursor.into_inner().into();
        let error = RetainedPackage::new(bytes.clone()).unwrap_err();
        assert!(error.contains("unsafe"));
        assert_eq!(
            RetainedPackage::from_bytes(bytes.to_vec().into()).unwrap_err(),
            error
        );
    }
}
