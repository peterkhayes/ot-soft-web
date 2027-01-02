//! A minimal ZIP writer (stored entries, no compression), so the web version can hand over a
//! run's `FilesFor<name>` folder as one download. Output files are small text, so storing
//! them uncompressed costs little and keeps this dependency-free.

use chrono::{Datelike, Local, Timelike};
use wasm_bindgen::prelude::*;

/// General-purpose flag bit 11: file names are UTF-8.
const FLAG_UTF8: u16 = 1 << 11;
/// "Version needed to extract": 2.0.
const VERSION: u16 = 20;

struct Entry {
    name: String,
    crc: u32,
    size: u32,
    offset: u32,
}

/// Builds a ZIP archive one file at a time. `add_file` paths use `/` separators;
/// a path such as `FilesForX/XDraftOutput.txt` unzips into a `FilesForX` folder.
#[wasm_bindgen]
pub struct ZipBuilder {
    data: Vec<u8>,
    entries: Vec<Entry>,
    dos_time: u16,
    dos_date: u16,
}

impl Default for ZipBuilder {
    fn default() -> Self {
        Self::new()
    }
}

#[wasm_bindgen]
impl ZipBuilder {
    /// An empty archive whose entries are stamped with the current local time.
    #[wasm_bindgen(constructor)]
    pub fn new() -> ZipBuilder {
        let now = Local::now().naive_local();
        let year = (now.year().clamp(1980, 2107) - 1980) as u16;
        ZipBuilder {
            data: Vec::new(),
            entries: Vec::new(),
            dos_time: ((now.hour() as u16) << 11)
                | ((now.minute() as u16) << 5)
                | (now.second() as u16 / 2),
            dos_date: (year << 9) | ((now.month() as u16) << 5) | now.day() as u16,
        }
    }

    /// Append a file. Panics past 4 GiB, far beyond any OTSoft output.
    pub fn add_file(&mut self, path: &str, bytes: &[u8]) {
        let crc = crc32(bytes);
        let size = u32::try_from(bytes.len()).expect("zip entry over 4 GiB");
        let offset = u32::try_from(self.data.len()).expect("zip archive over 4 GiB");
        let name = path.as_bytes();

        let d = &mut self.data;
        put32(d, 0x0403_4b50); // local file header
        put16(d, VERSION);
        put16(d, FLAG_UTF8);
        put16(d, 0); // stored
        put16(d, self.dos_time);
        put16(d, self.dos_date);
        put32(d, crc);
        put32(d, size);
        put32(d, size);
        put16(d, name.len() as u16);
        put16(d, 0); // extra field length
        d.extend_from_slice(name);
        d.extend_from_slice(bytes);

        self.entries.push(Entry {
            name: path.to_string(),
            crc,
            size,
            offset,
        });
    }

    /// The finished archive.
    pub fn finish(self) -> Vec<u8> {
        let mut d = self.data;
        let central_start = d.len() as u32;
        for e in &self.entries {
            let name = e.name.as_bytes();
            put32(&mut d, 0x0201_4b50); // central directory header
            put16(&mut d, VERSION); // version made by
            put16(&mut d, VERSION);
            put16(&mut d, FLAG_UTF8);
            put16(&mut d, 0); // stored
            put16(&mut d, self.dos_time);
            put16(&mut d, self.dos_date);
            put32(&mut d, e.crc);
            put32(&mut d, e.size);
            put32(&mut d, e.size);
            put16(&mut d, name.len() as u16);
            put16(&mut d, 0); // extra
            put16(&mut d, 0); // comment
            put16(&mut d, 0); // disk number
            put16(&mut d, 0); // internal attributes
            put32(&mut d, 0); // external attributes
            put32(&mut d, e.offset);
            d.extend_from_slice(name);
        }
        let central_size = d.len() as u32 - central_start;
        let count = self.entries.len() as u16;
        put32(&mut d, 0x0605_4b50); // end of central directory
        put16(&mut d, 0);
        put16(&mut d, 0);
        put16(&mut d, count);
        put16(&mut d, count);
        put32(&mut d, central_size);
        put32(&mut d, central_start);
        put16(&mut d, 0); // comment length
        d
    }
}

fn put16(d: &mut Vec<u8>, v: u16) {
    d.extend_from_slice(&v.to_le_bytes());
}

fn put32(d: &mut Vec<u8>, v: u32) {
    d.extend_from_slice(&v.to_le_bytes());
}

/// CRC-32 (IEEE), as ZIP requires.
fn crc32(bytes: &[u8]) -> u32 {
    let mut crc = !0u32;
    for &b in bytes {
        crc ^= b as u32;
        for _ in 0..8 {
            crc = (crc >> 1) ^ (0xEDB8_8320 & (crc & 1).wrapping_neg());
        }
    }
    !crc
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn crc32_matches_reference() {
        assert_eq!(crc32(b""), 0);
        assert_eq!(crc32(b"123456789"), 0xCBF4_3926);
    }

    #[test]
    fn archive_lists_each_file_once_with_its_bytes() {
        let mut zip = ZipBuilder::new();
        zip.add_file("FilesForX/a.txt", b"hello");
        zip.add_file("FilesForX/b.txt", b"");
        let bytes = zip.finish();

        // Local headers, then the central directory, then the end record.
        assert_eq!(&bytes[0..4], &0x0403_4b50u32.to_le_bytes());
        let end = bytes.len() - 22;
        assert_eq!(&bytes[end..end + 4], &0x0605_4b50u32.to_le_bytes());
        let count = u16::from_le_bytes([bytes[end + 10], bytes[end + 11]]);
        assert_eq!(count, 2);
        let central_start =
            u32::from_le_bytes(bytes[end + 16..end + 20].try_into().unwrap()) as usize;
        assert_eq!(
            &bytes[central_start..central_start + 4],
            &0x0201_4b50u32.to_le_bytes()
        );

        // The first file's data follows its 30-byte header and name.
        let name_len = "FilesForX/a.txt".len();
        assert_eq!(&bytes[30..30 + name_len], b"FilesForX/a.txt");
        assert_eq!(&bytes[30 + name_len..30 + name_len + 5], b"hello");
    }
}
