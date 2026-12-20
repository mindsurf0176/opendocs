use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};
use std::io::{Cursor, Write};
use tauri::ipc::{InvokeBody, Request};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, DateTime, ZipArchive, ZipWriter};

const FRAME_MAGIC: &[u8; 4] = b"ODZP";
const MAX_NATIVE_ZIP_BYTES: usize = 128 * 1024 * 1024;

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ZipPartUpdate {
    pub path: String,
    pub data: Vec<u8>,
    #[serde(default)]
    pub store: bool,
}

#[derive(Debug, Clone, Serialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct ZipEntryMeta {
    pub name: String,
    pub size: u64,
    pub compressed_size: u64,
    pub is_dir: bool,
}

fn validate_entry_path(path: &str) -> Result<(), String> {
    if path.is_empty() || path.starts_with('/') || path.starts_with('\\') || path.contains('\0') {
        return Err(format!("invalid zip entry path: {path}"));
    }
    if path.split(&['/', '\\'][..]).any(|seg| seg == "..") {
        return Err(format!("path traversal is not allowed: {path}"));
    }
    Ok(())
}

fn read_u32_le(buf: &[u8], cursor: &mut usize) -> Result<usize, String> {
    let end = cursor
        .checked_add(4)
        .ok_or_else(|| "frame length overflow".to_owned())?;
    if end > buf.len() {
        return Err("truncated zip patch frame".to_owned());
    }
    let val = u32::from_le_bytes([
        buf[*cursor],
        buf[*cursor + 1],
        buf[*cursor + 2],
        buf[*cursor + 3],
    ]);
    *cursor = end;
    usize::try_from(val).map_err(|_| "frame field exceeds addressable memory".to_owned())
}

fn read_slice<'a>(buf: &'a [u8], cursor: &mut usize, len: usize) -> Result<&'a [u8], String> {
    let end = cursor
        .checked_add(len)
        .ok_or_else(|| "frame slice overflow".to_owned())?;
    if end > buf.len() {
        return Err("truncated zip patch frame".to_owned());
    }
    let slice = &buf[*cursor..end];
    *cursor = end;
    Ok(slice)
}

pub fn patch_zip_frame(frame: &[u8]) -> Result<Vec<u8>, String> {
    if frame.len() > MAX_NATIVE_ZIP_BYTES {
        return Err("zip patch frame exceeds 128 MiB limit".to_owned());
    }
    let mut cursor = 0usize;
    let magic = read_slice(frame, &mut cursor, 4)?;
    if magic != FRAME_MAGIC {
        return Err("invalid zip patch frame magic".to_owned());
    }
    let original_len = read_u32_le(frame, &mut cursor)?;
    let original = read_slice(frame, &mut cursor, original_len)?;
    let update_count = read_u32_le(frame, &mut cursor)?;
    let mut updates = Vec::with_capacity(update_count.min(4096));
    for _ in 0..update_count {
        let path_len = read_u32_le(frame, &mut cursor)?;
        let path_bytes = read_slice(frame, &mut cursor, path_len)?;
        let path = std::str::from_utf8(path_bytes)
            .map_err(|_| "zip update path is not valid UTF-8".to_owned())?
            .to_owned();
        let store_byte = read_slice(frame, &mut cursor, 1)?[0];
        let store = match store_byte {
            0 => false,
            1 => true,
            _ => return Err(format!("invalid store flag: {store_byte}")),
        };
        let data_len = read_u32_le(frame, &mut cursor)?;
        let data = read_slice(frame, &mut cursor, data_len)?.to_vec();
        updates.push(ZipPartUpdate { path, data, store });
    }
    if cursor != frame.len() {
        return Err("unexpected trailing bytes in zip patch frame".to_owned());
    }
    patch_zip_bytes(original, &updates)
}

pub fn patch_zip_bytes(original: &[u8], updates: &[ZipPartUpdate]) -> Result<Vec<u8>, String> {
    let mut seen = HashSet::new();
    let mut update_map: HashMap<&str, &ZipPartUpdate> = HashMap::with_capacity(updates.len());
    for update in updates {
        validate_entry_path(&update.path)?;
        if !seen.insert(update.path.as_str()) {
            return Err(format!("duplicate zip update path: {}", update.path));
        }
        update_map.insert(update.path.as_str(), update);
    }

    let mut archive = ZipArchive::new(Cursor::new(original))
        .map_err(|e| format!("failed to open zip archive: {e}"))?;
    let mut output = Vec::with_capacity(original.len());
    {
        let mut writer = ZipWriter::new(Cursor::new(&mut output));

        // OCF / HWPX requires `mimetype` as the first uncompressed entry.
        if let Some(mimetype) = update_map.get("mimetype") {
            let opts = SimpleFileOptions::default()
                .compression_method(CompressionMethod::Stored)
                .last_modified_time(DateTime::default());
            writer
                .start_file("mimetype", opts)
                .map_err(|e| format!("failed to write mimetype header: {e}"))?;
            writer
                .write_all(&mimetype.data)
                .map_err(|e| format!("failed to write mimetype payload: {e}"))?;
        }

        for idx in 0..archive.len() {
            let entry = archive
                .by_index_raw(idx)
                .map_err(|e| format!("failed to read zip entry {idx}: {e}"))?;
            if update_map.contains_key(entry.name()) {
                continue;
            }
            writer
                .raw_copy_file(entry)
                .map_err(|e| format!("failed to copy zip entry {idx}: {e}"))?;
        }

        for update in updates {
            if update.path == "mimetype" {
                continue;
            }
            let method = if update.store {
                CompressionMethod::Stored
            } else {
                CompressionMethod::Deflated
            };
            let opts = SimpleFileOptions::default()
                .compression_method(method)
                .last_modified_time(DateTime::default());
            writer
                .start_file(&update.path, opts)
                .map_err(|e| format!("failed to start zip entry {}: {e}", update.path))?;
            writer
                .write_all(&update.data)
                .map_err(|e| format!("failed to write zip entry {}: {e}", update.path))?;
        }

        writer
            .finish()
            .map_err(|e| format!("failed to finalize zip archive: {e}"))?;
    }
    Ok(output)
}

pub fn inspect_zip_entries(bytes: &[u8]) -> Result<Vec<ZipEntryMeta>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| format!("failed to open zip archive: {e}"))?;
    let mut entries = Vec::with_capacity(archive.len());
    for idx in 0..archive.len() {
        let entry = archive
            .by_index_raw(idx)
            .map_err(|e| format!("failed to inspect zip entry {idx}: {e}"))?;
        entries.push(ZipEntryMeta {
            name: entry.name().to_owned(),
            size: entry.size(),
            compressed_size: entry.compressed_size(),
            is_dir: entry.is_dir(),
        });
    }
    Ok(entries)
}

#[tauri::command]
pub async fn patch_zip_parts(request: Request<'_>) -> Result<tauri::ipc::Response, String> {
    let frame = match request.body() {
        InvokeBody::Raw(bytes) if bytes.len() <= MAX_NATIVE_ZIP_BYTES => bytes.clone(),
        InvokeBody::Raw(_) => return Err("ZIP 패치 요청이 128 MiB 한도를 초과했습니다.".to_owned()),
        _ => return Err("바이너리 ZIP 패치 요청 형식이 아닙니다.".to_owned()),
    };
    tauri::async_runtime::spawn_blocking(move || patch_zip_frame(&frame))
        .await
        .map_err(|_| "ZIP 패치 작업이 중단되었습니다.".to_owned())?
        .map(tauri::ipc::Response::new)
}

#[tauri::command]
pub async fn inspect_zip_manifest(request: Request<'_>) -> Result<Vec<ZipEntryMeta>, String> {
    let bytes = match request.body() {
        InvokeBody::Raw(bytes) if bytes.len() <= MAX_NATIVE_ZIP_BYTES => bytes.clone(),
        InvokeBody::Raw(_) => return Err("ZIP 파일이 128 MiB 한도를 초과했습니다.".to_owned()),
        _ => return Err("바이너리 ZIP 조회 요청 형식이 아닙니다.".to_owned()),
    };
    tauri::async_runtime::spawn_blocking(move || inspect_zip_entries(&bytes))
        .await
        .map_err(|_| "ZIP 목록 조회 작업이 중단되었습니다.".to_owned())?
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Read;

    fn sample_archive() -> Vec<u8> {
        let mut buf = Vec::new();
        {
            let mut writer = ZipWriter::new(Cursor::new(&mut buf));
            let deflated = SimpleFileOptions::default()
                .compression_method(CompressionMethod::Deflated)
                .last_modified_time(DateTime::default());
            let stored = SimpleFileOptions::default()
                .compression_method(CompressionMethod::Stored)
                .last_modified_time(DateTime::default());
            writer.start_file("word/document.xml", deflated).unwrap();
            writer
                .write_all(b"<w:document><w:p>old</w:p></w:document>")
                .unwrap();
            writer.start_file("word/media/img.png", stored).unwrap();
            writer
                .write_all(&[0x89, 0x50, 0x4E, 0x47, 1, 2, 3, 4])
                .unwrap();
            writer.finish().unwrap();
        }
        buf
    }

    fn encode_frame(orig: &[u8], updates: &[(&str, bool, &[u8])]) -> Vec<u8> {
        let mut out = Vec::new();
        out.extend_from_slice(FRAME_MAGIC);
        out.extend_from_slice(&(orig.len() as u32).to_le_bytes());
        out.extend_from_slice(orig);
        out.extend_from_slice(&(updates.len() as u32).to_le_bytes());
        for (path, store, data) in updates {
            out.extend_from_slice(&(path.len() as u32).to_le_bytes());
            out.extend_from_slice(path.as_bytes());
            out.push(if *store { 1 } else { 0 });
            out.extend_from_slice(&(data.len() as u32).to_le_bytes());
            out.extend_from_slice(data);
        }
        out
    }

    #[test]
    fn patches_xml_and_preserves_untouched_binary_via_raw_copy() {
        let orig = sample_archive();
        let patched = patch_zip_bytes(
            &orig,
            &[ZipPartUpdate {
                path: "word/document.xml".into(),
                data: b"<w:document><w:p>new</w:p></w:document>".to_vec(),
                store: false,
            }],
        )
        .unwrap();

        let mut archive = ZipArchive::new(Cursor::new(&patched)).unwrap();
        let mut xml = String::new();
        archive
            .by_name("word/document.xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        assert_eq!(xml, "<w:document><w:p>new</w:p></w:document>");

        let mut img = Vec::new();
        let img_entry = archive.by_name("word/media/img.png").unwrap();
        assert_eq!(img_entry.compression(), CompressionMethod::Stored);
        drop(img_entry);
        archive
            .by_name("word/media/img.png")
            .unwrap()
            .read_to_end(&mut img)
            .unwrap();
        assert_eq!(img, vec![0x89, 0x50, 0x4E, 0x47, 1, 2, 3, 4]);
    }

    #[test]
    fn writes_hwpx_mimetype_first_and_uncompressed() {
        let orig = sample_archive();
        let patched = patch_zip_bytes(
            &orig,
            &[
                ZipPartUpdate {
                    path: "contents/section0.xml".into(),
                    data: b"<sec/>".to_vec(),
                    store: false,
                },
                ZipPartUpdate {
                    path: "mimetype".into(),
                    data: b"application/hwp+zip".to_vec(),
                    store: true,
                },
            ],
        )
        .unwrap();
        let mut archive = ZipArchive::new(Cursor::new(&patched)).unwrap();
        let first = archive.by_index(0).unwrap();
        assert_eq!(first.name(), "mimetype");
        assert_eq!(first.compression(), CompressionMethod::Stored);
    }

    #[test]
    fn rejects_path_traversal_and_corrupt_archive() {
        let orig = sample_archive();
        assert!(patch_zip_bytes(
            &orig,
            &[ZipPartUpdate {
                path: "../escape.xml".into(),
                data: b"bad".to_vec(),
                store: false,
            }]
        )
        .is_err());
        assert!(patch_zip_bytes(
            &orig,
            &[ZipPartUpdate {
                path: "/abs.xml".into(),
                data: b"bad".to_vec(),
                store: false,
            }]
        )
        .is_err());
        assert!(patch_zip_bytes(b"not a zip", &[]).is_err());
    }

    #[test]
    fn inspects_entries_without_decompressing_payload() {
        let orig = sample_archive();
        let entries = inspect_zip_entries(&orig).unwrap();
        assert_eq!(entries.len(), 2);
        assert_eq!(entries[0].name, "word/document.xml");
        assert!(!entries[0].is_dir);
        assert_eq!(entries[1].name, "word/media/img.png");
        assert_eq!(entries[1].size, 8);
        assert_eq!(entries[1].compressed_size, 8);
    }

    #[test]
    fn round_trips_binary_patch_frame() {
        let orig = sample_archive();
        let frame = encode_frame(
            &orig,
            &[
                ("mimetype", true, b"application/hwp+zip"),
                ("word/document.xml", false, b"<w:document><w:p>framed</w:p></w:document>"),
            ],
        );
        let patched = patch_zip_frame(&frame).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(&patched)).unwrap();
        assert_eq!(archive.by_index(0).unwrap().name(), "mimetype");
        let mut xml = String::new();
        archive
            .by_name("word/document.xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        assert_eq!(xml, "<w:document><w:p>framed</w:p></w:document>");

        let mut bad_magic = frame.clone();
        bad_magic[0] = b'X';
        assert!(patch_zip_frame(&bad_magic).is_err());

        let truncated = &frame[..frame.len() - 5];
        assert!(patch_zip_frame(truncated).is_err());

        let mut trailing = frame.clone();
        trailing.push(0);
        assert!(patch_zip_frame(&trailing).is_err());
    }
}
