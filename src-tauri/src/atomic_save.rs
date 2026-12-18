use std::fs::{self, File, Metadata};
use std::io::{self, ErrorKind, Write};
use std::path::Path;

fn existing(path: &Path) -> io::Result<Option<Metadata>> {
    match fs::symlink_metadata(path) {
        Ok(m) if !m.is_file() || m.permissions().readonly() => {
            Err(io::Error::from(ErrorKind::PermissionDenied))
        }
        Ok(m) => Ok(Some(m)),
        Err(e) if e.kind() == ErrorKind::NotFound => Ok(None),
        Err(e) => Err(e),
    }
}

fn same_file(a: &Metadata, b: &Metadata) -> bool {
    #[cfg(unix)]
    {
        use std::os::unix::fs::MetadataExt;
        if (a.dev(), a.ino(), a.ctime(), a.ctime_nsec())
            != (b.dev(), b.ino(), b.ctime(), b.ctime_nsec())
        {
            return false;
        }
    }
    a.len() == b.len() && a.modified().ok() == b.modified().ok()
}

#[cfg(test)]
fn replace(path: &Path, bytes: &[u8]) -> io::Result<()> {
    replace_verified(path, bytes, None)
}

pub fn replace_verified(path: &Path, bytes: &[u8], expected: Option<&str>) -> io::Result<()> {
    use sha2::{Digest, Sha256};
    use std::io::Read;
    let written_digest = if bytes.len() <= 64 * 1024 * 1024 {
        Some(format!("{:x}", Sha256::digest(bytes)))
    } else {
        None
    };
    stage(path, |file| {
        // Check after stage() snapshots metadata so a concurrent change during
        // hashing, writing or syncing also trips its final identity check.
        if let Some(expected) = expected {
            let mut src = File::open(path)?;
            let mut hash = Sha256::new();
            let mut buffer = [0u8; 32768];
            loop {
                let count = src.read(&mut buffer)?;
                if count == 0 {
                    break;
                }
                hash.update(&buffer[..count]);
            }
            if format!("{:x}", hash.finalize()) != expected {
                return Err(io::Error::other("ORIGINAL_CHANGED"));
            }
        }
        file.write_all(bytes)
    })?;
    if let Some(expected_written) = written_digest {
        let mut saved = File::open(path)?;
        let mut hash = Sha256::new();
        let mut buffer = [0u8; 32768];
        loop {
            let count = saved.read(&mut buffer)?;
            if count == 0 {
                break;
            }
            hash.update(&buffer[..count]);
        }
        if format!("{:x}", hash.finalize()) != expected_written {
            return Err(io::Error::other("저장된 파일을 다시 읽어 무결성을 확인하지 못했습니다."));
        }
    } else {
        let meta = fs::metadata(path)?;
        if meta.len() != bytes.len() as u64 {
            return Err(io::Error::other("저장된 파일 크기가 일치하지 않습니다."));
        }
    }
    Ok(())
}

// Stage on the destination volume. Never fall back to truncating the original,
// even when a sandbox grants write access only to the selected file.
fn stage(path: &Path, write: impl FnOnce(&mut File) -> io::Result<()>) -> io::Result<()> {
    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or(Path::new("."));
    let before = existing(path)?;
    let mut temp = tempfile::Builder::new()
        .prefix(".opendocs-")
        .tempfile_in(parent)?;
    write(temp.as_file_mut())?;
    if let Some(ref old) = before {
        temp.as_file().set_permissions(old.permissions())?;
    }
    temp.as_file().sync_all()?;
    if let Some(old) = before {
        if !existing(path)?.is_some_and(|now| same_file(&old, &now)) {
            return Err(io::Error::other("저장 중 원본 파일이 변경되었습니다."));
        }
        temp.persist(path).map_err(|e| e.error)?;
    } else {
        temp.persist_noclobber(path).map_err(|e| e.error)?;
    }
    #[cfg(unix)]
    if let Ok(dir) = File::open(parent) {
        let _ = dir.sync_all();
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn partial_write_leaves_original_and_removes_temp() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("원본.hwpx");
        fs::write(&path, b"original").unwrap();
        assert!(stage(&path, |file| {
            file.write_all(b"partial")?;
            Err(io::Error::other("disk full"))
        })
        .is_err());
        assert_eq!(fs::read(&path).unwrap(), b"original");
        assert_eq!(fs::read_dir(dir.path()).unwrap().count(), 1);
    }

    #[test]
    fn concurrent_write_and_create_are_not_overwritten() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("file");
        for i in 1..=2 {
            let other = vec![7; i];
            assert!(stage(&path, |file| {
                file.write_all(b"edit")?;
                fs::write(&path, &other)
            })
            .is_err());
            assert_eq!(fs::read(&path).unwrap(), other);
        }
    }

    #[test]
    fn protects_a_same_length_external_edit() {
        use sha2::{Digest, Sha256};
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("notes.txt");
        fs::write(&path, b"other").unwrap();
        let stale = format!("{:x}", Sha256::digest(b"prior"));
        assert!(replace_verified(&path, b"mine", Some(&stale)).is_err());
        assert_eq!(fs::read(&path).unwrap(), b"other");
        let current = format!("{:x}", Sha256::digest(b"other"));
        replace_verified(&path, b"merged", Some(&current)).unwrap();
        assert_eq!(fs::read(&path).unwrap(), b"merged");
    }

    #[test]
    fn replaces_and_creates() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("file");
        replace(&path, b"one").unwrap();
        replace(&path, b"two").unwrap();
        assert_eq!(fs::read(&path).unwrap(), b"two");
    }

    #[test]
    fn readback_verifies_written_bytes() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("verified.hwpx");
        let payload = b"opendocs-verified-payload-1234";
        replace_verified(&path, payload, None).unwrap();
        assert_eq!(fs::read(&path).unwrap(), payload);
    }
}
