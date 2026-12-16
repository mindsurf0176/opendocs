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

pub fn replace(path: &Path, bytes: &[u8]) -> io::Result<()> {
    stage(path, |file| file.write_all(bytes))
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
    fn replaces_and_creates() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("file");
        replace(&path, b"one").unwrap();
        replace(&path, b"two").unwrap();
        assert_eq!(fs::read(&path).unwrap(), b"two");
    }
}
