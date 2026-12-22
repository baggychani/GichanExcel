use std::{
    io::{self, Write},
    path::Path,
};

use percent_encoding::percent_decode_str;
use tauri::ipc::{InvokeBody, Request};
use tauri_plugin_fs::FsExt;
use tempfile::NamedTempFile;

// Keep the temporary file on the destination volume. A failed write, flush or
// replacement leaves the existing document intact and drops the temporary file.
fn replace_document(path: &Path, bytes: &[u8]) -> io::Result<()> {
    let parent = path.parent().ok_or(io::ErrorKind::InvalidInput)?;
    let mut temp = NamedTempFile::new_in(parent)?;
    temp.write_all(bytes)?;
    temp.as_file().sync_all()?;
    temp.persist(path).map_err(|error| error.error)?;
    Ok(())
}

#[tauri::command]
pub async fn write_document(app: tauri::AppHandle, request: Request<'_>) -> Result<(), String> {
    // Raw IPC avoids converting a large xlsx to a JSON array of numbers.
    let encoded = request
        .headers()
        .get("x-document-path")
        .and_then(|header| header.to_str().ok())
        .ok_or("저장할 파일 경로가 없습니다.")?;
    let decoded = percent_decode_str(encoded)
        .decode_utf8()
        .map_err(|_| "잘못된 파일 경로입니다.")?;
    let path = Path::new(decoded.as_ref());
    if !path.is_absolute()
        || !super::is_supported_document_extension(path)
        || path
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case("xls"))
        || !app.fs_scope().is_allowed(path)
    {
        return Err("저장할 수 없는 경로입니다. 다른 이름으로 저장해 주세요.".into());
    }
    let InvokeBody::Raw(bytes) = request.body() else {
        return Err("저장할 문서 데이터를 받지 못했습니다.".into());
    };
    replace_document(path, bytes).map_err(|_| {
        "파일을 저장하지 못했습니다. 다른 프로그램에서 파일을 닫거나 다른 위치에 저장해 주세요."
            .into()
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn creates_and_replaces_file_without_leaving_temp_files() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("12월 매출 #1.xlsx");
        replace_document(&path, b"original").unwrap();
        replace_document(&path, b"new").unwrap();
        assert_eq!(std::fs::read(path).unwrap(), b"new");
        assert_eq!(dir.path().read_dir().unwrap().count(), 1);
    }

    #[cfg(windows)]
    #[test]
    fn locked_destination_preserves_original_and_cleans_up() {
        use std::os::windows::fs::OpenOptionsExt;
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("locked.xlsx");
        std::fs::write(&path, b"original").unwrap();
        let lock = std::fs::OpenOptions::new()
            .read(true)
            .share_mode(0)
            .open(&path)
            .unwrap();
        assert!(replace_document(&path, b"new").is_err());
        drop(lock);
        assert_eq!(std::fs::read(path).unwrap(), b"original");
        assert_eq!(dir.path().read_dir().unwrap().count(), 1);
    }
}
