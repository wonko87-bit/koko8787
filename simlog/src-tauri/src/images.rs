//! 기록에 붙인 그림을 `images/<기록 id>/` 에 파일로 보관한다.
//! 기록 파일(JSON)에는 경로만 남겨 가볍게 두고, 그림은 탐색기에서 바로 꺼내 쓸 수 있게 한다.
//! 해석 파일(`files/<기록 id>/`)도 같은 방식으로 보관하므로 폴더 다루는 함수는 여기서 함께 쓴다.

use crate::model::{is_safe_id, is_stored_path};
use chrono::Local;
use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};
use std::time::{Duration, SystemTime};

pub const IMAGE_EXTENSIONS: [&str; 7] = ["png", "jpg", "jpeg", "gif", "bmp", "webp", "svg"];

/// 지운 그림을 휴지통에 남겨 두는 기간
const TRASH_DAYS: u64 = 30;

pub fn is_image_file(path: &Path) -> bool {
    path.extension()
        .map(|e| IMAGE_EXTENSIONS.contains(&e.to_string_lossy().to_lowercase().as_str()))
        .unwrap_or(false)
}

/// `<folder>/<기록 id>` 폴더 (없으면 만든다)
pub fn entry_dir(root: &Path, folder: &str, entry_id: &str) -> Result<PathBuf, String> {
    if !is_safe_id(entry_id) {
        return Err("기록 id 가 올바르지 않습니다.".into());
    }
    let dir = root.join(folder).join(entry_id);
    fs::create_dir_all(&dir).map_err(|e| format!("보관 폴더를 만들지 못했습니다: {e}"))?;
    Ok(dir)
}

/// 파일 이름에 쓸 수 없는 문자를 바꾸고, 같은 이름이 있으면 (2), (3)… 을 붙인다.
pub fn unique_path(dir: &Path, stem: &str, ext: &str) -> PathBuf {
    let mut clean: String = stem
        .chars()
        .map(|c| if "<>:\"/\\|?*".contains(c) || c.is_control() { '_' } else { c })
        .collect::<String>()
        .trim()
        .trim_matches('.')
        .to_string();
    if clean.is_empty() {
        clean = "그림".into();
    }
    let mut path = dir.join(format!("{clean}.{ext}"));
    let mut n = 2;
    while path.exists() {
        path = dir.join(format!("{clean} ({n}).{ext}"));
        n += 1;
    }
    path
}

/// 데이터 폴더 기준 경로 (`<folder>/<기록 id>/<파일 이름>`)
pub fn relative(folder: &str, entry_id: &str, path: &Path) -> String {
    format!("{folder}/{entry_id}/{}", path.file_name().unwrap_or_default().to_string_lossy())
}

/// 붙여 넣은 그림(클립보드 캡처)을 저장하고 데이터 폴더 기준 경로를 돌려준다.
pub fn save_bytes(root: &Path, entry_id: &str, ext: &str, bytes: &[u8]) -> Result<String, String> {
    let ext = ext.trim_start_matches('.').to_lowercase();
    if !IMAGE_EXTENSIONS.contains(&ext.as_str()) {
        return Err(format!("그림 형식이 아닙니다: {ext}"));
    }
    if bytes.is_empty() {
        return Err("빈 그림입니다.".into());
    }
    let dir = entry_dir(root, "images", entry_id)?;
    let path = unique_path(&dir, &format!("캡처 {}", Local::now().format("%Y%m%d-%H%M%S")), &ext);
    fs::write(&path, bytes).map_err(|e| format!("그림을 저장하지 못했습니다: {e}"))?;
    Ok(relative("images", entry_id, &path))
}

/// 그림 파일을 기록 폴더로 복사해 온다. 원본은 그대로 둔다.
pub fn import_file(root: &Path, entry_id: &str, source: &Path) -> Result<String, String> {
    let name = source.file_name().unwrap_or_default().to_string_lossy().to_string();
    if !is_image_file(source) {
        return Err(format!("그림 파일이 아닙니다: {name}"));
    }
    if !source.is_file() {
        return Err(format!("파일을 찾을 수 없습니다: {}", source.display()));
    }
    let dir = entry_dir(root, "images", entry_id)?;
    let stem = source.file_stem().unwrap_or_default().to_string_lossy();
    let ext = source.extension().unwrap_or_default().to_string_lossy().to_lowercase();
    let target = unique_path(&dir, &stem, &ext);
    fs::copy(source, &target).map_err(|e| format!("{name} 을(를) 복사하지 못했습니다: {e}"))?;
    Ok(relative("images", entry_id, &target))
}

/// `folder`(images 또는 files)에서 어느 기록도 쓰지 않는 파일은 휴지통(trash/<folder>)으로 옮기고,
/// 휴지통에서 오래된 것은 지운다. 반대로 기록이 가리키는데 휴지통에 가 있는 파일(백업을 가져온 경우 등)은
/// 제자리로 되돌린다. 지운 기록을 되돌릴 수 있도록 앱을 시작할 때만 돈다.
pub fn sweep(root: &Path, folder: &str, referenced: &HashSet<String>) {
    let images = root.join(folder);
    let trash = root.join("trash").join(folder);
    let prefix = format!("{folder}/");

    for rel in referenced {
        if !is_stored_path(rel, folder) {
            continue;
        }
        let tail = rel.trim_start_matches(prefix.as_str());
        let (live, trashed) = (images.join(tail), trash.join(tail));
        if !live.exists() && trashed.exists() {
            if let Some(parent) = live.parent() {
                let _ = fs::create_dir_all(parent);
            }
            let _ = fs::rename(&trashed, &live);
        }
    }

    for dir in fs::read_dir(&images).into_iter().flatten().flatten() {
        let id = dir.file_name().to_string_lossy().to_string();
        for file in fs::read_dir(dir.path()).into_iter().flatten().flatten() {
            let name = file.file_name().to_string_lossy().to_string();
            if referenced.contains(&format!("{folder}/{id}/{name}")) {
                continue;
            }
            let target_dir = trash.join(&id);
            if fs::create_dir_all(&target_dir).is_ok() {
                let target = target_dir.join(&name);
                if fs::rename(file.path(), &target).is_ok() {
                    // 휴지통에 들어간 날부터 세도록 시각을 새로 찍는다.
                    let _ = fs::File::options().write(true).open(&target).and_then(|f| f.set_modified(SystemTime::now()));
                }
            }
        }
        let _ = fs::remove_dir(dir.path()); // 비었을 때만 지워진다
    }

    let limit = Duration::from_secs(TRASH_DAYS * 86_400);
    for dir in fs::read_dir(&trash).into_iter().flatten().flatten() {
        for file in fs::read_dir(dir.path()).into_iter().flatten().flatten() {
            let old = file.metadata().and_then(|m| m.modified()).ok().and_then(|t| t.elapsed().ok()).is_some_and(|age| age > limit);
            if old {
                let _ = fs::remove_file(file.path());
            }
        }
        let _ = fs::remove_dir(dir.path());
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::store::temp_dir;

    #[test]
    fn pasted_images_get_unique_names_inside_the_entry_folder() {
        let root = temp_dir("paste");
        let a = save_bytes(&root, "e1", "PNG", b"png-1").unwrap();
        let b = save_bytes(&root, "e1", ".png", b"png-2").unwrap();
        assert!(a.starts_with("images/e1/캡처 ") && a.ends_with(".png"), "{a}");
        assert_ne!(a, b);
        assert_eq!(fs::read(root.join(&b)).unwrap(), b"png-2");
    }

    #[test]
    fn unsafe_ids_and_non_images_are_refused() {
        let root = temp_dir("refuse");
        assert!(save_bytes(&root, "../x", "png", b"1").is_err());
        assert!(save_bytes(&root, "e1", "exe", b"1").is_err());
        assert!(save_bytes(&root, "e1", "png", b"").is_err());
        fs::write(root.join("notes.txt"), "x").unwrap();
        assert!(import_file(&root, "e1", &root.join("notes.txt")).is_err());
        assert!(import_file(&root, "e1", &root.join("missing.png")).is_err());
    }

    #[test]
    fn imported_files_are_copied_and_keep_their_name() {
        let root = temp_dir("import");
        let source = root.join("자속밀도 분포.PNG");
        fs::write(&source, "img").unwrap();
        assert_eq!(import_file(&root, "e1", &source).unwrap(), "images/e1/자속밀도 분포.png");
        assert_eq!(import_file(&root, "e1", &source).unwrap(), "images/e1/자속밀도 분포 (2).png");
        assert!(source.exists());
    }

    #[test]
    fn unique_path_cleans_names() {
        let dir = temp_dir("names");
        assert_eq!(unique_path(&dir, "a:b?", "png").file_name().unwrap(), "a_b_.png");
        assert_eq!(unique_path(&dir, " .. ", "png").file_name().unwrap(), "그림.png");
    }

    #[test]
    fn sweep_moves_unused_images_to_trash_and_brings_back_used_ones() {
        let root = temp_dir("sweep");
        let keep = save_bytes(&root, "e1", "png", b"keep").unwrap();
        let drop = save_bytes(&root, "e2", "png", b"drop").unwrap();
        let referenced: HashSet<String> = [keep.clone()].into();
        sweep(&root, "images", &referenced);
        sweep(&root, "files", &referenced); // 아직 files 폴더가 없어도 괜찮다
        assert!(root.join(&keep).exists());
        assert!(!root.join(&drop).exists());
        assert!(!root.join("images/e2").exists(), "empty folder is removed");
        let trashed = root.join("trash").join(&drop);
        assert_eq!(fs::read(&trashed).unwrap(), b"drop");

        // 백업을 가져와 다시 그 그림을 가리키게 되면 제자리로 돌아온다.
        let referenced: HashSet<String> = [keep, drop.clone()].into();
        sweep(&root, "images", &referenced);
        assert_eq!(fs::read(root.join(&drop)).unwrap(), b"drop");
    }
}
