//! 해석 파일 가져오기: 지정한 폴더들에서 이름이 맞는 파일을 찾아, 기록의 보관 폴더(files/<기록 id>)로 복사한다.
//! 원본은 건드리지 않는다. 나중에 원본이 덮어써져도 그 기록을 남길 때의 해석 파일이 그대로 남는다.

use crate::images::{entry_dir, relative, unique_path};
use crate::model::Attachment;
use chrono::{DateTime, Local};
use serde::Serialize;
use std::fs;
use std::path::{Path, PathBuf};
use std::time::SystemTime;

/// 한 파일의 크기 한도. 해석 모델 · 설정 파일은 작다. 실수로 큰 결과 파일을 복사하지 않게 막는다.
pub const MAX_FILE_BYTES: u64 = 20 * 1024 * 1024;
/// 하위 폴더를 몇 단계까지 들어가 볼지
const MAX_DEPTH: usize = 6;
/// 한 번 찾을 때 들여다볼 항목 수 한도 (네트워크 드라이브에서 너무 오래 걸리지 않게)
const MAX_SCANNED: usize = 60_000;
const MAX_RESULTS: usize = 200;

#[derive(Serialize, Debug, Clone, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct Found {
    pub path: String,
    pub name: String,
    pub folder: String,
    pub size: u64,
    pub modified: String,
}

#[derive(Serialize, Debug, Default)]
#[serde(rename_all = "camelCase")]
pub struct SearchResult {
    pub files: Vec<Found>,
    /// 이름이 꼭 맞는 파일이 없어 이름에 그 글자가 들어간 파일을 보여 주는지
    pub partial: bool,
    /// 들여다볼 항목이 너무 많아 도중에 멈췄는지
    pub truncated: bool,
    /// 찾을 수 없었던 폴더
    pub missing_dirs: Vec<String>,
}

/// 입력한 이름이 파일 이름과 맞는지.
/// - `*`, `?` 가 있으면 와일드카드로 본다 (`*_3000rpm*`)
/// - 확장자까지 적었으면 이름 전체가 같아야 한다 (`motor_a.mn`)
/// - 확장자 없이 적었으면 확장자를 뺀 이름이 같으면 된다 (`motor_a` → `motor_a.mn`, `motor_a.res`)
pub fn name_matches(query: &str, file_name: &str) -> bool {
    let q = query.trim().to_lowercase();
    let name = file_name.to_lowercase();
    if q.is_empty() {
        return false;
    }
    if q.contains(['*', '?']) {
        return wildcard(&q.chars().collect::<Vec<_>>(), &name.chars().collect::<Vec<_>>());
    }
    if name == q {
        return true;
    }
    // 확장자를 뺀 이름. `v1.2` 처럼 이름에 점이 있어도 마지막 점만 확장자로 본다.
    name.rsplit_once('.').is_some_and(|(stem, _)| stem == q)
}

fn wildcard(pattern: &[char], text: &[char]) -> bool {
    match (pattern.first(), text.first()) {
        (None, None) => true,
        (Some('*'), _) => wildcard(&pattern[1..], text) || (!text.is_empty() && wildcard(pattern, &text[1..])),
        (Some('?'), Some(_)) => wildcard(&pattern[1..], &text[1..]),
        (Some(p), Some(t)) if p == t => wildcard(&pattern[1..], &text[1..]),
        _ => false,
    }
}

fn format_time(time: SystemTime) -> String {
    DateTime::<Local>::from(time).format("%Y-%m-%d %H:%M").to_string()
}

fn found(path: &Path, meta: &fs::Metadata) -> Found {
    Found {
        path: path.to_string_lossy().into_owned(),
        name: path.file_name().unwrap_or_default().to_string_lossy().into_owned(),
        folder: path.parent().map(|p| p.to_string_lossy().into_owned()).unwrap_or_default(),
        size: meta.len(),
        modified: meta.modified().map(format_time).unwrap_or_default(),
    }
}

/// 폴더들을 하위 폴더까지 훑어 이름이 맞는 파일을 찾는다. 최근에 고친 파일이 먼저 온다.
/// 꼭 맞는 파일이 없으면 이름에 입력한 글자가 들어간 파일을 대신 보여 준다.
/// `exclude`(SimLog 데이터 폴더)는 들어가지 않는다 — 이미 복사해 둔 파일이 다시 잡히지 않게.
pub fn search(dirs: &[String], query: &str, exclude: &Path) -> Result<SearchResult, String> {
    let query = query.trim();
    if query.is_empty() {
        return Err("찾을 파일 이름을 입력하세요.".into());
    }
    if dirs.iter().all(|d| d.trim().is_empty()) {
        return Err("해석 파일을 찾을 폴더를 먼저 설정에서 지정하세요.".into());
    }
    let mut result = SearchResult::default();
    let mut partial: Vec<Found> = Vec::new();
    let partial_query = query.to_lowercase();
    let mut scanned = 0usize;

    for dir in dirs.iter().map(|d| d.trim()).filter(|d| !d.is_empty()) {
        let start = PathBuf::from(dir);
        if !start.is_dir() {
            result.missing_dirs.push(dir.to_string());
            continue;
        }
        let mut stack = vec![(start, 0usize)];
        while let Some((folder, depth)) = stack.pop() {
            if folder.starts_with(exclude) {
                continue;
            }
            let Ok(items) = fs::read_dir(&folder) else { continue };
            for item in items.flatten() {
                scanned += 1;
                if scanned > MAX_SCANNED {
                    result.truncated = true;
                    break;
                }
                let name = item.file_name().to_string_lossy().into_owned();
                let Ok(kind) = item.file_type() else { continue };
                if kind.is_dir() {
                    if depth < MAX_DEPTH && !name.starts_with('.') {
                        stack.push((item.path(), depth + 1));
                    }
                } else if kind.is_file() {
                    let exact = name_matches(query, &name);
                    if exact || name.to_lowercase().contains(&partial_query) {
                        let Ok(meta) = item.metadata() else { continue };
                        if exact {
                            result.files.push(found(&item.path(), &meta));
                        } else if partial.len() < MAX_RESULTS {
                            partial.push(found(&item.path(), &meta));
                        }
                    }
                }
            }
            if result.truncated {
                break;
            }
        }
    }

    if result.files.is_empty() && !partial.is_empty() {
        result.files = partial;
        result.partial = true;
    }
    // 같은 파일이 겹친 폴더 지정으로 두 번 잡히지 않게 한다.
    result.files.sort_by(|a, b| b.modified.cmp(&a.modified).then(a.path.cmp(&b.path)));
    result.files.dedup_by(|a, b| a.path == b.path);
    result.files.truncate(MAX_RESULTS);
    Ok(result)
}

/// 해석 파일을 기록의 보관 폴더로 복사한다. 같은 이름이 이미 있으면 (2), (3)… 을 붙인다.
pub fn copy_into(root: &Path, entry_id: &str, source: &Path) -> Result<Attachment, String> {
    let name = source.file_name().unwrap_or_default().to_string_lossy().into_owned();
    let meta = fs::metadata(source).map_err(|_| format!("원본 파일을 찾을 수 없습니다: {}", source.display()))?;
    if !meta.is_file() {
        return Err(format!("파일이 아닙니다: {}", source.display()));
    }
    if meta.len() > MAX_FILE_BYTES {
        return Err(format!("{name} 은(는) {:.1} MB 로 너무 큽니다. (한도 {} MB)", meta.len() as f64 / 1_048_576.0, MAX_FILE_BYTES / 1_048_576));
    }
    let dir = entry_dir(root, "files", entry_id)?;
    let path = Path::new(&name);
    let stem = path.file_stem().unwrap_or_default().to_string_lossy();
    let target = match path.extension() {
        Some(ext) => unique_path(&dir, &stem, &ext.to_string_lossy()),
        None => unique_path(&dir, &stem, "").with_extension(""),
    };
    fs::copy(source, &target).map_err(|e| format!("{name} 을(를) 복사하지 못했습니다: {e}"))?;
    Ok(Attachment {
        file: relative("files", entry_id, &target),
        source: source.to_string_lossy().into_owned(),
        size: meta.len(),
        modified: meta.modified().map(format_time).unwrap_or_default(),
        copied_at: format_time(SystemTime::now()),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::store::temp_dir;

    #[test]
    fn names_match_with_or_without_extension_and_with_wildcards() {
        assert!(name_matches("motor_a", "motor_a.mn"));
        assert!(name_matches("MOTOR_A", "motor_a.res"));
        assert!(name_matches("motor_a.mn", "Motor_A.MN"));
        assert!(!name_matches("motor_a.mn", "motor_a.res"));
        assert!(!name_matches("motor", "motor_a.mn"));
        assert!(name_matches("case_v1.2", "case_v1.2.mn"));
        assert!(name_matches("*_3000rpm*", "ipm_3000rpm_v2.mn"));
        assert!(name_matches("spacer_?mm.en", "spacer_3mm.en"));
        assert!(!name_matches("spacer_?mm.en", "spacer_10mm.en"));
        assert!(!name_matches("  ", "a.mn"));
    }

    fn tree(name: &str) -> PathBuf {
        let root = temp_dir(name);
        let src = root.join("해석");
        fs::create_dir_all(src.join("IPM_A").join("old")).unwrap();
        fs::create_dir_all(src.join(".git")).unwrap();
        fs::write(src.join("IPM_A").join("motor_a.mn"), "model").unwrap();
        fs::write(src.join("IPM_A").join("motor_a.res"), "result").unwrap();
        fs::write(src.join("IPM_A").join("old").join("motor_a.mn"), "old model").unwrap();
        fs::write(src.join("IPM_A").join("motor_a_v2.mn"), "v2").unwrap();
        fs::write(src.join(".git").join("motor_a.mn"), "hidden").unwrap();
        root
    }

    #[test]
    fn search_finds_exact_names_in_subfolders() {
        let root = tree("search-exact");
        let dirs = vec![root.join("해석").to_string_lossy().into_owned(), root.join("없는 폴더").to_string_lossy().into_owned()];
        let result = search(&dirs, "motor_a", &root.join("SimLog")).unwrap();
        let mut names: Vec<_> = result.files.iter().map(|f| f.path.replace('\\', "/")).collect();
        names.sort();
        assert_eq!(names.len(), 3, "{names:?}");
        assert!(names.iter().all(|n| !n.contains(".git")));
        assert!(!result.partial);
        assert_eq!(result.missing_dirs.len(), 1);
    }

    #[test]
    fn search_falls_back_to_partial_names() {
        let root = tree("search-partial");
        let dirs = vec![root.join("해석").to_string_lossy().into_owned()];
        let result = search(&dirs, "v2", &root.join("SimLog")).unwrap();
        assert!(result.partial);
        assert_eq!(result.files.len(), 1);
        assert_eq!(result.files[0].name, "motor_a_v2.mn");
        assert!(search(&dirs, "없는이름", &root).unwrap().files.is_empty());
    }

    #[test]
    fn search_needs_a_name_and_a_folder() {
        assert!(search(&["C:/x".into()], " ", Path::new("/x")).is_err());
        assert!(search(&[], "motor", Path::new("/x")).is_err());
    }

    #[test]
    fn search_skips_the_data_folder() {
        let root = tree("search-skip");
        let data = root.join("해석").join("SimLog");
        fs::create_dir_all(data.join("files").join("e1")).unwrap();
        fs::write(data.join("files").join("e1").join("motor_a.mn"), "copy").unwrap();
        let result = search(&[root.join("해석").to_string_lossy().into_owned()], "motor_a.mn", &data).unwrap();
        assert_eq!(result.files.len(), 2);
    }

    #[test]
    fn copies_keep_the_original_and_get_unique_names() {
        let root = tree("copy");
        let source = root.join("해석").join("IPM_A").join("motor_a.mn");
        let data = root.join("SimLog");
        let first = copy_into(&data, "e1", &source).unwrap();
        let second = copy_into(&data, "e1", &source).unwrap();
        assert_eq!(first.file, "files/e1/motor_a.mn");
        assert_eq!(second.file, "files/e1/motor_a (2).mn");
        assert_eq!(first.size, 5);
        assert_eq!(fs::read_to_string(data.join(&first.file)).unwrap(), "model");
        assert!(source.exists());
        assert!(copy_into(&data, "../e1", &source).is_err());
        assert!(copy_into(&data, "e1", &root.join("missing.mn")).is_err());
    }

    #[test]
    fn files_without_extension_are_copied_too() {
        let root = temp_dir("noext");
        fs::write(root.join("Makefile"), "x").unwrap();
        assert_eq!(copy_into(&root.join("SimLog"), "e1", &root.join("Makefile")).unwrap().file, "files/e1/Makefile");
    }
}
