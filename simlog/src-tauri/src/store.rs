//! 기록장을 데이터 폴더의 JSON 한 파일(simlog.json)에 보관한다.

use crate::model::Log;
use chrono::Local;
use std::fs;
use std::io;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::{SystemTime, UNIX_EPOCH};

/// 자동 백업을 며칠 치 남겨 둘지
const BACKUPS_KEPT: usize = 30;

pub struct Store {
    path: PathBuf,
    log: Mutex<Log>,
}

impl Store {
    /// 파일이 없으면 빈 기록장으로 연다. 읽을 수 없는 파일은 덮어쓰지 않고 옆에 따로 남겨 둔다.
    pub fn open(path: PathBuf) -> Self {
        let log = match fs::read_to_string(&path) {
            Ok(text) => match serde_json::from_str::<Log>(&text) {
                Ok(mut log) => {
                    log.sanitize();
                    log
                }
                Err(_) => {
                    set_aside(&path);
                    Log::starter()
                }
            },
            Err(_) => Log::starter(),
        };
        Store { path, log: Mutex::new(log) }
    }

    pub fn backup_dir(&self) -> PathBuf {
        backup_dir(&self.path)
    }

    pub fn get(&self) -> Log {
        self.log.lock().unwrap().clone()
    }

    /// 디스크에 먼저 쓰고, 성공했을 때만 메모리 내용을 바꾼다.
    pub fn replace(&self, mut log: Log) -> Result<(), String> {
        log.sanitize();
        let json = serde_json::to_string_pretty(&log).map_err(|e| e.to_string())?;
        let mut guard = self.log.lock().unwrap();
        back_up_once_a_day(&self.path, &Local::now().format("%Y%m%d").to_string());
        write_atomic(&self.path, json.as_bytes()).map_err(|e| format!("저장하지 못했습니다: {e}"))?;
        *guard = log;
        Ok(())
    }
}

fn backup_dir(file: &Path) -> PathBuf {
    file.parent().unwrap_or(Path::new(".")).join("backups")
}

/// 그날 처음 저장하기 직전의 파일을 `backups/simlog-YYYYMMDD.json` 으로 남겨 둔다. 오래된 것은 지운다.
pub fn back_up_once_a_day(file: &Path, today: &str) {
    let dir = backup_dir(file);
    let target = dir.join(format!("simlog-{today}.json"));
    if target.exists() || !file.exists() {
        return;
    }
    if fs::create_dir_all(&dir).is_err() || fs::copy(file, &target).is_err() {
        return;
    }
    let mut backups: Vec<PathBuf> = fs::read_dir(&dir)
        .into_iter()
        .flatten()
        .filter_map(|entry| entry.ok().map(|e| e.path()))
        .filter(|path| {
            let name = path.file_name().unwrap_or_default().to_string_lossy().to_string();
            name.starts_with("simlog-") && name.ends_with(".json")
        })
        .collect();
    // 이름에 날짜가 들어 있어 이름순이 곧 날짜순이다.
    backups.sort();
    for old in backups.iter().rev().skip(BACKUPS_KEPT) {
        let _ = fs::remove_file(old);
    }
}

/// 백업 파일의 내용을 기록장으로 읽는다. 아무 JSON 이나 빈 기록장으로 받아들이지 않도록 모양을 먼저 본다.
pub fn parse_backup(text: &str) -> Result<Log, String> {
    let not_a_backup = || "SimLog 백업 파일이 아닙니다.".to_string();
    let value: serde_json::Value = serde_json::from_str(text).map_err(|_| not_a_backup())?;
    if !value["entries"].is_array() || !value["types"].is_array() {
        return Err(not_a_backup());
    }
    let mut log: Log = serde_json::from_value(value).map_err(|_| not_a_backup())?;
    log.sanitize();
    Ok(log)
}

/// 임시 파일에 쓴 뒤 교체해, 쓰는 도중 꺼져도 기존 파일이 깨지지 않게 한다.
pub fn write_atomic(path: &Path, bytes: &[u8]) -> io::Result<()> {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent)?;
    }
    let tmp = path.with_extension("json.tmp");
    fs::write(&tmp, bytes)?;
    fs::rename(&tmp, path)
}

fn set_aside(path: &Path) {
    let stamp = SystemTime::now().duration_since(UNIX_EPOCH).map(|d| d.as_secs()).unwrap_or(0);
    let _ = fs::rename(path, path.with_extension(format!("corrupt-{stamp}.json")));
}

#[cfg(test)]
pub fn temp_dir(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!("simlog-test-{name}-{}", std::process::id()));
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    dir
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{Entry, Value};

    #[test]
    fn first_run_opens_an_empty_log() {
        let dir = temp_dir("first-run");
        assert_eq!(Store::open(dir.join("simlog.json")).get(), Log::starter());
    }

    #[test]
    fn saved_log_comes_back_after_reopening() {
        let dir = temp_dir("roundtrip");
        let path = dir.join("nested").join("simlog.json");
        let mut log = Log::starter();
        log.entries.push(Entry {
            id: "e1".into(),
            title: "IPM 모터 정격".into(),
            results: vec![Value { name: "토크".into(), value: "12.3".into(), unit: "N·m".into() }],
            ..Default::default()
        });
        Store::open(path.clone()).replace(log.clone()).unwrap();
        assert_eq!(Store::open(path).get(), log);
        assert!(!dir.join("nested").join("simlog.json.tmp").exists());
    }

    #[test]
    fn unreadable_file_is_kept_aside_instead_of_overwritten() {
        let dir = temp_dir("corrupt");
        let path = dir.join("simlog.json");
        fs::write(&path, "{ not json").unwrap();
        let store = Store::open(path);
        assert_eq!(store.get(), Log::starter());
        store.replace(Log::starter()).unwrap();
        let kept = fs::read_dir(&dir).unwrap().filter_map(|e| e.ok()).filter(|e| e.file_name().to_string_lossy().contains("corrupt-")).count();
        assert_eq!(kept, 1);
    }

    #[test]
    fn the_first_save_of_a_day_keeps_what_was_there_before() {
        let dir = temp_dir("backup");
        let path = dir.join("simlog.json");
        back_up_once_a_day(&path, "20260101");
        assert!(!dir.join("backups").exists(), "nothing to back up yet");
        fs::write(&path, "first").unwrap();
        back_up_once_a_day(&path, "20260101");
        fs::write(&path, "second").unwrap();
        back_up_once_a_day(&path, "20260101");
        fs::write(&path, "third").unwrap();
        back_up_once_a_day(&path, "20260102");
        let read = |name: &str| fs::read_to_string(dir.join("backups").join(name)).unwrap();
        assert_eq!(read("simlog-20260101.json"), "first");
        assert_eq!(read("simlog-20260102.json"), "third");
    }

    #[test]
    fn only_the_newest_backups_are_kept() {
        let dir = temp_dir("backup-prune");
        let path = dir.join("simlog.json");
        fs::write(&path, "x").unwrap();
        for day in 1..=40 {
            back_up_once_a_day(&path, &format!("2026{:02}{:02}", 1 + day / 28, 1 + day % 28));
        }
        assert_eq!(fs::read_dir(dir.join("backups")).unwrap().count(), BACKUPS_KEPT);
    }

    #[test]
    fn backups_round_trip_and_other_files_are_refused() {
        let mut log = Log::starter();
        log.settings.theme = "dark".into();
        assert_eq!(parse_backup(&serde_json::to_string(&log).unwrap()).unwrap(), log);
        for text in ["", "not json", "{}", "[]", r#"{"entries":[],"types":1}"#, r#"{"categories":[],"notes":[]}"#] {
            assert!(parse_backup(text).is_err(), "{text}");
        }
    }
}
