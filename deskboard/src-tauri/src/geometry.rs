//! 위젯 창의 위치와 크기를 기억했다가 다음 실행 때 되돌린다.

use crate::store::write_atomic;
use serde::{Deserialize, Serialize};
use std::fs;
use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};
use std::time::Duration;

/// 기본 크기 (배율 100% 기준). tauri.conf.json 의 창 크기와 맞춘다.
pub const DEFAULT_W: f64 = 780.0;
pub const DEFAULT_H: f64 = 460.0;
const MARGIN: f64 = 48.0;
/// 저장된 위치가 화면에 이만큼도 걸치지 않으면 잡을 수 없다고 보고 기본 위치로 돌린다.
const MIN_VISIBLE_W: i64 = 120;
const MIN_VISIBLE_H: i64 = 80;

/// 물리 픽셀 기준 사각형
#[derive(Serialize, Deserialize, Clone, Copy, Debug, PartialEq)]
pub struct Rect {
    pub x: i32,
    pub y: i32,
    pub width: u32,
    pub height: u32,
}

/// 주 모니터 오른쪽 위에 기본 크기로 놓는다. 화면보다 크면 화면에 맞춘다.
pub fn default_rect(primary: Rect, scale: f64) -> Rect {
    let margin = (MARGIN * scale).round() as i64;
    let fit = |want: f64, room: u32| -> u32 {
        let room = (room as i64 - 2 * margin).max(200);
        ((want * scale).round() as i64).min(room) as u32
    };
    let width = fit(DEFAULT_W, primary.width);
    let height = fit(DEFAULT_H, primary.height);
    Rect {
        x: (primary.x as i64 + primary.width as i64 - width as i64 - margin) as i32,
        y: (primary.y as i64 + margin) as i32,
        width,
        height,
    }
}

/// 사용자가 "기본 위치"로 지정해 둔 자리. 지정할 때의 화면 구성을 함께 적어 둔다.
#[derive(Serialize, Deserialize, Clone, Debug, PartialEq)]
pub struct Home {
    pub rect: Rect,
    /// 지정할 때 연결되어 있던 모니터들의 자리와 크기
    pub monitors: Vec<Rect>,
}

impl Home {
    /// 지금 화면 구성이 지정할 때와 같은가 (모니터의 수·자리·해상도가 모두 같아야 한다).
    pub fn applies_to(&self, monitors: &[Rect]) -> bool {
        let sorted = |list: &[Rect]| {
            let mut list = list.to_vec();
            list.sort_by_key(|m| (m.x, m.y, m.width, m.height));
            list
        };
        !monitors.is_empty()
            && sorted(&self.monitors) == sorted(monitors)
            && monitors.iter().any(|m| visible_enough(self.rect, *m))
    }
}

/// 초기화했을 때 갈 자리. 기본 위치를 지정해 두었고 화면 구성이 그때와 같으면 그 자리,
/// 아니면 주 모니터 오른쪽 위다.
pub fn reset_rect(home: Option<&Home>, monitors: &[Rect], primary: Rect, scale: f64) -> Rect {
    match home {
        Some(home) if home.applies_to(monitors) => home.rect,
        _ => default_rect(primary, scale),
    }
}

/// 저장된 위치가 지금 연결된 모니터 어딘가에 충분히 보이면 그대로 쓰고,
/// 아니면(모니터를 뗐거나 해상도가 바뀐 경우) 초기화했을 때의 자리를 쓴다.
pub fn resolve(saved: Option<Rect>, home: Option<&Home>, monitors: &[Rect], primary: Rect, scale: f64) -> Rect {
    match saved {
        Some(rect) if monitors.iter().any(|m| visible_enough(rect, *m)) => rect,
        _ => reset_rect(home, monitors, primary, scale),
    }
}

fn visible_enough(rect: Rect, monitor: Rect) -> bool {
    let overlap = |a0: i32, a_len: u32, b0: i32, b_len: u32| -> i64 {
        let start = (a0 as i64).max(b0 as i64);
        let end = (a0 as i64 + a_len as i64).min(b0 as i64 + b_len as i64);
        end - start
    };
    rect.width > 0
        && rect.height > 0
        && overlap(rect.x, rect.width, monitor.x, monitor.width) >= MIN_VISIBLE_W.min(rect.width as i64)
        && overlap(rect.y, rect.height, monitor.y, monitor.height) >= MIN_VISIBLE_H.min(rect.height as i64)
}

pub struct GeometryStore {
    path: PathBuf,
    current: Mutex<Option<Rect>>,
    dirty: AtomicBool,
}

impl GeometryStore {
    pub fn load(path: PathBuf) -> Self {
        let current =
            fs::read_to_string(&path).ok().and_then(|text| serde_json::from_str::<Rect>(&text).ok());
        GeometryStore { path, current: Mutex::new(current), dirty: AtomicBool::new(false) }
    }

    pub fn get(&self) -> Option<Rect> {
        *self.current.lock().unwrap()
    }

    pub fn set(&self, rect: Rect) {
        let mut current = self.current.lock().unwrap();
        if *current != Some(rect) {
            *current = Some(rect);
            self.dirty.store(true, Ordering::Release);
        }
    }

    /// 창을 끄는 동안 이벤트가 쏟아지므로, 바뀐 내용은 모아 두었다가 한 번에 쓴다.
    pub fn flush(&self) {
        if !self.dirty.swap(false, Ordering::AcqRel) {
            return;
        }
        if let Some(rect) = self.get() {
            if let Ok(json) = serde_json::to_string(&rect) {
                let _ = write_atomic(&self.path, json.as_bytes());
            }
        }
    }
}

/// 지정해 둔 기본 위치를 파일(home.json)에 보관한다. 자주 바뀌지 않으므로 바뀔 때 바로 쓴다.
pub struct HomeStore {
    path: PathBuf,
    current: Mutex<Option<Home>>,
}

impl HomeStore {
    pub fn load(path: PathBuf) -> Self {
        let current = fs::read_to_string(&path).ok().and_then(|text| serde_json::from_str::<Home>(&text).ok());
        HomeStore { path, current: Mutex::new(current) }
    }

    pub fn get(&self) -> Option<Home> {
        self.current.lock().unwrap().clone()
    }

    /// 기본 위치를 지정하거나(Some) 지정을 푼다(None).
    pub fn set(&self, home: Option<Home>) -> Result<(), String> {
        let mut current = self.current.lock().unwrap();
        match &home {
            Some(home) => {
                let json = serde_json::to_string(home).map_err(|e| e.to_string())?;
                write_atomic(&self.path, json.as_bytes()).map_err(|e| format!("기본 위치를 저장하지 못했습니다. ({e})"))?;
            }
            None => match fs::remove_file(&self.path) {
                Err(e) if e.kind() != std::io::ErrorKind::NotFound => {
                    return Err(format!("기본 위치 지정을 풀지 못했습니다. ({e})"));
                }
                _ => {}
            },
        }
        *current = home;
        Ok(())
    }
}

pub fn spawn_flusher(store: Arc<GeometryStore>) {
    std::thread::spawn(move || loop {
        std::thread::sleep(Duration::from_secs(1));
        store.flush();
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    const FHD: Rect = Rect { x: 0, y: 0, width: 1920, height: 1080 };

    #[test]
    fn default_sits_at_the_top_right_of_the_primary_monitor() {
        let rect = default_rect(FHD, 1.0);
        assert_eq!(rect, Rect { x: 1920 - 780 - 48, y: 48, width: 780, height: 460 });
    }

    #[test]
    fn default_scales_with_display_scaling() {
        let rect = default_rect(Rect { x: 0, y: 0, width: 3840, height: 2160 }, 2.0);
        assert_eq!((rect.width, rect.height), (1560, 920));
        assert_eq!(rect.x + rect.width as i32, 3840 - 96);
    }

    #[test]
    fn default_shrinks_to_fit_a_small_screen() {
        let small = Rect { x: 0, y: 0, width: 800, height: 480 };
        let rect = default_rect(small, 1.0);
        assert!(rect.x >= 0 && rect.y >= 0);
        assert!(rect.x + rect.width as i32 <= 800);
        assert!(rect.y + rect.height as i32 <= 480);
    }

    #[test]
    fn saved_position_on_a_connected_monitor_is_kept() {
        let second = Rect { x: -1920, y: 0, width: 1920, height: 1080 };
        let saved = Rect { x: -1500, y: 200, width: 600, height: 400 };
        assert_eq!(resolve(Some(saved), None, &[FHD, second], FHD, 1.0), saved);
    }

    #[test]
    fn saved_position_on_a_removed_monitor_falls_back_to_default() {
        let saved = Rect { x: -1500, y: 200, width: 600, height: 400 };
        assert_eq!(resolve(Some(saved), None, &[FHD], FHD, 1.0), default_rect(FHD, 1.0));
    }

    #[test]
    fn barely_visible_sliver_counts_as_lost() {
        let saved = Rect { x: 1900, y: 100, width: 600, height: 400 };
        assert_eq!(resolve(Some(saved), None, &[FHD], FHD, 1.0), default_rect(FHD, 1.0));
    }

    #[test]
    fn nothing_saved_uses_default() {
        assert_eq!(resolve(None, None, &[FHD], FHD, 1.0), default_rect(FHD, 1.0));
    }

    const LAPTOP: Rect = Rect { x: 1920, y: 200, width: 1536, height: 864 };

    fn home_on_the_laptop() -> Home {
        Home { rect: Rect { x: 2000, y: 260, width: 700, height: 420 }, monitors: vec![FHD, LAPTOP] }
    }

    #[test]
    fn reset_goes_home_when_the_same_monitors_are_connected() {
        let home = home_on_the_laptop();
        assert_eq!(reset_rect(Some(&home), &[FHD, LAPTOP], FHD, 1.0), home.rect);
        // 모니터를 알려 오는 순서는 상관없다
        assert_eq!(reset_rect(Some(&home), &[LAPTOP, FHD], FHD, 1.0), home.rect);
    }

    #[test]
    fn reset_falls_back_to_the_primary_monitor_when_the_layout_differs() {
        let home = home_on_the_laptop();
        let alone = Rect { x: 0, y: 0, ..LAPTOP };
        let moved = Rect { x: -1536, ..LAPTOP };
        let other_size = Rect { width: 2560, height: 1440, ..FHD };
        let third = Rect { x: -1920, y: 0, width: 1920, height: 1080 };
        // 랩탑만 쓸 때, 모니터 배치를 바꿨을 때, 다른 해상도의 모니터를 꽂았을 때, 모니터가 하나 더 붙었을 때
        for monitors in [vec![alone], vec![FHD, moved], vec![other_size, LAPTOP], vec![FHD, LAPTOP, third], vec![]] {
            let primary = monitors.first().copied().unwrap_or(FHD);
            assert_eq!(reset_rect(Some(&home), &monitors, primary, 1.0), default_rect(primary, 1.0), "{monitors:?}");
        }
        assert_eq!(reset_rect(None, &[FHD, LAPTOP], FHD, 1.0), default_rect(FHD, 1.0));
    }

    #[test]
    fn a_home_that_is_not_on_any_screen_is_ignored() {
        let lost = Home { rect: Rect { x: 9000, y: 9000, width: 700, height: 420 }, monitors: vec![FHD] };
        assert_eq!(reset_rect(Some(&lost), &[FHD], FHD, 1.0), default_rect(FHD, 1.0));
    }

    #[test]
    fn a_lost_saved_position_falls_back_to_home_before_the_plain_default() {
        let home = home_on_the_laptop();
        let lost = Rect { x: -5000, y: 0, width: 600, height: 400 };
        assert_eq!(resolve(Some(lost), Some(&home), &[FHD, LAPTOP], FHD, 1.0), home.rect);
        assert_eq!(resolve(None, Some(&home), &[FHD, LAPTOP], FHD, 1.0), home.rect);
        // 보이는 자리에 두었던 창은 기본 위치가 있어도 그대로 둔다
        let kept = Rect { x: 100, y: 100, width: 600, height: 400 };
        assert_eq!(resolve(Some(kept), Some(&home), &[FHD, LAPTOP], FHD, 1.0), kept);
    }

    #[test]
    fn home_is_kept_in_its_file_until_it_is_cleared() {
        let dir = std::env::temp_dir().join(format!("deskboard-home-{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        let path = dir.join("home.json");
        let store = HomeStore::load(path.clone());
        assert_eq!(store.get(), None);
        store.set(None).unwrap();

        let home = home_on_the_laptop();
        store.set(Some(home.clone())).unwrap();
        assert_eq!(HomeStore::load(path.clone()).get(), Some(home));
        store.set(None).unwrap();
        assert_eq!(store.get(), None);
        assert_eq!(HomeStore::load(path).get(), None);
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn flush_writes_only_what_changed_and_reload_reads_it_back() {
        let dir = std::env::temp_dir().join(format!("deskboard-geo-{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        let path = dir.join("window.json");
        let store = GeometryStore::load(path.clone());
        assert_eq!(store.get(), None);
        store.flush();
        assert!(!path.exists());

        let rect = Rect { x: 10, y: 20, width: 300, height: 200 };
        store.set(rect);
        store.flush();
        assert_eq!(GeometryStore::load(path).get(), Some(rect));
    }
}
