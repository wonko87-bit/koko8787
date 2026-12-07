//! 기록장의 모양. 화면(src/types.ts)과 같은 JSON 을 주고받는다.
//! 모르는 칸이 빠져 있어도 읽을 수 있도록 모든 칸에 기본값을 둔다.

use serde::{Deserialize, Serialize};

pub const VERSION: u32 = 1;

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct Log {
    pub version: u32,
    pub projects: Vec<Project>,
    pub types: Vec<AnalysisType>,
    pub entries: Vec<Entry>,
    pub settings: Settings,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct Project {
    pub id: String,
    pub name: String,
    pub color: String,
}

/// 해석 종류. 새 기록을 만들 때 조건 · 결과 칸을 미리 채워 주는 틀이다.
#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct AnalysisType {
    pub id: String,
    pub name: String,
    /// magnetic | electric | thermal | coupled | other
    pub physics: String,
    pub conditions: Vec<Field>,
    pub results: Vec<Field>,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct Field {
    pub name: String,
    pub unit: String,
}

/// 해석 한 건
#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct Entry {
    pub id: String,
    /// YYYY-MM-DD
    pub date: String,
    pub created_at: String,
    pub updated_at: String,
    pub title: String,
    pub project_id: String,
    pub type_id: String,
    pub tool: String,
    /// planned | running | done | failed | hold
    pub status: String,
    pub model_path: String,
    pub conditions: Vec<Value>,
    pub results: Vec<Value>,
    /// 메시 · 솔버 설정
    pub setup: String,
    pub runtime: String,
    pub memo: String,
    pub tags: Vec<String>,
    pub images: Vec<Image>,
    /// 해석 폴더에서 찾아 복사해 둔 해석 파일
    pub files: Vec<Attachment>,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct Value {
    pub name: String,
    pub value: String,
    pub unit: String,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct Image {
    /// 데이터 폴더 기준 경로 (images/<기록 id>/<파일 이름>)
    pub file: String,
    pub caption: String,
}

/// 기록에 복사해 둔 해석 파일
#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct Attachment {
    /// 데이터 폴더 기준 경로 (files/<기록 id>/<파일 이름>)
    pub file: String,
    /// 복사해 온 원본 경로
    pub source: String,
    pub size: u64,
    /// 원본을 마지막으로 고친 때 (YYYY-MM-DD HH:MM)
    pub modified: String,
    /// 복사한 때 (YYYY-MM-DD HH:MM)
    pub copied_at: String,
}

#[derive(Serialize, Deserialize, Clone, Debug, PartialEq, Default)]
#[serde(default, rename_all = "camelCase")]
pub struct Settings {
    /// 해석 툴 목록 (Simcenter Magnet, Ansys Maxwell …)
    pub tools: Vec<String>,
    /// 해석 파일을 찾을 폴더들 (하위 폴더 포함)
    pub source_dirs: Vec<String>,
    /// system | light | dark
    pub theme: String,
}

impl Log {
    /// 처음 실행할 때의 빈 기록장. 기본 해석 종류와 툴은 화면이 채운다.
    pub fn starter() -> Self {
        Log { version: VERSION, ..Default::default() }
    }

    /// 손으로 고친 파일이나 예전 버전에서 온 내용도 화면이 믿고 쓸 수 있게 다듬는다.
    pub fn sanitize(&mut self) {
        self.version = VERSION;
        self.entries.retain(|e| is_safe_id(&e.id));
        let mut seen = std::collections::HashSet::new();
        self.entries.retain(|e| seen.insert(e.id.clone()));
        for entry in &mut self.entries {
            entry.tags.retain(|t| !t.trim().is_empty());
            entry.images.retain(|i| is_stored_path(&i.file, "images"));
            entry.files.retain(|f| is_stored_path(&f.file, "files"));
        }
        self.projects.retain(|p| !p.id.is_empty());
        self.types.retain(|t| !t.id.is_empty());
    }

    /// 기록들이 가리키는 그림 · 해석 파일 (데이터 폴더 기준 경로)
    pub fn referenced_files(&self) -> std::collections::HashSet<String> {
        self.entries
            .iter()
            .flat_map(|e| e.images.iter().map(|i| i.file.clone()).chain(e.files.iter().map(|f| f.file.clone())))
            .collect()
    }
}

/// 기록 id 는 그림 폴더 이름으로도 쓰이므로 글자·숫자·`-`·`_` 만 받는다.
pub fn is_safe_id(id: &str) -> bool {
    !id.is_empty() && id.len() <= 64 && id.chars().all(|c| c.is_ascii_alphanumeric() || c == '-' || c == '_')
}

/// `<folder>/<id>/<이름>` 꼴이고 폴더 밖을 가리키지 않는지 (folder 는 images 또는 files)
pub fn is_stored_path(file: &str, folder: &str) -> bool {
    let parts: Vec<&str> = file.split('/').collect();
    parts.len() == 3
        && parts[0] == folder
        && is_safe_id(parts[1])
        && !parts[2].is_empty()
        && parts[2] != "."
        && parts[2] != ".."
        && !parts[2].contains('\\')
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn missing_fields_take_defaults() {
        let log: Log = serde_json::from_str(r#"{"entries":[{"id":"a1","title":"모터"}]}"#).unwrap();
        assert_eq!(log.entries[0].title, "모터");
        assert!(log.entries[0].conditions.is_empty());
        assert_eq!(log.settings.theme, "");
    }

    #[test]
    fn sanitize_drops_unsafe_and_duplicate_entries() {
        let mut log = Log::starter();
        for id in ["ok-1", "../evil", "", "ok-1", "ok_2"] {
            log.entries.push(Entry { id: id.into(), ..Default::default() });
        }
        log.entries[0].tags = vec!["자계".into(), "  ".into()];
        log.entries[0].images = vec![
            Image { file: "images/ok-1/a.png".into(), caption: String::new() },
            Image { file: "images/../a.png".into(), caption: String::new() },
            Image { file: "C:/a.png".into(), caption: String::new() },
        ];
        log.sanitize();
        let ids: Vec<_> = log.entries.iter().map(|e| e.id.as_str()).collect();
        assert_eq!(ids, ["ok-1", "ok_2"]);
        assert_eq!(log.entries[0].tags, ["자계"]);
        assert_eq!(log.entries[0].images.len(), 1);
    }

    #[test]
    fn image_paths_stay_inside_the_images_folder() {
        assert!(is_stored_path("images/abc/flux 1.png", "images"));
        assert!(is_stored_path("files/abc/motor.mn", "files"));
        assert!(!is_stored_path("files/abc/motor.mn", "images"));
        for bad in ["images/abc", "images/../x/a.png", "images/abc/..", "other/abc/a.png", "images/abc/a\\..\\b.png", "images/abc/d/e.png"] {
            assert!(!is_stored_path(bad, "images"), "{bad}");
        }
    }
}
