mod export;
mod files;
mod images;
mod model;
mod store;

use base64::Engine;
use model::Log;
use serde::Serialize;
use std::path::{Path, PathBuf};
use store::Store;
use tauri::{AppHandle, Manager, State};
use tauri_plugin_opener::OpenerExt;

/// 데이터 폴더 (문서\SimLog). 기록 파일, 그림, 백업, 엑셀 내보내기가 모두 여기 있다.
struct Root(PathBuf);

impl Root {
    /// 화면이 넘긴 경로. `images/…` 처럼 데이터 폴더 기준이면 데이터 폴더에 붙인다.
    fn resolve(&self, path: &str) -> PathBuf {
        if model::is_stored_path(path, "images") || model::is_stored_path(path, "files") {
            self.0.join(path)
        } else {
            PathBuf::from(path)
        }
    }

    fn folder(&self, kind: &str) -> Result<PathBuf, String> {
        let dir = match kind {
            "data" => self.0.clone(),
            "backups" | "images" | "files" | "exports" => self.0.join(kind),
            _ => return Err(format!("모르는 폴더: {kind}")),
        };
        std::fs::create_dir_all(&dir).map_err(|e| format!("폴더를 만들지 못했습니다: {e}"))?;
        Ok(dir)
    }
}

#[tauri::command]
fn load_log(store: State<'_, Store>) -> Log {
    store.get()
}

#[tauri::command]
fn save_log(store: State<'_, Store>, log: Log) -> Result<(), String> {
    store.replace(log)
}

#[tauri::command]
fn data_dir(root: State<'_, Root>) -> String {
    root.0.to_string_lossy().into_owned()
}

#[tauri::command(async)]
fn save_pasted_image(root: State<'_, Root>, entry_id: String, data: String, ext: String) -> Result<String, String> {
    let bytes = base64::engine::general_purpose::STANDARD.decode(data.trim()).map_err(|_| "그림 데이터가 깨져 있습니다.".to_string())?;
    images::save_bytes(&root.0, &entry_id, &ext, &bytes)
}

#[derive(Serialize)]
struct Imported {
    files: Vec<String>,
    errors: Vec<String>,
}

#[tauri::command(async)]
fn import_images(root: State<'_, Root>, entry_id: String, paths: Vec<String>) -> Imported {
    let mut imported = Imported { files: Vec::new(), errors: Vec::new() };
    for path in paths {
        match images::import_file(&root.0, &entry_id, Path::new(&path)) {
            Ok(file) => imported.files.push(file),
            Err(e) => imported.errors.push(e),
        }
    }
    imported
}

/// 해석 폴더들에서 이름이 맞는 파일을 찾는다. 네트워크 드라이브일 수 있어 메인 스레드 밖에서 돈다.
#[tauri::command(async)]
fn search_files(root: State<'_, Root>, dirs: Vec<String>, query: String) -> Result<files::SearchResult, String> {
    files::search(&dirs, &query, &root.0)
}

/// 찾은 해석 파일을 이 기록의 보관 폴더(files/<기록 id>)로 복사한다.
#[tauri::command(async)]
fn attach_file(root: State<'_, Root>, entry_id: String, source: String) -> Result<model::Attachment, String> {
    files::copy_into(&root.0, &entry_id, Path::new(&source))
}

/// 파일을 기본 프로그램으로 연다 (모델 파일은 해석 툴로, 그림은 그림 보기로).
#[tauri::command(async)]
fn open_path(app: AppHandle, root: State<'_, Root>, path: String) -> Result<(), String> {
    let path = root.resolve(path.trim());
    if !path.exists() {
        return Err(format!("파일을 찾을 수 없습니다: {}", path.display()));
    }
    app.opener().open_path(path.to_string_lossy(), None::<&str>).map_err(|e| format!("열지 못했습니다: {e}"))
}

/// 탐색기에서 그 파일이 있는 폴더를 열고 파일을 골라 둔다.
#[tauri::command(async)]
fn reveal_path(app: AppHandle, root: State<'_, Root>, path: String) -> Result<(), String> {
    let path = root.resolve(path.trim());
    if path.exists() {
        return app.opener().reveal_item_in_dir(&path).map_err(|e| format!("폴더를 열지 못했습니다: {e}"));
    }
    // 파일은 없어도 폴더가 남아 있으면 폴더라도 연다.
    match path.parent().filter(|p| p.is_dir()) {
        Some(dir) => app.opener().open_path(dir.to_string_lossy(), None::<&str>).map_err(|e| e.to_string()),
        None => Err(format!("폴더를 찾을 수 없습니다: {}", path.display())),
    }
}

#[tauri::command(async)]
fn open_folder(app: AppHandle, root: State<'_, Root>, kind: String) -> Result<(), String> {
    let dir = root.folder(&kind)?;
    app.opener().open_path(dir.to_string_lossy(), None::<&str>).map_err(|e| format!("폴더를 열지 못했습니다: {e}"))
}

/// 엑셀 파일을 exports 폴더에 쓰고, 탐색기에서 보여 준 뒤 경로를 돌려준다.
#[tauri::command(async)]
fn export_xlsx(app: AppHandle, root: State<'_, Root>, sheets: Vec<export::Sheet>, name: String) -> Result<String, String> {
    let dir = root.folder("exports")?;
    let path = images::unique_path(&dir, &name, "xlsx");
    export::write_xlsx(&sheets, &path).map_err(|e| format!("엑셀 파일을 쓰지 못했습니다: {e}"))?;
    let _ = app.opener().reveal_item_in_dir(&path);
    Ok(path.to_string_lossy().into_owned())
}

#[tauri::command]
fn export_log(store: State<'_, Store>, path: String) -> Result<(), String> {
    let json = serde_json::to_string_pretty(&store.get()).map_err(|e| e.to_string())?;
    std::fs::write(&path, json).map_err(|e| format!("백업 파일을 쓰지 못했습니다: {e}"))
}

/// 백업 파일의 내용으로 기록장을 통째로 바꾸고, 바뀐 기록장을 돌려준다.
#[tauri::command]
fn import_log(store: State<'_, Store>, path: String) -> Result<Log, String> {
    let text = std::fs::read_to_string(&path).map_err(|e| format!("백업 파일을 읽지 못했습니다: {e}"))?;
    store.replace(store::parse_backup(&text)?)?;
    Ok(store.get())
}

#[tauri::command]
fn backup_dir(store: State<'_, Store>) -> String {
    let dir = store.backup_dir();
    let _ = std::fs::create_dir_all(&dir);
    dir.to_string_lossy().into_owned()
}

fn data_root(app: &AppHandle) -> Result<PathBuf, String> {
    let base = app.path().document_dir().or_else(|_| app.path().app_data_dir()).map_err(|e| e.to_string())?;
    let dir = base.join("SimLog");
    std::fs::create_dir_all(&dir).map_err(|e| format!("데이터 폴더를 만들 수 없습니다: {e}"))?;
    Ok(dir)
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        // 두 번 실행하면 같은 파일을 두 창이 번갈아 덮어쓰게 되므로, 이미 떠 있는 창을 앞으로 가져온다.
        .plugin(tauri_plugin_single_instance::init(|app, _args, _cwd| {
            if let Some(window) = app.get_webview_window("main") {
                let _ = window.unminimize();
                let _ = window.show();
                let _ = window.set_focus();
            }
        }))
        .plugin(tauri_plugin_window_state::Builder::default().build())
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_opener::init())
        .setup(|app| {
            let root = data_root(app.handle())?;
            let store = Store::open(root.join("simlog.json"));

            // 그림은 asset:// 주소로 바로 보여 준다. 데이터 폴더의 그림만 열어 둔다.
            app.asset_protocol_scope().allow_directory(root.join("images"), true)?;

            // 어느 기록도 쓰지 않는 그림을 휴지통으로 치운다. 시작을 늦추지 않게 따로 돈다.
            let referenced = store.get().referenced_files();
            let sweep_root = root.clone();
            std::thread::spawn(move || {
                images::sweep(&sweep_root, "images", &referenced);
                images::sweep(&sweep_root, "files", &referenced);
            });

            app.manage(store);
            app.manage(Root(root));
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            load_log,
            save_log,
            data_dir,
            save_pasted_image,
            import_images,
            search_files,
            attach_file,
            open_path,
            reveal_path,
            open_folder,
            export_xlsx,
            export_log,
            import_log,
            backup_dir,
        ])
        .run(tauri::generate_context!())
        .expect("error while running SimLog");
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn relative_image_paths_resolve_inside_the_data_folder() {
        let root = Root(PathBuf::from("/data/SimLog"));
        assert_eq!(root.resolve("images/e1/a.png"), PathBuf::from("/data/SimLog/images/e1/a.png"));
        assert_eq!(root.resolve("files/e1/motor.mn"), PathBuf::from("/data/SimLog/files/e1/motor.mn"));
        assert_eq!(root.resolve("images/../secret"), PathBuf::from("images/../secret"));
        assert_eq!(root.resolve("D:/model.mn"), PathBuf::from("D:/model.mn"));
        assert!(root.folder("../x").is_err());
    }
}
