//! 타일이 가리키는 대상을 열고, 대상이 어떤 종류인지 알아낸다.

use serde::Serialize;
use std::path::Path;

#[derive(Serialize, Debug, PartialEq)]
pub struct TargetInfo {
    /// folder | program | file | link
    pub kind: &'static str,
    /// 경로가 지금 실제로 있는지 (링크는 확인하지 않고 true)
    pub exists: bool,
}

const PROGRAM_EXTENSIONS: [&str; 7] = ["exe", "lnk", "bat", "cmd", "com", "msi", "appref-ms"];

/// `https://…`, `mailto:…`, `ms-settings:…`, `shell:startup` 처럼 "이름:" 으로 시작하면 링크로 본다.
/// 드라이브 문자(`C:\…`)와 헷갈리지 않도록 이름은 두 글자 이상이어야 한다.
pub fn is_link(target: &str) -> bool {
    match target.split_once(':') {
        Some((scheme, rest)) => {
            scheme.len() >= 2
                && !rest.is_empty()
                && scheme.starts_with(|c: char| c.is_ascii_alphabetic())
                && scheme.chars().all(|c| c.is_ascii_alphanumeric() || matches!(c, '+' | '-' | '.'))
        }
        None => false,
    }
}

pub fn classify(target: &str) -> TargetInfo {
    let target = target.trim();
    if is_link(target) {
        return TargetInfo { kind: "link", exists: true };
    }
    let path = Path::new(target);
    let extension = path.extension().map(|e| e.to_string_lossy().to_lowercase());
    let by_name = match extension.as_deref() {
        Some(ext) if PROGRAM_EXTENSIONS.contains(&ext) => "program",
        Some(_) => "file",
        None => "folder",
    };
    match std::fs::metadata(path) {
        Ok(meta) if meta.is_dir() => TargetInfo { kind: "folder", exists: true },
        Ok(_) => TargetInfo { kind: if by_name == "folder" { "file" } else { by_name }, exists: true },
        Err(_) => TargetInfo { kind: by_name, exists: false },
    }
}

/// 타일에서 복사해 갈 폴더 경로.
/// 폴더면 그 경로, 파일·프로그램이면 그것이 들어 있는 폴더다. 바로가기(.lnk)는 가리키는 실제 대상을 기준으로 한다.
/// 주소(링크)에는 폴더가 없으므로 주소를 그대로 돌려준다.
pub fn folder_of(target: &str) -> String {
    let target = target.trim();
    if is_link(target) {
        return target.to_string();
    }
    #[cfg(windows)]
    if let Some(real) = shortcut_target(Path::new(target)) {
        return containing_folder(&real);
    }
    containing_folder(target)
}

fn containing_folder(target: &str) -> String {
    let folder = if classify(target).kind == "folder" {
        target.to_string()
    } else {
        match Path::new(target).parent() {
            Some(parent) if !parent.as_os_str().is_empty() => parent.to_string_lossy().into_owned(),
            _ => target.to_string(),
        }
    };
    // `C:\Tools\` 처럼 끝에 붙은 구분자는 뗀다. `C:\` 나 `/` 같은 뿌리는 그대로 둔다.
    let trimmed = folder.trim_end_matches(['\\', '/']);
    if trimmed.is_empty() || trimmed.ends_with(':') {
        folder
    } else {
        trimmed.to_string()
    }
}

/// 바로가기 파일(.lnk)이 가리키는 실제 경로. 바로가기가 아니거나 읽지 못하면 None.
#[cfg(windows)]
fn shortcut_target(path: &Path) -> Option<String> {
    use std::os::windows::ffi::OsStrExt;
    use windows::core::{Interface, PCWSTR};
    use windows::Win32::System::Com::{
        CoCreateInstance, CoInitializeEx, CoUninitialize, IPersistFile, CLSCTX_INPROC_SERVER, COINIT_APARTMENTTHREADED,
        COINIT_DISABLE_OLE1DDE, STGM_READ,
    };
    use windows::Win32::UI::Shell::{IShellLinkW, ShellLink};

    if !path.extension().is_some_and(|ext| ext.eq_ignore_ascii_case("lnk")) {
        return None;
    }
    let file: Vec<u16> = path.as_os_str().encode_wide().chain(Some(0)).collect();
    unsafe {
        let com = CoInitializeEx(None, COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE);
        let read = || -> Option<String> {
            let link: IShellLinkW = CoCreateInstance(&ShellLink, None, CLSCTX_INPROC_SERVER).ok()?;
            link.cast::<IPersistFile>().ok()?.Load(PCWSTR(file.as_ptr()), STGM_READ).ok()?;
            let mut buffer = [0u16; 1024];
            link.GetPath(&mut buffer, std::ptr::null_mut(), 0).ok()?;
            let length = buffer.iter().position(|&c| c == 0).unwrap_or(buffer.len());
            let target = String::from_utf16_lossy(&buffer[..length]);
            (!target.is_empty()).then_some(target)
        };
        let target = read();
        if com.is_ok() {
            CoUninitialize();
        }
        target
    }
}

/// 탐색기에서 더블클릭한 것과 같은 방식으로 연다.
/// `elevated` 면 "관리자 권한으로 실행"과 같아서, Windows 가 먼저 확인 창(UAC)을 띄운다.
#[cfg(windows)]
pub fn open(target: &str, elevated: bool) -> Result<(), String> {
    use std::os::windows::ffi::OsStrExt;
    use windows::core::{w, PCWSTR};
    use windows::Win32::System::Com::{
        CoInitializeEx, CoUninitialize, COINIT_APARTMENTTHREADED, COINIT_DISABLE_OLE1DDE,
    };
    use windows::Win32::UI::Shell::ShellExecuteW;
    use windows::Win32::UI::WindowsAndMessaging::SW_SHOWNORMAL;

    let target = target.trim();
    if target.is_empty() {
        return Err("열 대상이 비어 있습니다.".into());
    }
    let wide = |s: &std::ffi::OsStr| -> Vec<u16> { s.encode_wide().chain(Some(0)).collect() };
    let file = wide(target.as_ref());
    // 프로그램이 자기 폴더를 기준으로 파일을 찾는 경우가 있어, 탐색기처럼 대상의 폴더에서 시작한다.
    let directory = if is_link(target) {
        None
    } else {
        Path::new(target).parent().filter(|p| p.is_dir()).map(|p| wide(p.as_os_str()))
    };

    let code = unsafe {
        // 셸 확장이 COM 을 쓰므로 이 스레드에서 초기화해 둔다.
        let com = CoInitializeEx(None, COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE);
        let result = ShellExecuteW(
            None,
            if elevated { w!("runas") } else { PCWSTR::null() },
            PCWSTR(file.as_ptr()),
            PCWSTR::null(),
            directory.as_ref().map_or(PCWSTR::null(), |d| PCWSTR(d.as_ptr())),
            SW_SHOWNORMAL,
        );
        if com.is_ok() {
            CoUninitialize();
        }
        result.0 as isize
    };

    // ShellExecute 는 32 보다 큰 값을 돌려주면 성공이다.
    if code > 32 {
        return Ok(());
    }
    Err(match code {
        2 | 3 => format!("대상을 찾을 수 없습니다: {target}"),
        5 => "접근이 거부되었거나 실행이 취소되었습니다.".into(),
        31 => "이 파일을 열 프로그램이 지정되어 있지 않습니다.".into(),
        other => format!("열지 못했습니다 (오류 {other}): {target}"),
    })
}

#[cfg(not(windows))]
pub fn open(_target: &str, _elevated: bool) -> Result<(), String> {
    Err("바로가기 실행은 Windows 에서만 지원합니다.".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn urls_and_shell_uris_are_links() {
        for target in ["https://example.com", "mailto:a@b.c", "ms-settings:display", "shell:startup"] {
            assert!(is_link(target), "{target}");
        }
    }

    #[test]
    fn paths_are_not_links() {
        for target in [r"C:\Users\me", "C:/Users/me", r"\\server\share", "notes.txt", "", "https:"] {
            assert!(!is_link(target), "{target}");
        }
    }

    #[test]
    fn folder_of_a_folder_is_itself_and_of_a_file_is_where_it_sits() {
        let dir = std::env::temp_dir().join(format!("deskboard-folder-of-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(dir.join("v1.2")).unwrap();
        std::fs::write(dir.join("tool.exe"), b"").unwrap();
        std::fs::write(dir.join("README"), b"").unwrap();
        let here = dir.to_string_lossy().into_owned();
        let of = |name: &str| folder_of(&dir.join(name).to_string_lossy());

        assert_eq!(folder_of(&here), here);
        assert_eq!(of("v1.2"), dir.join("v1.2").to_string_lossy());
        assert_eq!(of("tool.exe"), here);
        // 확장자가 없어도 실제로 파일이면 그것이 들어 있는 폴더
        assert_eq!(of("README"), here);
        // 지금은 없는 경로는 이름으로 짐작한다
        assert_eq!(of("gone.exe"), here);
        assert_eq!(of("gone"), dir.join("gone").to_string_lossy());
        // 앞뒤 공백과 끝의 구분자는 뗀다
        let separator = std::path::MAIN_SEPARATOR;
        assert_eq!(folder_of(&format!("  {here}{separator} ")), here);
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn folder_of_keeps_roots_links_and_bare_names_as_they_are() {
        assert_eq!(folder_of("/"), "/");
        assert_eq!(folder_of(r"C:\"), r"C:\");
        assert_eq!(folder_of("https://example.com/a/b"), "https://example.com/a/b");
        assert_eq!(folder_of("shell:startup"), "shell:startup");
        assert_eq!(folder_of("notes.txt"), "notes.txt");
        assert_eq!(folder_of(""), "");
    }

    #[test]
    fn existing_paths_are_classified_by_what_is_on_disk() {
        let dir = std::env::temp_dir().join(format!("deskboard-classify-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(dir.join("v1.2")).unwrap();
        std::fs::write(dir.join("tool.exe"), b"").unwrap();
        std::fs::write(dir.join("README"), b"").unwrap();
        std::fs::write(dir.join("memo.txt"), b"").unwrap();

        let kind = |name: &str| classify(&dir.join(name).to_string_lossy());
        // 이름에 점이 있어도 실제로 폴더면 폴더
        assert_eq!(kind("v1.2"), TargetInfo { kind: "folder", exists: true });
        assert_eq!(kind("tool.exe"), TargetInfo { kind: "program", exists: true });
        // 확장자가 없어도 실제로 파일이면 파일
        assert_eq!(kind("README"), TargetInfo { kind: "file", exists: true });
        assert_eq!(kind("memo.txt"), TargetInfo { kind: "file", exists: true });
    }

    #[test]
    fn missing_paths_are_guessed_from_the_name_and_flagged() {
        assert_eq!(classify(r"Z:\nope\app.EXE"), TargetInfo { kind: "program", exists: false });
        assert_eq!(classify("/definitely/not/here"), TargetInfo { kind: "folder", exists: false });
        assert_eq!(classify("/definitely/not/here.pdf"), TargetInfo { kind: "file", exists: false });
    }

    #[test]
    fn links_are_not_checked_on_disk() {
        assert_eq!(classify("  https://example.com  "), TargetInfo { kind: "link", exists: true });
    }
}
