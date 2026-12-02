//! 글을 Windows 클립보드에 넣는다.
//! 위젯은 클릭해도 앞 창이 되지 않을 수 있어, 포커스가 있어야 하는 웹 쪽 클립보드 대신 여기서 직접 넣는다.

use std::time::Duration;
use windows::Win32::Foundation::{GlobalFree, HANDLE, HWND};
use windows::Win32::System::DataExchange::{CloseClipboard, EmptyClipboard, OpenClipboard, SetClipboardData};
use windows::Win32::System::Memory::{GlobalAlloc, GlobalLock, GlobalUnlock, GMEM_MOVEABLE};

/// 유니코드 글 형식 (CF_UNICODETEXT)
const UNICODE_TEXT: u32 = 13;

/// `owner` 창의 이름으로 클립보드를 열어 글을 넣는다. 그 창을 만든 스레드에서 부른다.
pub fn set_text(owner: isize, text: &str) -> Result<(), String> {
    let wide: Vec<u16> = text.encode_utf16().chain(Some(0)).collect();
    unsafe {
        // 다른 프로그램이 잠깐 잡고 있을 수 있어 몇 번 다시 해 본다.
        let mut opened = false;
        for _ in 0..10 {
            if OpenClipboard(Some(HWND(owner as _))).is_ok() {
                opened = true;
                break;
            }
            std::thread::sleep(Duration::from_millis(20));
        }
        if !opened {
            return Err("다른 프로그램이 클립보드를 쓰고 있어 복사하지 못했습니다.".into());
        }
        let result = put(&wide);
        let _ = CloseClipboard();
        result
    }
}

/// 열려 있는 클립보드를 비우고 글을 넣는다. 넣는 데 성공하면 메모리는 Windows 의 것이 된다.
unsafe fn put(wide: &[u16]) -> Result<(), String> {
    let failed = |e: windows::core::Error| format!("클립보드에 복사하지 못했습니다. ({e})");
    EmptyClipboard().map_err(failed)?;
    let memory = GlobalAlloc(GMEM_MOVEABLE, std::mem::size_of_val(wide)).map_err(failed)?;
    let at = GlobalLock(memory) as *mut u16;
    if at.is_null() {
        let _ = GlobalFree(Some(memory));
        return Err("클립보드에 복사하지 못했습니다.".into());
    }
    std::ptr::copy_nonoverlapping(wide.as_ptr(), at, wide.len());
    let _ = GlobalUnlock(memory);
    if let Err(e) = SetClipboardData(UNICODE_TEXT, Some(HANDLE(memory.0))) {
        let _ = GlobalFree(Some(memory));
        return Err(failed(e));
    }
    Ok(())
}
