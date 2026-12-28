use std::cell::RefCell;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::Once;
use std::thread;
use std::time::{Duration, Instant};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, LRESULT, RECT, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, CreateCompatibleDC, CreateFontW, CreatePen, CreateSolidBrush, DeleteDC,
    DeleteObject, EndPaint, FillRect, GetTextMetricsW, Rectangle, SelectObject, SetBkColor,
    SetTextColor, CLEARTYPE_QUALITY, CLIP_DEFAULT_PRECIS, DEFAULT_CHARSET, DEFAULT_PITCH, FF_SWISS,
    FW_SEMIBOLD, HBRUSH, HDC, HFONT, OUT_DEFAULT_PRECIS, PAINTSTRUCT, PS_SOLID, TEXTMETRICW,
};
use windows::Win32::System::Com::{
    CoInitializeEx, CoTaskMemFree, CoUninitialize, CreateBindCtx, GetRunningObjectTable,
    IMoniker, COINIT_APARTMENTTHREADED,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::Input::KeyboardAndMouse::SetFocus;
use windows::Win32::UI::Shell::ShellExecuteW;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, DispatchMessageW, GetClientRect, GetMessageW,
    GetWindowTextW, LoadCursorW, MessageBoxW, RegisterClassW, SendMessageW, SetForegroundWindow,
    TranslateMessage, ES_AUTOHSCROLL, IDC_ARROW, MB_ICONWARNING, MB_OK, MSG, SW_SHOWNORMAL,
    WA_INACTIVE, WINDOW_STYLE, WM_ACTIVATE, WM_CTLCOLOREDIT, WM_KEYDOWN, WM_PAINT, WM_SETFONT,
    WNDCLASSW, WS_CHILD, WS_EX_TOOLWINDOW, WS_EX_TOPMOST, WS_POPUP, WS_VISIBLE,
};

use crate::office::{close_office_window, is_window_alive, show_and_activate, OfficeApp};

const INLINE_HOST_CLASS: PCWSTR = w!("OfficeTabRsInlineRenameHost");
const EM_SETSEL: u32 = 0x00B1;

static REGISTER_INLINE_ONCE: Once = Once::new();

fn app_extensions(app: OfficeApp) -> &'static [&'static str] {
    match app {
        OfficeApp::Word => &["docx", "doc", "docm", "dotx", "dotm", "rtf", "odt"],
        OfficeApp::Excel => &["xlsx", "xls", "xlsm", "xlsb", "xltx", "csv", "ods"],
        OfficeApp::PowerPoint => &["pptx", "ppt", "pptm", "ppsx", "potx", "odp"],
    }
}

fn percent_decode_utf8(input: &str) -> String {
    let bytes = input.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            if let Ok(hex) = std::str::from_utf8(&bytes[i + 1..i + 3]) {
                if let Ok(val) = u8::from_str_radix(hex, 16) {
                    out.push(val);
                    i += 3;
                    continue;
                }
            }
        }
        out.push(bytes[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

fn collect_onedrive_roots() -> Vec<PathBuf> {
    let mut roots = Vec::new();
    for var in [
        "OneDrive",
        "OneDriveConsumer",
        "OneDriveCommercial",
        "USERPROFILE",
    ] {
        if let Ok(val) = std::env::var(var) {
            let p = PathBuf::from(val);
            if p.exists() && !roots.contains(&p) {
                roots.push(p);
            }
        }
    }
    roots
}

fn resolve_rot_path(raw: &str, roots: &[PathBuf]) -> Option<PathBuf> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }

    if !trimmed.starts_with("http://") && !trimmed.starts_with("https://") {
        let p = PathBuf::from(trimmed);
        return if p.exists() { Some(p) } else { None };
    }

    let decoded = percent_decode_utf8(trimmed);
    let after_scheme = decoded
        .strip_prefix("https://")
        .or_else(|| decoded.strip_prefix("http://"))?;
    let slash_idx = after_scheme.find('/')?;
    let host = &after_scheme[..slash_idx].to_lowercase();
    let path_part = &after_scheme[slash_idx + 1..];
    let segments: Vec<&str> = path_part.split('/').filter(|s| !s.is_empty()).collect();
    if segments.is_empty() {
        return None;
    }

    let mut rel_candidates: Vec<PathBuf> = Vec::new();
    if host.contains("d.docs.live.net") && segments.len() >= 2 {
        rel_candidates.push(segments[1..].iter().collect());
        if segments.len() >= 3 {
            rel_candidates.push(segments[2..].iter().collect());
        }
    } else if host.contains("sharepoint.com") {
        for (idx, seg) in segments.iter().enumerate() {
            if seg.eq_ignore_ascii_case("Documents")
                || seg.eq_ignore_ascii_case("Shared Documents")
            {
                if idx + 1 < segments.len() {
                    rel_candidates.push(segments[idx + 1..].iter().collect());
                }
                rel_candidates.push(segments[idx..].iter().collect());
            }
        }
    }

    for start in 1..segments.len() {
        let rel: PathBuf = segments[start..].iter().collect();
        if !rel_candidates.contains(&rel) {
            rel_candidates.push(rel);
        }
    }

    for root in roots {
        for rel in &rel_candidates {
            let full = root.join(rel);
            if full.exists() {
                return Some(full);
            }
        }
    }

    None
}

/// Queries the Windows Running Object Table (ROT) on demand to find the full disk path
/// of an open Word/Excel/PowerPoint document matching `tab_title` (supports local & OneDrive files).
pub fn find_office_file_path(app: OfficeApp, tab_title: &str) -> Option<PathBuf> {
    let title_lower = tab_title.trim().to_lowercase();
    if title_lower.is_empty() {
        return None;
    }
    let valid_exts = app_extensions(app);
    let onedrive_roots = collect_onedrive_roots();

    let mut candidates: Vec<PathBuf> = Vec::new();
    unsafe {
        let init_hr = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
        let did_init = init_hr.is_ok();

        if let (Ok(rot), Ok(bctx)) = (GetRunningObjectTable(0), CreateBindCtx(0)) {
            if let Ok(enum_moniker) = rot.EnumRunning() {
                let mut fetched = 0u32;
                let mut monikers: [Option<IMoniker>; 1] = [None];
                while enum_moniker.Next(&mut monikers, Some(&mut fetched)).is_ok() && fetched == 1 {
                    if let Some(m) = monikers[0].take() {
                        if let Ok(pwstr) = m.GetDisplayName(&bctx, None) {
                            let s = pwstr.to_string().unwrap_or_default();
                            CoTaskMemFree(Some(pwstr.0 as *const _));

                            if let Some(p) = resolve_rot_path(&s, &onedrive_roots) {
                                if let Some(ext) = p.extension().and_then(|e| e.to_str()) {
                                    if valid_exts.iter().any(|ve| ve.eq_ignore_ascii_case(ext)) {
                                        candidates.push(p);
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        if did_init {
            CoUninitialize();
        }
    }

    for p in &candidates {
        if let Some(fname) = p.file_name().and_then(|f| f.to_str()) {
            if fname.to_lowercase() == title_lower {
                return Some(p.clone());
            }
        }
    }
    for p in &candidates {
        if let Some(stem) = p.file_stem().and_then(|f| f.to_str()) {
            if stem.to_lowercase() == title_lower {
                return Some(p.clone());
            }
        }
    }
    for p in &candidates {
        if let Some(fname) = p.file_name().and_then(|f| f.to_str()) {
            if title_lower.starts_with(&fname.to_lowercase()) {
                return Some(p.clone());
            }
        }
        if let Some(stem) = p.file_stem().and_then(|f| f.to_str()) {
            let sl = stem.to_lowercase();
            if title_lower.starts_with(&sl) {
                let rest = &title_lower[sl.len()..];
                if rest.starts_with(' ') || rest.starts_with('[') || rest.starts_with('-') {
                    return Some(p.clone());
                }
            }
        }
    }

    None
}

/// Opens Windows Explorer with `path` selected and highlighted (handles spaces, commas & Unicode).
pub fn open_containing_folder(path: &Path) {
    let _ = Command::new("explorer.exe")
        .raw_arg(format!("/select,\"{}\"", path.display()))
        .spawn();
}

pub fn rename_open_office_file(
    owner_hwnd: HWND,
    office_hwnd: HWND,
    old_path: PathBuf,
    new_stem_input: String,
) {
    let cleaned = new_stem_input.trim();
    if cleaned.is_empty() {
        return;
    }

    const INVALID_CHARS: [char; 9] = ['\\', '/', ':', '*', '?', '"', '<', '>', '|'];
    if cleaned.chars().any(|c| INVALID_CHARS.contains(&c)) {
        show_warning(
            owner_hwnd,
            "Tên file không được chứa ký tự đặc biệt: \\ / : * ? \" < > |",
        );
        return;
    }

    let Some(parent) = old_path.parent() else {
        return;
    };
    let old_ext = old_path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("");

    let new_file_name = if !old_ext.is_empty()
        && !cleaned
            .to_lowercase()
            .ends_with(&format!(".{}", old_ext.to_lowercase()))
    {
        format!("{}.{}", cleaned, old_ext)
    } else {
        cleaned.to_string()
    };

    let new_path = parent.join(&new_file_name);
    if new_path == old_path {
        return;
    }
    if new_path.exists() {
        show_warning(
            owner_hwnd,
            &format!("File \"{}\" đã tồn tại trong thư mục này.", new_file_name),
        );
        return;
    }

    show_and_activate(office_hwnd);
    close_office_window(office_hwnd);

    let raw_hwnd = office_hwnd.0 as usize;
    let raw_owner = owner_hwnd.0 as usize;
    thread::spawn(move || {
        let hwnd = HWND(raw_hwnd as *mut _);
        let owner = HWND(raw_owner as *mut _);
        let deadline = Instant::now() + Duration::from_secs(20);

        while Instant::now() < deadline {
            if !is_window_alive(hwnd) {
                let mut last_err = String::new();
                // Allow up to 5 seconds (100 * 50ms) for Office / OneDrive to release the file lock
                for _ in 0..100 {
                    match std::fs::rename(&old_path, &new_path) {
                        Ok(()) => {
                            let wide: Vec<u16> = new_path
                                .to_string_lossy()
                                .encode_utf16()
                                .chain(std::iter::once(0))
                                .collect();
                            unsafe {
                                let _ = ShellExecuteW(
                                    HWND::default(),
                                    w!("open"),
                                    PCWSTR(wide.as_ptr()),
                                    None,
                                    None,
                                    SW_SHOWNORMAL,
                                );
                            }
                            return;
                        }
                        Err(e) => {
                            last_err = e.to_string();
                            thread::sleep(Duration::from_millis(50));
                        }
                    }
                }
                // Rename failed (e.g. file locked by another app / OneDrive) -> notify & reopen old file
                show_warning(
                    owner,
                    &format!("Không thể đổi tên file (file đang bị khóa):\n{}", last_err),
                );
                let wide: Vec<u16> = old_path
                    .to_string_lossy()
                    .encode_utf16()
                    .chain(std::iter::once(0))
                    .collect();
                unsafe {
                    let _ = ShellExecuteW(
                        HWND::default(),
                        w!("open"),
                        PCWSTR(wide.as_ptr()),
                        None,
                        None,
                        SW_SHOWNORMAL,
                    );
                }
                return;
            }
            thread::sleep(Duration::from_millis(40));
        }
    });
}

pub fn show_warning(owner: HWND, text: &str) {
    let wide: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
    unsafe {
        let _ = MessageBoxW(
            owner,
            PCWSTR(wide.as_ptr()),
            w!("OfficeTab RS"),
            MB_OK | MB_ICONWARNING,
        );
    }
}

// ---------------------------------------------------------------------------
// Inline Tab Rename Editor (borderless box right over the tab; Enter = OK, Esc/click outside = Cancel)
// ---------------------------------------------------------------------------

struct InlineEditorState {
    bg_brush: HBRUSH,
    bg_color: u32,
    fg_color: u32,
    accent: u32,
    created_at: Instant,
    done: bool,
    accepted: bool,
}

thread_local! {
    static INLINE_STATE: RefCell<Option<InlineEditorState>> = const { RefCell::new(None) };
}

/// Shows a borderless inline text editor directly over `screen_rect` on the tab bar.
/// Returns `Some(new_name)` when the user presses Enter, or `None` on Esc / clicking outside.
pub fn prompt_inline_rename(
    screen_rect: RECT,
    dpi: u32,
    dark: bool,
    accent: u32,
    current_stem: &str,
) -> Option<String> {
    REGISTER_INLINE_ONCE.call_once(|| unsafe {
        let hinstance = GetModuleHandleW(None).unwrap_or_default();
        let wc = WNDCLASSW {
            lpfnWndProc: Some(inline_host_wnd_proc),
            hInstance: hinstance.into(),
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            lpszClassName: INLINE_HOST_CLASS,
            ..Default::default()
        };
        let _ = RegisterClassW(&wc);
    });

    let w = (screen_rect.right - screen_rect.left).max(120);
    let h = (screen_rect.bottom - screen_rect.top).max(22);
    let bg_color = if dark { 0x002B2B2B } else { 0x00FFFFFF };
    let fg_color = if dark { 0x00F5F5F5 } else { 0x001A1A1A };

    unsafe {
        let hinstance = GetModuleHandleW(None).unwrap_or_default();
        let bg_brush = CreateSolidBrush(COLORREF(bg_color));

        INLINE_STATE.with(|cell| {
            *cell.borrow_mut() = Some(InlineEditorState {
                bg_brush,
                bg_color,
                fg_color,
                accent,
                created_at: Instant::now(),
                done: false,
                accepted: false,
            });
        });

        let Ok(host_hwnd) = CreateWindowExW(
            WS_EX_TOPMOST | WS_EX_TOOLWINDOW,
            INLINE_HOST_CLASS,
            w!(""),
            WS_POPUP | WS_VISIBLE,
            screen_rect.left,
            screen_rect.top,
            w,
            h,
            None,
            None,
            hinstance,
            None,
        ) else {
            INLINE_STATE.with(|cell| *cell.borrow_mut() = None);
            let _ = DeleteObject(bg_brush);
            return None;
        };

        let scale = |px: i32| ((px as i64 * dpi.max(96) as i64) / 96).max(1) as i32;
        let font_h = -scale(13);
        let font: HFONT = CreateFontW(
            font_h,
            0,
            0,
            0,
            FW_SEMIBOLD.0 as i32,
            0,
            0,
            0,
            DEFAULT_CHARSET.0 as u32,
            OUT_DEFAULT_PRECIS.0 as u32,
            CLIP_DEFAULT_PRECIS.0 as u32,
            CLEARTYPE_QUALITY.0 as u32,
            (DEFAULT_PITCH.0 | FF_SWISS.0) as u32,
            w!("Segoe UI"),
        );

        // Measure exact pixel height (`tmHeight`) of Segoe UI at this DPI for true vertical centering
        let tm_height = {
            let dc = CreateCompatibleDC(HDC::default());
            let old = SelectObject(dc, font);
            let mut tm = TEXTMETRICW::default();
            let ok = GetTextMetricsW(dc, &mut tm).as_bool();
            SelectObject(dc, old);
            let _ = DeleteDC(dc);
            if ok && tm.tmHeight > 0 {
                tm.tmHeight
            } else {
                (-font_h) + scale(4)
            }
        };

        let initial_wide: Vec<u16> = current_stem
            .encode_utf16()
            .chain(std::iter::once(0))
            .collect();

        let pad_x = scale(8);
        let edit_h = tm_height.min(h - scale(4)).max(14);
        let pad_y = ((h - edit_h) / 2).max(scale(2));
        let Ok(edit_hwnd) = CreateWindowExW(
            Default::default(),
            w!("EDIT"),
            PCWSTR(initial_wide.as_ptr()),
            WS_CHILD | WS_VISIBLE | WINDOW_STYLE(ES_AUTOHSCROLL as u32),
            pad_x,
            pad_y,
            (w - pad_x * 2).max(40),
            edit_h,
            host_hwnd,
            None,
            hinstance,
            None,
        ) else {
            let _ = DestroyWindow(host_hwnd);
            let _ = DeleteObject(font);
            let _ = DeleteObject(bg_brush);
            INLINE_STATE.with(|cell| *cell.borrow_mut() = None);
            return None;
        };

        let _ = SendMessageW(edit_hwnd, WM_SETFONT, WPARAM(font.0 as usize), LPARAM(1));
        let _ = SetForegroundWindow(host_hwnd);
        let _ = SetFocus(edit_hwnd);
        let _ = SendMessageW(edit_hwnd, EM_SETSEL, WPARAM(0), LPARAM(-1));

        let mut msg = MSG::default();
        while !INLINE_STATE.with(|c| c.borrow().as_ref().is_none_or(|s| s.done)) {
            if !GetMessageW(&mut msg, HWND::default(), 0, 0).as_bool() {
                break;
            }
            if msg.message == WM_KEYDOWN {
                if msg.wParam.0 == 0x0D {
                    INLINE_STATE.with(|c| {
                        if let Some(s) = c.borrow_mut().as_mut() {
                            s.accepted = true;
                            s.done = true;
                        }
                    });
                    continue;
                } else if msg.wParam.0 == 0x1B {
                    INLINE_STATE.with(|c| {
                        if let Some(s) = c.borrow_mut().as_mut() {
                            s.accepted = false;
                            s.done = true;
                        }
                    });
                    continue;
                }
            }
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }

        let accepted = INLINE_STATE.with(|c| c.borrow().as_ref().is_some_and(|s| s.accepted));
        let result = if accepted {
            let mut buf = [0u16; 512];
            let len = GetWindowTextW(edit_hwnd, &mut buf);
            if len > 0 {
                Some(String::from_utf16_lossy(&buf[..len as usize]))
            } else {
                None
            }
        } else {
            None
        };

        let _ = DestroyWindow(host_hwnd);
        let _ = DeleteObject(font);
        let _ = DeleteObject(bg_brush);
        INLINE_STATE.with(|cell| *cell.borrow_mut() = None);

        result
    }
}

unsafe extern "system" fn inline_host_wnd_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            let hdc = BeginPaint(hwnd, &mut ps);
            if !hdc.is_invalid() {
                let mut rc = RECT::default();
                let _ = GetClientRect(hwnd, &mut rc);
                INLINE_STATE.with(|cell| {
                    if let Some(st) = cell.borrow().as_ref() {
                        let pen = CreatePen(PS_SOLID, 1, COLORREF(st.accent));
                        let op = SelectObject(hdc, pen);
                        let ob = SelectObject(hdc, st.bg_brush);
                        let _ = Rectangle(hdc, 0, 0, rc.right, rc.bottom);
                        SelectObject(hdc, ob);
                        SelectObject(hdc, op);
                        let _ = DeleteObject(pen);

                        // Matching 2px top accent bar so it blends seamlessly into the active tab
                        let acc_rc = RECT {
                            left: 1,
                            top: 0,
                            right: rc.right - 1,
                            bottom: 2,
                        };
                        let ab = CreateSolidBrush(COLORREF(st.accent));
                        FillRect(hdc, &acc_rc, ab);
                        let _ = DeleteObject(ab);
                    }
                });
            }
            let _ = EndPaint(hwnd, &ps);
            LRESULT(0)
        }
        WM_CTLCOLOREDIT => {
            let hdc = windows::Win32::Graphics::Gdi::HDC(wparam.0 as *mut _);
            let brush = INLINE_STATE.with(|cell| {
                cell.borrow().as_ref().map(|st| {
                    SetTextColor(hdc, COLORREF(st.fg_color));
                    SetBkColor(hdc, COLORREF(st.bg_color));
                    st.bg_brush
                })
            });
            if let Some(b) = brush {
                LRESULT(b.0 as isize)
            } else {
                DefWindowProcW(hwnd, msg, wparam, lparam)
            }
        }
        WM_ACTIVATE => {
            if (wparam.0 & 0xFFFF) as u32 == WA_INACTIVE {
                INLINE_STATE.with(|cell| {
                    if let Some(st) = cell.borrow_mut().as_mut() {
                        // Ignore focus jitter during the first 180ms after opening on LMB click
                        if st.created_at.elapsed() >= Duration::from_millis(180) {
                            st.accepted = false;
                            st.done = true;
                        }
                    }
                });
            }
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}
