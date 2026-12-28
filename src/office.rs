use std::ffi::c_void;
use std::mem::size_of;
use windows::Win32::Foundation::{BOOL, HWND, LPARAM, RECT, WPARAM};
use windows::Win32::Graphics::Dwm::{DwmGetWindowAttribute, DWMWA_EXTENDED_FRAME_BOUNDS};
use windows::Win32::Graphics::Gdi::{
    GetMonitorInfoW, MonitorFromPoint, MonitorFromWindow, MONITORINFO, MONITOR_DEFAULTTONEAREST,
};
use windows::Win32::UI::HiDpi::GetDpiForWindow;
use windows::Win32::UI::Input::KeyboardAndMouse::{
    SendInput, INPUT, INPUT_0, INPUT_KEYBOARD, KEYBDINPUT, KEYEVENTF_KEYUP, VIRTUAL_KEY,
    VK_CONTROL,
};
use windows::Win32::UI::WindowsAndMessaging::{
    EnumWindows, GetClassNameW, GetWindow, GetWindowLongW, GetWindowPlacement, GetWindowRect,
    GetWindowTextW, IsIconic, IsWindow, IsWindowVisible, IsZoomed, PostMessageW,
    SetForegroundWindow, SetWindowPlacement, SetWindowPos, ShowWindow, GWL_EXSTYLE, GWL_STYLE,
    GW_HWNDPREV, GW_OWNER, HWND_BOTTOM, HWND_TOP, SC_CLOSE, SWP_NOACTIVATE, SWP_NOMOVE,
    SWP_NOSIZE, SWP_NOZORDER, SWP_SHOWWINDOW, SW_RESTORE, SW_SHOW, SW_SHOWNORMAL,
    WINDOWPLACEMENT, WM_SYSCOMMAND, WS_CAPTION, WS_EX_TOOLWINDOW,
};

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum OfficeApp {
    Word,
    Excel,
    PowerPoint,
}

impl OfficeApp {
    pub fn from_class_name(class_name: &str) -> Option<Self> {
        match class_name {
            "OpusApp" => Some(OfficeApp::Word),
            "XLMAIN" => Some(OfficeApp::Excel),
            "PPTFrameClass" => Some(OfficeApp::PowerPoint),
            _ => None,
        }
    }

    pub fn display_name(self) -> &'static str {
        match self {
            OfficeApp::Word => "Word",
            OfficeApp::Excel => "Excel",
            OfficeApp::PowerPoint => "PowerPoint",
        }
    }

    /// Accent color in Win32 COLORREF (0x00BBGGRR)
    pub fn accent_colorref(self) -> u32 {
        match self {
            // Word Blue #185ABD -> BGR 0x00BD5A18
            OfficeApp::Word => 0x00BD5A18,
            // Excel Green #107C41 -> BGR 0x00417C10
            OfficeApp::Excel => 0x00417C10,
            // PowerPoint Orange-Red #C43E1C -> BGR 0x001C3EC4
            OfficeApp::PowerPoint => 0x001C3EC4,
        }
    }
}

pub fn get_class_name(hwnd: HWND) -> String {
    let mut buf = [0u16; 128];
    let len = unsafe { GetClassNameW(hwnd, &mut buf) };
    if len <= 0 {
        return String::new();
    }
    String::from_utf16_lossy(&buf[..len as usize])
}

pub fn detect_office_app(hwnd: HWND) -> Option<OfficeApp> {
    if hwnd.is_invalid() {
        return None;
    }
    let class_name = get_class_name(hwnd);
    OfficeApp::from_class_name(&class_name)
}

/// Checks whether a top-level HWND is a genuine user-facing Office document window.
/// When `require_visible` is true, hidden background/COM helper windows are ignored.
pub fn is_valid_office_window(hwnd: HWND, require_visible: bool) -> Option<OfficeApp> {
    unsafe {
        if hwnd.is_invalid() || !IsWindow(hwnd).as_bool() {
            return None;
        }
        if require_visible && !IsWindowVisible(hwnd).as_bool() {
            return None;
        }
        // Ignore owned/child/tool windows
        if let Ok(owner) = GetWindow(hwnd, GW_OWNER) {
            if !owner.is_invalid() {
                return None;
            }
        }
        let ex_style = GetWindowLongW(hwnd, GWL_EXSTYLE) as u32;
        if (ex_style & WS_EX_TOOLWINDOW.0) != 0 {
            return None;
        }
        let style = GetWindowLongW(hwnd, GWL_STYLE) as u32;
        if (style & WS_CAPTION.0) == 0 {
            return None;
        }
        let app = detect_office_app(hwnd)?;

        // Ignore 0x0 hidden helper windows when visible
        if require_visible && !IsIconic(hwnd).as_bool() {
            let mut r = RECT::default();
            if GetWindowRect(hwnd, &mut r).is_ok() {
                if (r.right - r.left) < 100 || (r.bottom - r.top) < 80 {
                    return None;
                }
            }
        }
        Some(app)
    }
}

pub fn get_clean_title(hwnd: HWND, app: OfficeApp) -> String {
    let mut buf = [0u16; 512];
    let len = unsafe { GetWindowTextW(hwnd, &mut buf) };
    let raw = if len > 0 {
        String::from_utf16_lossy(&buf[..len as usize])
    } else {
        String::new()
    };

    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return format!("{} (Untitled)", app.display_name());
    }

    // Strip standard Microsoft Office suffixes so tabs stay compact
    let suffixes: &[&str] = match app {
        OfficeApp::Word => &[
            " - Word",
            " - Microsoft Word",
            " - Word (Product Activation Failed)",
        ],
        OfficeApp::Excel => &[
            " - Excel",
            " - Microsoft Excel",
            " - Excel (Product Activation Failed)",
        ],
        OfficeApp::PowerPoint => &[
            " - PowerPoint",
            " - Microsoft PowerPoint",
            " - PowerPoint (Product Activation Failed)",
        ],
    };

    for s in suffixes {
        if let Some(stripped) = trimmed.strip_suffix(s) {
            let clean = stripped.trim();
            if !clean.is_empty() {
                return clean.to_string();
            }
        }
    }

    trimmed.to_string()
}

/// Returns the visible window bounds (excluding invisible DWM drop-shadow borders).
/// Guards against stale off-screen DWM bounds immediately after moving a window back on-screen.
pub fn get_visible_rect(hwnd: HWND) -> Option<RECT> {
    let mut rect = RECT::default();
    let hr = unsafe {
        DwmGetWindowAttribute(
            hwnd,
            DWMWA_EXTENDED_FRAME_BOUNDS,
            &mut rect as *mut RECT as *mut c_void,
            size_of::<RECT>() as u32,
        )
    };
    if hr.is_ok()
        && rect.right > rect.left
        && rect.bottom > rect.top
        && rect.left > -10000
        && rect.top > -10000
    {
        return Some(rect);
    }
    if unsafe { GetWindowRect(hwnd, &mut rect) }.is_ok()
        && rect.right > rect.left
        && rect.bottom > rect.top
    {
        return Some(rect);
    }
    None
}

pub fn get_monitor_work_area(hwnd: HWND) -> RECT {
    unsafe {
        let hmon = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
        let mut mi = MONITORINFO {
            cbSize: size_of::<MONITORINFO>() as u32,
            ..Default::default()
        };
        if GetMonitorInfoW(hmon, &mut mi).as_bool() {
            mi.rcWork
        } else {
            RECT {
                left: 0,
                top: 0,
                right: 1920,
                bottom: 1080,
            }
        }
    }
}

pub fn get_window_dpi(hwnd: HWND) -> u32 {
    let dpi = unsafe { GetDpiForWindow(hwnd) };
    if dpi == 0 {
        96
    } else {
        dpi
    }
}

pub fn is_window_alive(hwnd: HWND) -> bool {
    !hwnd.is_invalid() && unsafe { IsWindow(hwnd).as_bool() }
}

pub fn is_window_visible(hwnd: HWND) -> bool {
    !hwnd.is_invalid() && unsafe { IsWindowVisible(hwnd).as_bool() }
}

pub fn is_window_minimized(hwnd: HWND) -> bool {
    !hwnd.is_invalid() && unsafe { IsIconic(hwnd).as_bool() }
}

pub fn is_window_maximized(hwnd: HWND) -> bool {
    !hwnd.is_invalid() && unsafe { IsZoomed(hwnd).as_bool() }
}

pub const OFF_SCREEN_POS: i32 = -32000;

pub fn is_window_offscreen(hwnd: HWND) -> bool {
    let mut r = RECT::default();
    if unsafe { GetWindowRect(hwnd, &mut r) }.is_ok() {
        r.left <= -10000 || r.top <= -10000
    } else {
        false
    }
}

pub fn get_outer_rect(hwnd: HWND) -> Option<RECT> {
    let mut r = RECT::default();
    if unsafe { GetWindowRect(hwnd, &mut r) }.is_ok() && r.right > r.left && r.bottom > r.top {
        Some(r)
    } else {
        None
    }
}

pub fn get_monitor_work_area_for_point(pt: windows::Win32::Foundation::POINT) -> RECT {
    unsafe {
        let hmon = MonitorFromPoint(pt, MONITOR_DEFAULTTONEAREST);
        let mut mi = MONITORINFO {
            cbSize: size_of::<MONITORINFO>() as u32,
            ..Default::default()
        };
        if GetMonitorInfoW(hmon, &mut mi).as_bool() {
            mi.rcWork
        } else {
            RECT {
                left: 0,
                top: 0,
                right: 1920,
                bottom: 1080,
            }
        }
    }
}

/// Fits a window cleanly below the tab bar on its current monitor.
pub fn fit_window_below_bar(hwnd: HWND, _bar_height: i32) {
    if !is_window_alive(hwnd) {
        return;
    }
    let work = get_monitor_work_area(hwnd);
    fit_window_below_bar_on_work_area(hwnd, work);
}

/// Moves `hwnd` onto the monitor defined by `work` and fits it pixel-flush below the tab bar,
/// handling cross-monitor DPI transitions cleanly!
pub fn fit_window_below_bar_on_work_area(hwnd: HWND, work: RECT) {
    if !is_window_alive(hwnd) {
        return;
    }
    unsafe {
        if IsZoomed(hwnd).as_bool() {
            let _ = ShowWindow(hwnd, SW_RESTORE);
        }

        // Step 1: Move onto the target monitor first so Windows applies that monitor's DPI
        let init_dpi = get_window_dpi(hwnd);
        let init_bh = ((30 * init_dpi) / 96).max(24) as i32;
        let _ = SetWindowPos(
            hwnd,
            HWND::default(),
            work.left + 16,
            work.top + init_bh,
            0,
            0,
            SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE,
        );

        // Step 2: Re-query actual DPI & DWM border insets on the destination monitor
        let dpi = get_window_dpi(hwnd);
        let bar_height = ((30 * dpi) / 96).max(24) as i32;
        let max_pad = ((16 * dpi) / 96).max(16) as i32;
        let mut win_rect = RECT::default();
        let (pad_l, pad_t, pad_r, pad_b) = if GetWindowRect(hwnd, &mut win_rect).is_ok() {
            if let Some(vis) = get_visible_rect(hwnd) {
                (
                    (vis.left - win_rect.left).clamp(0, max_pad),
                    (vis.top - win_rect.top).clamp(0, max_pad),
                    (win_rect.right - vis.right).clamp(0, max_pad),
                    (win_rect.bottom - vis.bottom).clamp(0, max_pad),
                )
            } else {
                (0, 0, 0, 0)
            }
        } else {
            (0, 0, 0, 0)
        };

        let target_vis_top = work.top + bar_height;
        let x = work.left - pad_l;
        let y = target_vis_top - pad_t;
        let w = (work.right - work.left) + pad_l + pad_r;
        let h = (work.bottom - target_vis_top).max(200) + pad_t + pad_b;

        let _ = SetWindowPos(
            hwnd,
            HWND::default(),
            x,
            y,
            w,
            h,
            SWP_NOZORDER | SWP_NOACTIVATE,
        );
    }
}

/// Applies an exact outer `RECT` to `target` (used when switching tabs or restoring a closed tab's successor).
pub fn apply_outer_rect(target: HWND, rect: RECT) {
    if !is_window_alive(target) || rect.right <= rect.left || rect.bottom <= rect.top {
        return;
    }
    unsafe {
        if IsZoomed(target).as_bool() || IsIconic(target).as_bool() {
            let _ = ShowWindow(target, SW_RESTORE);
        }
        let _ = SetWindowPos(
            target,
            HWND::default(),
            rect.left,
            rect.top,
            rect.right - rect.left,
            rect.bottom - rect.top,
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
        );
    }
}

/// Copies the window position/size from `source` to `target` before showing `target`.
pub fn sync_window_placement(source: HWND, target: HWND) {
    if source == target || !is_window_alive(source) || !is_window_alive(target) {
        return;
    }
    if let Some(r) = get_outer_rect(source) {
        if r.left > -10000 && r.top > -10000 {
            apply_outer_rect(target, r);
            return;
        }
    }
    unsafe {
        let mut src_wp = WINDOWPLACEMENT {
            length: size_of::<WINDOWPLACEMENT>() as u32,
            ..Default::default()
        };
        if GetWindowPlacement(source, &mut src_wp).is_ok() {
            src_wp.showCmd = SW_SHOWNORMAL.0 as u32;
            let _ = SetWindowPlacement(target, &src_wp);
        }
    }
}

pub fn show_and_activate(hwnd: HWND) {
    if !is_window_alive(hwnd) {
        return;
    }
    unsafe {
        if IsIconic(hwnd).as_bool() {
            let _ = ShowWindow(hwnd, SW_RESTORE);
        } else {
            let _ = ShowWindow(hwnd, SW_SHOW);
        }
        let _ = SetForegroundWindow(hwnd);
    }
}

/// Parks an inactive Office window off-screen WITHOUT calling SW_HIDE.
/// Keeping WS_VISIBLE true is essential for Excel so closing the active workbook
/// does NOT cause EXCEL.EXE to assume 0 visible workbooks remain and close everything!
pub fn park_window_offscreen(hwnd: HWND) {
    if !is_window_alive(hwnd) {
        return;
    }
    unsafe {
        if IsZoomed(hwnd).as_bool() {
            let _ = ShowWindow(hwnd, SW_RESTORE);
        }
        let _ = SetWindowPos(
            hwnd,
            HWND_BOTTOM,
            OFF_SCREEN_POS,
            OFF_SCREEN_POS,
            0,
            0,
            SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
}

pub fn restore_window_to_rect(hwnd: HWND, fallback_rect: Option<RECT>) {
    if !is_window_alive(hwnd) {
        return;
    }
    unsafe {
        if !IsWindowVisible(hwnd).as_bool() {
            let _ = ShowWindow(hwnd, SW_SHOW);
        }
    }
    if is_window_offscreen(hwnd) {
        let target = fallback_rect.unwrap_or(RECT {
            left: 100,
            top: 80,
            right: 1200,
            bottom: 800,
        });
        apply_outer_rect(hwnd, target);
    }
}

pub fn close_office_window(hwnd: HWND) {
    if !is_window_alive(hwnd) {
        return;
    }
    unsafe {
        if !IsWindowVisible(hwnd).as_bool() {
            let _ = ShowWindow(hwnd, SW_SHOW);
        }
        let _ = PostMessageW(hwnd, WM_SYSCOMMAND, WPARAM(SC_CLOSE as usize), LPARAM(0));
    }
}

/// Activates `hwnd` and sends `Ctrl+N` via `SendInput` to create a new blank Word/Excel/PowerPoint document.
pub fn send_ctrl_n(hwnd: HWND) {
    if !is_window_alive(hwnd) {
        return;
    }
    show_and_activate(hwnd);
    unsafe {
        let make_key = |vk: VIRTUAL_KEY, key_up: bool| INPUT {
            r#type: INPUT_KEYBOARD,
            Anonymous: INPUT_0 {
                ki: KEYBDINPUT {
                    wVk: vk,
                    dwFlags: if key_up {
                        KEYEVENTF_KEYUP
                    } else {
                        Default::default()
                    },
                    ..Default::default()
                },
            },
        };
        let vk_n = VIRTUAL_KEY(0x4E); // 'N'
        let inputs = [
            make_key(VK_CONTROL, false),
            make_key(vk_n, false),
            make_key(vk_n, true),
            make_key(VK_CONTROL, true),
        ];
        let _ = SendInput(&inputs, size_of::<INPUT>() as i32);
    }
}

/// Positions `bar_hwnd` immediately above `target_hwnd` in Z-order (without making it globally TOPMOST).
pub fn sync_bar_z_order(bar_hwnd: HWND, target_hwnd: HWND, ensure_visible: bool) {
    if !is_window_alive(bar_hwnd) || !is_window_alive(target_hwnd) {
        return;
    }
    unsafe {
        let mut flags = SWP_NOACTIVATE | SWP_NOMOVE | SWP_NOSIZE;
        if ensure_visible {
            flags |= SWP_SHOWWINDOW;
        }
        match GetWindow(target_hwnd, GW_HWNDPREV) {
            Ok(prev) if !prev.is_invalid() => {
                if prev == bar_hwnd {
                    // Already directly above target_hwnd
                    if ensure_visible && !IsWindowVisible(bar_hwnd).as_bool() {
                        let _ = SetWindowPos(bar_hwnd, HWND::default(), 0, 0, 0, 0, flags | SWP_NOZORDER);
                    }
                } else {
                    let _ = SetWindowPos(bar_hwnd, prev, 0, 0, 0, 0, flags);
                }
            }
            _ => {
                // target_hwnd is at the very top of non-topmost windows
                let _ = SetWindowPos(bar_hwnd, HWND_TOP, 0, 0, 0, 0, flags);
            }
        }
    }
}

/// Enumerates all currently visible top-level Office windows.
pub fn enumerate_visible_office_windows() -> Vec<(HWND, OfficeApp)> {
    let mut results: Vec<(HWND, OfficeApp)> = Vec::new();
    unsafe extern "system" fn enum_proc(hwnd: HWND, lparam: LPARAM) -> BOOL {
        let list = &mut *(lparam.0 as *mut Vec<(HWND, OfficeApp)>);
        if let Some(app) = is_valid_office_window(hwnd, true) {
            list.push((hwnd, app));
        }
        BOOL(1)
    }
    unsafe {
        let _ = EnumWindows(Some(enum_proc), LPARAM(&mut results as *mut _ as isize));
    }
    results
}
