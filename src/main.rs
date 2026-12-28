#![windows_subsystem = "windows"]

mod file_ops;
mod i18n;
mod manager;
mod office;
mod tab_bar;
mod tray;

use windows::core::w;
use windows::Win32::Foundation::{ERROR_ALREADY_EXISTS, GetLastError, HWND};
use windows::Win32::System::Threading::CreateMutexW;
use windows::Win32::UI::Accessibility::{SetWinEventHook, UnhookWinEvent, HWINEVENTHOOK};
use windows::Win32::UI::HiDpi::{
    SetProcessDpiAwarenessContext, DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
};
use windows::Win32::UI::WindowsAndMessaging::{
    DispatchMessageW, GetMessageW, KillTimer, SetTimer, TranslateMessage, EVENT_OBJECT_CREATE,
    EVENT_OBJECT_DESTROY, EVENT_OBJECT_LOCATIONCHANGE, EVENT_OBJECT_NAMECHANGE, EVENT_OBJECT_SHOW,
    EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_MINIMIZEEND, EVENT_SYSTEM_MINIMIZESTART,
    EVENT_SYSTEM_MOVESIZEEND, EVENT_SYSTEM_MOVESIZESTART, MSG, OBJID_WINDOW,
    WINEVENT_OUTOFCONTEXT, WINEVENT_SKIPOWNPROCESS,
};

use crate::office::is_valid_office_window;
use crate::tray::{TrayHost, SYNC_TIMER_ID};

fn main() {
    // 1. Per-Monitor DPI Awareness V2 for crisp, zero-lag multi-monitor scaling
    unsafe {
        let _ = SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
    }

    // 2. Single-instance guard
    let _mutex = unsafe {
        let m = CreateMutexW(None, true, w!("Global\\OfficeTabRsSingleInstanceMutex"));
        if GetLastError() == ERROR_ALREADY_EXISTS {
            return;
        }
        m.ok()
    };

    // 3. Safety net: always restore any hidden Office windows if a panic occurs
    let prev_hook = std::panic::take_hook();
    std::panic::set_hook(Box::new(move |info| {
        manager::restore_all_and_cleanup();
        prev_hook(info);
    }));

    // 4. Initialize System Tray & TabManager
    let Some(tray) = TrayHost::create() else {
        return;
    };
    manager::init_manager();

    // 5. Install lightweight out-of-context WinEvent hooks
    let hooks = install_hooks();

    // 6. Lightweight 1-second sanity timer (never polls during drags)
    unsafe {
        let _ = SetTimer(tray.hwnd(), SYNC_TIMER_ID, 1000, None);
    }

    // 7. Standard Win32 message loop
    unsafe {
        let mut msg = MSG::default();
        while GetMessageW(&mut msg, HWND::default(), 0, 0).as_bool() {
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
        let _ = KillTimer(tray.hwnd(), SYNC_TIMER_ID);
        for h in hooks {
            if !h.is_invalid() {
                let _ = UnhookWinEvent(h);
            }
        }
    }

    manager::restore_all_and_cleanup();
}

fn install_hooks() -> Vec<HWINEVENTHOOK> {
    let flags = WINEVENT_OUTOFCONTEXT | WINEVENT_SKIPOWNPROCESS;
    let ranges: &[(u32, u32)] = &[
        (EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_FOREGROUND),
        (EVENT_SYSTEM_MOVESIZESTART, EVENT_SYSTEM_MOVESIZEEND),
        (EVENT_SYSTEM_MINIMIZESTART, EVENT_SYSTEM_MINIMIZEEND),
        (EVENT_OBJECT_CREATE, EVENT_OBJECT_DESTROY),
        (EVENT_OBJECT_SHOW, EVENT_OBJECT_SHOW),
        (EVENT_OBJECT_LOCATIONCHANGE, EVENT_OBJECT_NAMECHANGE),
    ];

    let mut hooks = Vec::with_capacity(ranges.len());
    for &(min_ev, max_ev) in ranges {
        let h = unsafe { SetWinEventHook(min_ev, max_ev, None, Some(win_event_proc), 0, 0, flags) };
        if !h.is_invalid() {
            hooks.push(h);
        }
    }
    hooks
}

unsafe extern "system" fn win_event_proc(
    _hook: HWINEVENTHOOK,
    event: u32,
    hwnd: HWND,
    id_object: i32,
    id_child: i32,
    _event_thread: u32,
    _event_time: u32,
) {
    // Only care about top-level window events, ignoring child UI elements for maximum speed
    if id_object != OBJID_WINDOW.0 || id_child != 0 || hwnd.is_invalid() {
        return;
    }

    match event {
        EVENT_OBJECT_LOCATIONCHANGE => {
            manager::with_manager(|mgr| mgr.on_location_changed(hwnd));
        }
        EVENT_SYSTEM_MOVESIZESTART => {
            manager::with_manager(|mgr| mgr.on_move_size_start(hwnd));
        }
        EVENT_SYSTEM_MOVESIZEEND => {
            manager::with_manager(|mgr| mgr.on_move_size_end(hwnd));
        }
        EVENT_SYSTEM_FOREGROUND => {
            manager::with_manager(|mgr| mgr.on_foreground_changed(hwnd));
        }
        EVENT_SYSTEM_MINIMIZESTART => {
            manager::with_manager(|mgr| mgr.on_minimize_start(hwnd));
        }
        EVENT_SYSTEM_MINIMIZEEND => {
            manager::with_manager(|mgr| mgr.on_minimize_end(hwnd));
        }
        EVENT_OBJECT_SHOW | EVENT_OBJECT_CREATE => {
            if let Some(app) = is_valid_office_window(hwnd, true) {
                manager::with_manager(|mgr| mgr.on_window_discovered(hwnd, app));
            }
        }
        EVENT_OBJECT_DESTROY => {
            manager::with_manager(|mgr| mgr.on_window_destroyed(hwnd));
        }
        EVENT_OBJECT_NAMECHANGE => {
            manager::with_manager(|mgr| mgr.on_title_changed(hwnd));
        }
        _ => {}
    }
}
