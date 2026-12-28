use std::mem::size_of;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Registry::{
    RegCloseKey, RegDeleteValueW, RegGetValueW, RegOpenKeyExW, RegSetValueExW, HKEY,
    HKEY_CURRENT_USER, KEY_SET_VALUE, REG_SZ, RRF_RT_REG_SZ,
};
use windows::Win32::UI::Shell::{
    Shell_NotifyIconW, NIF_ICON, NIF_MESSAGE, NIF_TIP, NIM_ADD, NIM_DELETE, NOTIFYICONDATAW,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu, GetCursorPos,
    LoadIconW, LoadImageW, PostQuitMessage, RegisterClassW, SetForegroundWindow, TrackPopupMenu,
    HICON, IDI_APPLICATION, IMAGE_ICON, LR_DEFAULTSIZE, LR_SHARED, MF_CHECKED, MF_SEPARATOR,
    MF_STRING, MF_UNCHECKED, TPM_BOTTOMALIGN, TPM_LEFTALIGN, TPM_NONOTIFY, TPM_RETURNCMD, WM_APP,
    WM_CLOSE, WM_DESTROY, WM_ENDSESSION, WM_LBUTTONUP, WM_RBUTTONUP, WM_SETTINGCHANGE, WM_TIMER,
    WNDCLASSW,
};

use crate::{i18n, manager, tab_bar};

const TRAY_CLASS: PCWSTR = w!("OfficeTabRsTrayClass");
const RUN_SUBKEY: PCWSTR = w!("Software\\Microsoft\\Windows\\CurrentVersion\\Run");
const RUN_VALUE: PCWSTR = w!("OfficeTabRS");
const WM_TRAY_ICON: u32 = WM_APP + 1;
const TRAY_UID: u32 = 1;

const CMD_TOGGLE_AUTOSTART: u32 = 2001;
const CMD_TOGGLE_LANG: u32 = 2002;
const CMD_EXIT: u32 = 2004;

pub const SYNC_TIMER_ID: usize = 100;

pub struct TrayHost {
    hwnd: HWND,
}

impl TrayHost {
    pub fn create() -> Option<Self> {
        unsafe {
            let hinstance = GetModuleHandleW(None).unwrap_or_default();
            let wc = WNDCLASSW {
                lpfnWndProc: Some(tray_wnd_proc),
                hInstance: hinstance.into(),
                lpszClassName: TRAY_CLASS,
                ..Default::default()
            };
            let _ = RegisterClassW(&wc);

            let hwnd = CreateWindowExW(
                Default::default(),
                TRAY_CLASS,
                w!("OfficeTab RS"),
                Default::default(),
                0,
                0,
                0,
                0,
                None,
                None,
                hinstance,
                None,
            )
            .ok()?;

            let icon = LoadImageW(
                hinstance,
                PCWSTR(1 as *const u16),
                IMAGE_ICON,
                0,
                0,
                LR_DEFAULTSIZE | LR_SHARED,
            )
            .map(|h| HICON(h.0))
            .unwrap_or_else(|_| LoadIconW(None, IDI_APPLICATION).unwrap_or_default());
            let mut nid = NOTIFYICONDATAW {
                cbSize: size_of::<NOTIFYICONDATAW>() as u32,
                hWnd: hwnd,
                uID: TRAY_UID,
                uFlags: NIF_ICON | NIF_MESSAGE | NIF_TIP,
                uCallbackMessage: WM_TRAY_ICON,
                hIcon: icon,
                ..Default::default()
            };
            let tip = "OfficeTab RS (Word / Excel / PowerPoint)";
            for (dst, src) in nid.szTip.iter_mut().zip(tip.encode_utf16()) {
                *dst = src;
            }
            let _ = Shell_NotifyIconW(NIM_ADD, &nid);

            Some(Self { hwnd })
        }
    }

    pub fn hwnd(&self) -> HWND {
        self.hwnd
    }

    pub fn remove_icon(&self) {
        if self.hwnd.is_invalid() {
            return;
        }
        unsafe {
            let nid = NOTIFYICONDATAW {
                cbSize: size_of::<NOTIFYICONDATAW>() as u32,
                hWnd: self.hwnd,
                uID: TRAY_UID,
                ..Default::default()
            };
            let _ = Shell_NotifyIconW(NIM_DELETE, &nid);
        }
    }
}

impl Drop for TrayHost {
    fn drop(&mut self) {
        self.remove_icon();
    }
}

unsafe extern "system" fn tray_wnd_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_TRAY_ICON => {
            let event = (lparam.0 & 0xFFFF) as u32;
            if event == WM_RBUTTONUP || event == WM_LBUTTONUP {
                show_tray_menu(hwnd);
            }
            LRESULT(0)
        }
        WM_SETTINGCHANGE => {
            tab_bar::refresh_theme_cache();
            manager::with_manager(|mgr| {
                for g in &mgr.groups {
                    g.tab_bar.repaint();
                }
            });
            LRESULT(0)
        }
        WM_TIMER => {
            if wparam.0 == SYNC_TIMER_ID {
                manager::with_manager(|mgr| mgr.periodic_sync());
            }
            LRESULT(0)
        }
        WM_CLOSE | WM_ENDSESSION => {
            manager::restore_all_and_cleanup();
            PostQuitMessage(0);
            LRESULT(0)
        }
        WM_DESTROY => {
            manager::restore_all_and_cleanup();
            PostQuitMessage(0);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

fn is_autostart_enabled() -> bool {
    unsafe {
        let mut size: u32 = 0;
        RegGetValueW(
            HKEY_CURRENT_USER,
            RUN_SUBKEY,
            RUN_VALUE,
            RRF_RT_REG_SZ,
            None,
            None,
            Some(&mut size),
        )
        .is_ok()
            && size > 2
    }
}

fn set_autostart(enable: bool) {
    unsafe {
        let mut hkey = HKEY::default();
        if RegOpenKeyExW(HKEY_CURRENT_USER, RUN_SUBKEY, 0, KEY_SET_VALUE, &mut hkey).is_err() {
            return;
        }
        if enable {
            if let Ok(exe) = std::env::current_exe() {
                let cmd = format!("\"{}\"", exe.display());
                let wide: Vec<u16> = cmd.encode_utf16().chain(std::iter::once(0)).collect();
                let bytes = std::slice::from_raw_parts(
                    wide.as_ptr() as *const u8,
                    wide.len() * size_of::<u16>(),
                );
                let _ = RegSetValueExW(hkey, RUN_VALUE, 0, REG_SZ, Some(bytes));
            }
        } else {
            let _ = RegDeleteValueW(hkey, RUN_VALUE);
        }
        let _ = RegCloseKey(hkey);
    }
}

unsafe fn show_tray_menu(hwnd: HWND) {
    let Ok(menu) = CreatePopupMenu() else {
        return;
    };

    let s = i18n::tr();
    let auto_on = is_autostart_enabled();
    let auto_flags = MF_STRING | if auto_on { MF_CHECKED } else { MF_UNCHECKED };
    let _ = AppendMenuW(
        menu,
        auto_flags,
        CMD_TOGGLE_AUTOSTART as usize,
        s.tray_autostart,
    );
    let _ = AppendMenuW(
        menu,
        MF_STRING,
        CMD_TOGGLE_LANG as usize,
        s.tray_switch_lang,
    );
    let _ = AppendMenuW(menu, MF_SEPARATOR, 0, None);
    let _ = AppendMenuW(menu, MF_STRING, CMD_EXIT as usize, s.tray_exit);

    let mut pt = POINT::default();
    let _ = GetCursorPos(&mut pt);
    let _ = SetForegroundWindow(hwnd);

    let cmd = TrackPopupMenu(
        menu,
        TPM_LEFTALIGN | TPM_BOTTOMALIGN | TPM_RETURNCMD | TPM_NONOTIFY,
        pt.x,
        pt.y,
        0,
        hwnd,
        None,
    );
    let _ = DestroyMenu(menu);

    match cmd.0 as u32 {
        CMD_TOGGLE_AUTOSTART => {
            set_autostart(!auto_on);
        }
        CMD_TOGGLE_LANG => {
            i18n::toggle();
        }
        CMD_EXIT => {
            manager::restore_all_and_cleanup();
            PostQuitMessage(0);
        }
        _ => {}
    }
}
