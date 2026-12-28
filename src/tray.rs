use std::mem::size_of;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::Shell::{
    Shell_NotifyIconW, NIF_ICON, NIF_MESSAGE, NIF_TIP, NIM_ADD, NIM_DELETE, NOTIFYICONDATAW,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu, GetCursorPos,
    LoadIconW, LoadImageW, PostQuitMessage, RegisterClassW, SetForegroundWindow, TrackPopupMenu,
    HICON, IDI_APPLICATION, IMAGE_ICON, LR_DEFAULTSIZE, LR_SHARED, MF_GRAYED, MF_SEPARATOR,
    MF_STRING, TPM_BOTTOMALIGN, TPM_LEFTALIGN, TPM_NONOTIFY, TPM_RETURNCMD, WM_APP, WM_CLOSE,
    WM_DESTROY, WM_ENDSESSION, WM_LBUTTONUP, WM_RBUTTONUP, WM_TIMER, WNDCLASSW,
};

use crate::manager;

const TRAY_CLASS: PCWSTR = w!("OfficeTabRsTrayClass");
const WM_TRAY_ICON: u32 = WM_APP + 1;
const TRAY_UID: u32 = 1;

const CMD_RESTORE_ALL: u32 = 2003;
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

unsafe fn show_tray_menu(hwnd: HWND) {
    let Ok(menu) = CreatePopupMenu() else {
        return;
    };

    let counts = manager::with_manager(|mgr| mgr.tab_counts()).unwrap_or((0, 0, 0));

    let header: Vec<u16> = format!(
        "OfficeTab RS  —  Word: {} | Excel: {} | PPT: {}\0",
        counts.0, counts.1, counts.2
    )
    .encode_utf16()
    .collect();

    let _ = AppendMenuW(menu, MF_STRING | MF_GRAYED, 0, PCWSTR(header.as_ptr()));
    let _ = AppendMenuW(menu, MF_SEPARATOR, 0, None);
    let _ = AppendMenuW(
        menu,
        MF_STRING,
        CMD_RESTORE_ALL as usize,
        w!("Hiện lại tất cả cửa sổ Office"),
    );
    let _ = AppendMenuW(menu, MF_STRING, CMD_EXIT as usize, w!("Thoát"));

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
        CMD_RESTORE_ALL => {
            manager::with_manager(|mgr| {
                mgr.restore_all_office_windows();
            });
        }
        CMD_EXIT => {
            manager::restore_all_and_cleanup();
            PostQuitMessage(0);
        }
        _ => {}
    }
}
