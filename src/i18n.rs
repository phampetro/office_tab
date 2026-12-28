use std::cell::Cell;
use std::mem::size_of;
use windows::core::{w, PCWSTR};
use windows::Win32::System::Registry::{
    RegCloseKey, RegCreateKeyExW, RegGetValueW, RegSetValueExW, HKEY, HKEY_CURRENT_USER,
    KEY_SET_VALUE, REG_OPTION_NON_VOLATILE, REG_SZ, RRF_RT_REG_SZ,
};

const APP_REG_SUBKEY: PCWSTR = w!("Software\\OfficeTabRS");
const LANG_REG_VALUE: PCWSTR = w!("Language");

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Lang {
    Vi,
    En,
}

thread_local! {
    static CURRENT_LANG: Cell<Option<Lang>> = const { Cell::new(None) };
}

fn load_lang_from_registry() -> Lang {
    unsafe {
        let mut buf = [0u16; 16];
        let mut size = (buf.len() * size_of::<u16>()) as u32;
        if RegGetValueW(
            HKEY_CURRENT_USER,
            APP_REG_SUBKEY,
            LANG_REG_VALUE,
            RRF_RT_REG_SZ,
            None,
            Some(buf.as_mut_ptr() as *mut _),
            Some(&mut size),
        )
        .is_ok()
        {
            let len = (size as usize / 2).saturating_sub(1).min(buf.len());
            let s = String::from_utf16_lossy(&buf[..len]);
            if s.eq_ignore_ascii_case("en") {
                return Lang::En;
            }
        }
    }
    Lang::Vi
}

fn save_lang_to_registry(lang: Lang) {
    unsafe {
        let mut hkey = HKEY::default();
        if RegCreateKeyExW(
            HKEY_CURRENT_USER,
            APP_REG_SUBKEY,
            0,
            None,
            REG_OPTION_NON_VOLATILE,
            KEY_SET_VALUE,
            None,
            &mut hkey,
            None,
        )
        .is_err()
        {
            return;
        }
        let val = match lang {
            Lang::Vi => "vi",
            Lang::En => "en",
        };
        let wide: Vec<u16> = val.encode_utf16().chain(std::iter::once(0)).collect();
        let bytes = std::slice::from_raw_parts(
            wide.as_ptr() as *const u8,
            wide.len() * size_of::<u16>(),
        );
        let _ = RegSetValueExW(hkey, LANG_REG_VALUE, 0, REG_SZ, Some(bytes));
        let _ = RegCloseKey(hkey);
    }
}

pub fn current() -> Lang {
    CURRENT_LANG.with(|c| {
        if let Some(l) = c.get() {
            l
        } else {
            let loaded = load_lang_from_registry();
            c.set(Some(loaded));
            loaded
        }
    })
}

pub fn toggle() -> Lang {
    let next = match current() {
        Lang::Vi => Lang::En,
        Lang::En => Lang::Vi,
    };
    CURRENT_LANG.with(|c| c.set(Some(next)));
    save_lang_to_registry(next);
    next
}

pub struct Strings {
    pub tip_open_folder: &'static str,
    pub tip_rename: &'static str,
    pub tip_close_tab: &'static str,
    pub tip_new_tab: &'static str,
    pub tip_close_menu: &'static str,
    pub menu_close_current: PCWSTR,
    pub menu_close_others: PCWSTR,
    pub close_confirm_title: PCWSTR,
    pub warn_not_saved_folder: &'static str,
    pub warn_not_saved_rename: &'static str,
    pub warn_invalid_chars: &'static str,
    pub tray_autostart: PCWSTR,
    pub tray_switch_lang: PCWSTR,
    pub tray_exit: PCWSTR,
}

const VI: Strings = Strings {
    tip_open_folder: "Mở thư mục chứa file",
    tip_rename: "Đổi tên file",
    tip_close_tab: "Đóng tab",
    tip_new_tab: "Tạo tab mới (Ctrl+N)",
    tip_close_menu: "Tùy chọn đóng tab",
    menu_close_current: w!("Đóng tab hiện tại"),
    menu_close_others: w!("Đóng tất cả tab khác"),
    close_confirm_title: w!("OfficeTab RS — Xác nhận đóng"),
    warn_not_saved_folder: "File này chưa được lưu trên máy nên chưa có thư mục chứa.",
    warn_not_saved_rename: "Không tìm thấy đường dẫn file trên máy.\nVui lòng lưu (Save) file này trước khi đổi tên.",
    warn_invalid_chars: "Tên file không được chứa ký tự đặc biệt: \\ / : * ? \" < > |",
    tray_autostart: w!("Khởi động cùng Windows"),
    tray_switch_lang: w!("Ngôn ngữ: Tiếng Việt  (Đổi → EN)"),
    tray_exit: w!("Thoát"),
};

const EN: Strings = Strings {
    tip_open_folder: "Open containing folder",
    tip_rename: "Rename file",
    tip_close_tab: "Close tab",
    tip_new_tab: "New tab (Ctrl+N)",
    tip_close_menu: "Tab close options",
    menu_close_current: w!("Close current tab"),
    menu_close_others: w!("Close other tabs"),
    close_confirm_title: w!("OfficeTab RS — Confirm Close"),
    warn_not_saved_folder: "This file has not been saved locally yet.",
    warn_not_saved_rename: "Could not locate this file on disk.\nPlease save the file before renaming.",
    warn_invalid_chars: "File name cannot contain special characters: \\ / : * ? \" < > |",
    tray_autostart: w!("Start with Windows"),
    tray_switch_lang: w!("Language: English  (Switch → VI)"),
    tray_exit: w!("Exit"),
};

pub fn tr() -> &'static Strings {
    match current() {
        Lang::Vi => &VI,
        Lang::En => &EN,
    }
}

pub fn fmt_close_confirm(count: usize, active_title: &str) -> String {
    match current() {
        Lang::Vi => format!(
            "Cửa sổ này đang mở {} tab.\n\n• Chọn [Yes] để đóng TẤT CẢ {} tab\n• Chọn [No] để chỉ đóng tab hiện tại (\"{}\")\n• Chọn [Cancel] để hủy",
            count, count, active_title
        ),
        Lang::En => format!(
            "This window has {} open tabs.\n\n• Click [Yes] to close ALL {} tabs\n• Click [No] to close ONLY the current tab (\"{}\")\n• Click [Cancel] to cancel",
            count, count, active_title
        ),
    }
}

pub fn fmt_file_exists(name: &str) -> String {
    match current() {
        Lang::Vi => format!("File \"{}\" đã tồn tại trong thư mục này.", name),
        Lang::En => format!("File \"{}\" already exists in this folder.", name),
    }
}

pub fn fmt_file_locked(err: &str) -> String {
    match current() {
        Lang::Vi => format!("Không thể đổi tên file (file đang bị khóa):\n{}", err),
        Lang::En => format!("Could not rename file (file is locked):\n{}", err),
    }
}
