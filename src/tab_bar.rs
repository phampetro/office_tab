use std::cell::{Cell, RefCell};
use std::collections::HashMap;
use std::mem::size_of;
use std::sync::Once;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, LRESULT, POINT, RECT, SIZE, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, BitBlt, ClientToScreen, CreateCompatibleBitmap, CreateCompatibleDC, CreateFontW,
    CreatePen, CreateSolidBrush, DeleteDC, DeleteObject, DrawTextW, EndPaint, FillRect,
    GetStockObject, GetTextExtentPoint32W, InvalidateRect, LineTo, MoveToEx, Rectangle, RoundRect,
    ScreenToClient, SelectObject, SetBkMode, SetTextColor, CLEARTYPE_QUALITY, CLIP_DEFAULT_PRECIS,
    DEFAULT_CHARSET, DEFAULT_PITCH, DT_LEFT, DT_SINGLELINE, DT_VCENTER, FF_SWISS, FW_NORMAL,
    FW_SEMIBOLD, HDC, HFONT, NULL_BRUSH, OUT_DEFAULT_PRECIS, PAINTSTRUCT, PS_SOLID, SRCCOPY,
    TRANSPARENT,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Registry::{RegGetValueW, HKEY_CURRENT_USER, RRF_RT_REG_DWORD};
use windows::Win32::UI::Input::KeyboardAndMouse::{
    ReleaseCapture, SetCapture, TrackMouseEvent, TME_LEAVE, TRACKMOUSEEVENT,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu, DestroyWindow,
    GetClientRect, GetCursorPos, GetWindowLongPtrW, KillTimer, LoadCursorW, MessageBoxW,
    RegisterClassW, SetLayeredWindowAttributes, SetTimer, SetWindowLongPtrW, SetWindowPos,
    ShowWindow, TrackPopupMenu, CS_DBLCLKS, CS_HREDRAW, CS_VREDRAW, GWLP_USERDATA, HWND_TOPMOST,
    IDC_ARROW, IDNO, IDYES, LWA_ALPHA, MB_DEFBUTTON2, MB_ICONQUESTION, MB_YESNOCANCEL, MF_STRING,
    SWP_NOACTIVATE, SWP_NOSIZE, SWP_NOZORDER, SWP_SHOWWINDOW, SW_HIDE, TPM_LEFTALIGN,
    TPM_NONOTIFY, TPM_RETURNCMD, TPM_TOPALIGN, WM_CAPTURECHANGED, WM_ERASEBKGND, WM_LBUTTONDBLCLK,
    WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MBUTTONUP, WM_MOUSEMOVE, WM_PAINT, WM_TIMER, WNDCLASSW,
    WS_EX_LAYERED, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_EX_TOPMOST, WS_EX_TRANSPARENT, WS_POPUP,
};

use crate::file_ops;
use crate::manager::{self, TabItem};
use crate::office::OfficeApp;

const TAB_BAR_CLASS: PCWSTR = w!("OfficeTabRsBarClass");
const GHOST_CLASS: PCWSTR = w!("OfficeTabRsGhostClass");
const TOOLTIP_CLASS: PCWSTR = w!("OfficeTabRsTooltipClass");
const WM_MOUSELEAVE: u32 = 0x02A3;
const TOOLTIP_TIMER_ID: usize = 501;
const CMD_CLOSE_CURRENT: u32 = 1101;
const CMD_CLOSE_OTHERS: u32 = 1102;

static REGISTER_ONCE: Once = Once::new();

#[derive(Clone, Copy, PartialEq, Eq)]
enum HitTarget {
    None,
    Tab(usize),
    FolderBtn(usize),
    RenameBtn(usize),
    CloseBtn(usize),
    NewTabBtn,
    BarMenuBtn,
    WinMinimize,
    WinMaximize,
    WinClose,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum DragOutcome {
    None,
    /// Reorder within the same tab bar at `slot` (0..=tabs.len())
    ReorderSameBar(usize),
    /// Move into another tab bar `(dst_gid, dst_hwnd, slot)`
    MergeOtherBar(usize, HWND, usize),
    /// Detach into a brand-new standalone window at cursor
    DetachNewWindow,
}

struct TabVisual {
    title: String,
    rect: RECT,
    folder_rect: RECT,
    rename_rect: RECT,
    close_rect: RECT,
}

struct TabBarRenderState {
    app: OfficeApp,
    dpi: u32,
    last_w: i32,
    last_h: i32,
    is_maximized: bool,
    tabs: Vec<TabVisual>,
    active_index: usize,
    hover: HitTarget,
    tracking_leave: bool,
    // Whole-window drag (ONLY when clicking empty tab-bar space!)
    dragging_window: bool,
    drag_last_screen: POINT,
    // Single-tab drag (ONLY when clicking a tab!)
    dragging_tab_idx: Option<usize>,
    tab_drag_start_screen: POINT,
    tab_drag_active: bool,
    drag_outcome: DragOutcome,
    /// Drop insertion slot indicator drawn on THIS tab bar (from self-reorder or incoming merge)
    drop_indicator_slot: Option<usize>,
    drop_highlight_border: bool,
    // New tab (+) button & caption buttons on right edge
    new_tab_rect: RECT,
    bar_menu_rect: RECT,
    min_rect: RECT,
    max_rect: RECT,
    win_close_rect: RECT,
}

impl TabBarRenderState {
    fn new(app: OfficeApp) -> Self {
        Self {
            app,
            dpi: 96,
            last_w: 0,
            last_h: 0,
            is_maximized: false,
            tabs: Vec::new(),
            active_index: 0,
            hover: HitTarget::None,
            tracking_leave: false,
            dragging_window: false,
            drag_last_screen: POINT::default(),
            dragging_tab_idx: None,
            tab_drag_start_screen: POINT::default(),
            tab_drag_active: false,
            drag_outcome: DragOutcome::None,
            drop_indicator_slot: None,
            drop_highlight_border: false,
            new_tab_rect: RECT::default(),
            bar_menu_rect: RECT::default(),
            min_rect: RECT::default(),
            max_rect: RECT::default(),
            win_close_rect: RECT::default(),
        }
    }

    fn scale(&self, px: i32) -> i32 {
        ((px as i64 * self.dpi as i64) / 96).max(1) as i32
    }

    fn compute_layout(&mut self, width: i32, height: i32) {
        if width <= 0 || height <= 0 {
            return;
        }
        let cap_btn_w = self.scale(42);
        let menu_btn_w = self.scale(34);
        let close_left = (width - cap_btn_w).max(0);
        let max_left = (close_left - cap_btn_w).max(0);
        let min_left = (max_left - cap_btn_w).max(0);
        let bar_menu_left = (min_left - menu_btn_w).max(0);

        self.bar_menu_rect = RECT {
            left: bar_menu_left,
            top: 0,
            right: min_left,
            bottom: height,
        };
        self.min_rect = RECT {
            left: min_left,
            top: 0,
            right: max_left,
            bottom: height,
        };
        self.max_rect = RECT {
            left: max_left,
            top: 0,
            right: close_left,
            bottom: height,
        };
        self.win_close_rect = RECT {
            left: close_left,
            top: 0,
            right: width,
            bottom: height,
        };

        let count = self.tabs.len();
        if count == 0 {
            self.new_tab_rect = RECT::default();
            return;
        }

        let pad_x = self.scale(4);
        let new_btn_sz = self.scale(24);
        let new_btn_gap = self.scale(4);
        let right_limit =
            (bar_menu_left - self.scale(8) - new_btn_sz - new_btn_gap).max(pad_x + 40);
        let gap = self.scale(2);
        let top_pad = self.scale(3);
        let max_tab_w = self.scale(260);
        let min_tab_w = self.scale(80);

        let avail_w = (right_limit - pad_x - gap * (count as i32 - 1)).max(min_tab_w);
        let tab_w = (avail_w / count as i32).clamp(min_tab_w, max_tab_w);
        let btn_sz = self.scale(17);
        let btn_gap = self.scale(2);
        let close_right_pad = self.scale(5);

        let active_idx = self.active_index;
        let min_active_icons_w = self.scale(110);
        let mut x = pad_x;
        for (i, t) in self.tabs.iter_mut().enumerate() {
            let right = (x + tab_w).min(right_limit);
            t.rect = RECT {
                left: x,
                top: top_pad,
                right,
                bottom: height,
            };
            let cy = (t.rect.top + t.rect.bottom) / 2;
            t.close_rect = RECT {
                left: right - close_right_pad - btn_sz,
                top: cy - btn_sz / 2,
                right: right - close_right_pad,
                bottom: cy + btn_sz / 2,
            };
            if i == active_idx && (right - x) >= min_active_icons_w {
                t.rename_rect = RECT {
                    left: t.close_rect.left - btn_gap - btn_sz,
                    top: cy - btn_sz / 2,
                    right: t.close_rect.left - btn_gap,
                    bottom: cy + btn_sz / 2,
                };
                t.folder_rect = RECT {
                    left: t.rename_rect.left - btn_gap - btn_sz,
                    top: cy - btn_sz / 2,
                    right: t.rename_rect.left - btn_gap,
                    bottom: cy + btn_sz / 2,
                };
            } else {
                t.rename_rect = RECT::default();
                t.folder_rect = RECT::default();
            }
            x = right + gap;
        }

        // Place the `+` New Tab button immediately after the last tab
        let n_left = x + new_btn_gap - gap;
        let n_cy = (top_pad + height) / 2;
        self.new_tab_rect = RECT {
            left: n_left,
            top: n_cy - new_btn_sz / 2,
            right: (n_left + new_btn_sz).min(bar_menu_left - self.scale(4)),
            bottom: n_cy + new_btn_sz / 2,
        };
    }

    fn hit_test(&self, x: i32, y: i32) -> HitTarget {
        if pt_in_rect(x, y, self.win_close_rect) {
            return HitTarget::WinClose;
        }
        if pt_in_rect(x, y, self.max_rect) {
            return HitTarget::WinMaximize;
        }
        if pt_in_rect(x, y, self.min_rect) {
            return HitTarget::WinMinimize;
        }
        if pt_in_rect(x, y, self.bar_menu_rect) {
            return HitTarget::BarMenuBtn;
        }
        if pt_in_rect(x, y, self.new_tab_rect) {
            return HitTarget::NewTabBtn;
        }
        for (i, t) in self.tabs.iter().enumerate() {
            if pt_in_rect(x, y, t.close_rect) {
                return HitTarget::CloseBtn(i);
            }
            if pt_in_rect(x, y, t.rename_rect) {
                return HitTarget::RenameBtn(i);
            }
            if pt_in_rect(x, y, t.folder_rect) {
                return HitTarget::FolderBtn(i);
            }
            if pt_in_rect(x, y, t.rect) {
                return HitTarget::Tab(i);
            }
        }
        HitTarget::None
    }

    fn tooltip_for(&self, target: HitTarget) -> Option<String> {
        match target {
            HitTarget::Tab(idx) => self.tabs.get(idx).map(|t| t.title.clone()),
            HitTarget::FolderBtn(_) => Some("Mở thư mục chứa file".to_string()),
            HitTarget::RenameBtn(_) => Some("Đổi tên file".to_string()),
            HitTarget::CloseBtn(_) => Some("Đóng tab".to_string()),
            HitTarget::NewTabBtn => Some("Tạo tab mới (Ctrl+N)".to_string()),
            HitTarget::BarMenuBtn => Some("Tùy chọn đóng tab".to_string()),
            _ => None,
        }
    }

    fn insertion_slot_at_x(&self, x: i32) -> usize {
        for (i, t) in self.tabs.iter().enumerate() {
            let mid = (t.rect.left + t.rect.right) / 2;
            if x < mid {
                return i;
            }
        }
        self.tabs.len()
    }

    fn slot_indicator_x(&self, slot: usize) -> i32 {
        if self.tabs.is_empty() {
            return self.scale(6);
        }
        if slot == 0 {
            self.tabs[0].rect.left
        } else if slot >= self.tabs.len() {
            self.tabs[self.tabs.len() - 1].rect.right + self.scale(1)
        } else {
            (self.tabs[slot - 1].rect.right + self.tabs[slot].rect.left) / 2
        }
    }
}

struct GhostPreview {
    hwnd: HWND,
    title: String,
    accent: u32,
    dpi: u32,
}

impl GhostPreview {
    fn new() -> Self {
        Self {
            hwnd: HWND::default(),
            title: String::new(),
            accent: 0,
            dpi: 96,
        }
    }

    fn ensure_created(&mut self) {
        if !self.hwnd.is_invalid() {
            return;
        }
        register_tab_bar_class();
        unsafe {
            let hinstance = GetModuleHandleW(None).unwrap_or_default();
            let hwnd = CreateWindowExW(
                WS_EX_LAYERED
                    | WS_EX_TRANSPARENT
                    | WS_EX_TOPMOST
                    | WS_EX_TOOLWINDOW
                    | WS_EX_NOACTIVATE,
                GHOST_CLASS,
                w!("OfficeTabGhost"),
                WS_POPUP,
                0,
                0,
                180,
                32,
                None,
                None,
                hinstance,
                None,
            )
            .unwrap_or_default();
            if !hwnd.is_invalid() {
                let _ = SetLayeredWindowAttributes(hwnd, COLORREF(0), 220, LWA_ALPHA);
                self.hwnd = hwnd;
            }
        }
    }

    fn show_at(&mut self, pt: POINT, title: String, accent: u32, dpi: u32) {
        self.ensure_created();
        if self.hwnd.is_invalid() {
            return;
        }
        let need_repaint = self.title != title || self.accent != accent || self.dpi != dpi;
        self.title = title;
        self.accent = accent;
        self.dpi = dpi.max(96);

        let w = ((210 * self.dpi) / 96) as i32;
        let h = ((30 * self.dpi) / 96) as i32;
        unsafe {
            let _ = SetWindowPos(
                self.hwnd,
                HWND_TOPMOST,
                pt.x + 12,
                pt.y + 14,
                w,
                h,
                SWP_NOACTIVATE | SWP_SHOWWINDOW,
            );
            if need_repaint {
                let _ = InvalidateRect(self.hwnd, None, false);
            }
        }
    }

    fn hide(&mut self) {
        if !self.hwnd.is_invalid() {
            unsafe {
                let _ = ShowWindow(self.hwnd, SW_HIDE);
            }
        }
    }
}

struct TooltipPopup {
    hwnd: HWND,
    text: String,
    dpi: u32,
}

impl TooltipPopup {
    fn new() -> Self {
        Self {
            hwnd: HWND::default(),
            text: String::new(),
            dpi: 96,
        }
    }

    fn ensure_created(&mut self) {
        if !self.hwnd.is_invalid() {
            return;
        }
        register_tab_bar_class();
        unsafe {
            let hinstance = GetModuleHandleW(None).unwrap_or_default();
            let hwnd = CreateWindowExW(
                WS_EX_TRANSPARENT | WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE,
                TOOLTIP_CLASS,
                w!("OfficeTabTooltip"),
                WS_POPUP,
                0,
                0,
                100,
                24,
                None,
                None,
                hinstance,
                None,
            )
            .unwrap_or_default();
            self.hwnd = hwnd;
        }
    }

    fn show_at(&mut self, pt: POINT, text: String, dpi: u32) {
        self.ensure_created();
        if self.hwnd.is_invalid() || text.is_empty() {
            return;
        }
        self.text = text;
        self.dpi = dpi.max(96);

        let scale = |px: i32| ((px as i64 * self.dpi as i64) / 96).max(1) as i32;
        let (text_w, text_h) = unsafe {
            let dc = CreateCompatibleDC(HDC::default());
            let (font_reg, _) = get_cached_fonts(self.dpi);
            let old = SelectObject(dc, font_reg);
            let wide: Vec<u16> = self.text.encode_utf16().collect();
            let mut sz = SIZE::default();
            let _ = GetTextExtentPoint32W(dc, &wide, &mut sz);
            SelectObject(dc, old);
            let _ = DeleteDC(dc);
            (sz.cx, sz.cy)
        };

        let w = (text_w + scale(16)).clamp(scale(40), scale(520));
        let h = (text_h + scale(10)).max(scale(24));
        unsafe {
            let _ = SetWindowPos(
                self.hwnd,
                HWND_TOPMOST,
                pt.x + scale(10),
                pt.y + scale(18),
                w,
                h,
                SWP_NOACTIVATE | SWP_SHOWWINDOW,
            );
            let _ = InvalidateRect(self.hwnd, None, false);
        }
    }

    fn hide(&mut self) {
        if !self.hwnd.is_invalid() {
            unsafe {
                let _ = ShowWindow(self.hwnd, SW_HIDE);
            }
        }
    }
}

thread_local! {
    static BAR_STATES: RefCell<HashMap<usize, TabBarRenderState>> = RefCell::new(HashMap::new());
    static GHOST: RefCell<GhostPreview> = RefCell::new(GhostPreview::new());
    static TOOLTIP: RefCell<TooltipPopup> = RefCell::new(TooltipPopup::new());
    static FONT_CACHE: RefCell<HashMap<u32, (HFONT, HFONT)>> = RefCell::new(HashMap::new());
    static DARK_MODE_CACHE: Cell<Option<bool>> = const { Cell::new(None) };
}

pub fn refresh_theme_cache() {
    DARK_MODE_CACHE.with(|c| c.set(Some(query_dark_mode_registry())));
}

fn hide_tooltip() {
    TOOLTIP.with(|t| t.borrow_mut().hide());
}

fn get_cached_fonts(dpi: u32) -> (HFONT, HFONT) {
    let key = dpi.max(96);
    FONT_CACHE.with(|cache| {
        let mut map = cache.borrow_mut();
        if let Some(&pair) = map.get(&key) {
            return pair;
        }
        let font_h = -(((13i64 * key as i64) / 96).max(1) as i32);
        let pair = unsafe {
            let regular = CreateFontW(
                font_h,
                0,
                0,
                0,
                FW_NORMAL.0 as i32,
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
            let bold = CreateFontW(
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
            (regular, bold)
        };
        map.insert(key, pair);
        pair
    })
}

/// Truncates `text` with `...` in the MIDDLE so users can read both the start and the trailing
/// version/date characters when a filename is wider than `max_px`.
unsafe fn middle_ellipsize(hdc: HDC, text: &str, max_px: i32) -> Vec<u16> {
    let wide: Vec<u16> = text.encode_utf16().collect();
    if max_px <= 0 || wide.is_empty() {
        return wide;
    }
    let mut sz = SIZE::default();
    if GetTextExtentPoint32W(hdc, &wide, &mut sz).as_bool() && sz.cx <= max_px {
        return wide;
    }

    let chars: Vec<char> = text.chars().collect();
    if chars.len() <= 5 {
        return wide;
    }

    let dots: [u16; 3] = ['.' as u16, '.' as u16, '.' as u16];
    let mut best: Vec<u16> = dots.to_vec();

    // Binary search on total kept characters `k` (split ~60% prefix, ~40% suffix)
    let mut lo = 2usize;
    let mut hi = chars.len() - 1;
    while lo <= hi {
        let mid = (lo + hi) / 2;
        let head = ((mid * 3) / 5).max(1);
        let tail = (mid - head).max(1);
        if head + tail >= chars.len() {
            break;
        }
        let mut cand: Vec<u16> = Vec::with_capacity(mid + 4);
        for &ch in &chars[..head] {
            let mut b = [0u16; 2];
            cand.extend_from_slice(ch.encode_utf16(&mut b));
        }
        cand.extend_from_slice(&dots);
        for &ch in &chars[chars.len() - tail..] {
            let mut b = [0u16; 2];
            cand.extend_from_slice(ch.encode_utf16(&mut b));
        }

        let mut csz = SIZE::default();
        if GetTextExtentPoint32W(hdc, &cand, &mut csz).as_bool() && csz.cx <= max_px {
            best = cand;
            lo = mid + 1;
        } else if mid == 0 {
            break;
        } else {
            hi = mid - 1;
        }
    }
    best
}

fn clear_all_drop_indicators() {
    let mut cleared_gids: Vec<usize> = Vec::new();
    BAR_STATES.with(|map| {
        for (&gid, st) in map.borrow_mut().iter_mut() {
            if st.drop_indicator_slot.is_some() || st.drop_highlight_border {
                st.drop_indicator_slot = None;
                st.drop_highlight_border = false;
                cleared_gids.push(gid);
            }
        }
    });
    if cleared_gids.is_empty() {
        return;
    }
    let mut to_repaint: Vec<HWND> = Vec::new();
    manager::with_manager(|mgr| {
        for g in &mgr.groups {
            if cleared_gids.contains(&g.id) {
                let h = g.tab_bar.hwnd();
                if !h.is_invalid() {
                    to_repaint.push(h);
                }
            }
        }
    });
    for h in to_repaint {
        unsafe {
            let _ = InvalidateRect(h, None, false);
        }
    }
}

pub struct TabBarWindow {
    group_id: usize,
    app: OfficeApp,
    hwnd: HWND,
}

impl TabBarWindow {
    pub fn new(group_id: usize, app: OfficeApp) -> Self {
        BAR_STATES.with(|map| {
            map.borrow_mut()
                .insert(group_id, TabBarRenderState::new(app));
        });
        Self {
            group_id,
            app,
            hwnd: HWND::default(),
        }
    }

    pub fn hwnd(&self) -> HWND {
        self.hwnd
    }

    pub fn ensure_created(&mut self) {
        if !self.hwnd.is_invalid() {
            return;
        }
        register_tab_bar_class();
        unsafe {
            let hinstance = GetModuleHandleW(None).unwrap_or_default();
            let hwnd = CreateWindowExW(
                WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE,
                TAB_BAR_CLASS,
                w!("OfficeTabBar"),
                WS_POPUP,
                0,
                0,
                200,
                30,
                None,
                None,
                hinstance,
                None,
            )
            .unwrap_or_default();
            if !hwnd.is_invalid() {
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, self.group_id as isize);
                self.hwnd = hwnd;
            }
        }
    }

    pub fn set_dpi(&self, dpi: u32) {
        BAR_STATES.with(|map| {
            if let Some(st) = map.borrow_mut().get_mut(&self.group_id) {
                st.dpi = dpi.max(96);
            }
        });
    }

    pub fn sync_tabs(&self, items: &[TabItem], active_index: usize, is_maximized: bool) {
        BAR_STATES.with(|map| {
            if let Some(st) = map.borrow_mut().get_mut(&self.group_id) {
                let unchanged = st.active_index == active_index
                    && st.is_maximized == is_maximized
                    && st.tabs.len() == items.len()
                    && st
                        .tabs
                        .iter()
                        .zip(items.iter())
                        .all(|(v, it)| v.title == it.title);
                if unchanged {
                    return;
                }
                st.app = self.app;
                st.is_maximized = is_maximized;
                st.tabs.clear();
                for item in items {
                    st.tabs.push(TabVisual {
                        title: item.title.clone(),
                        rect: RECT::default(),
                        folder_rect: RECT::default(),
                        rename_rect: RECT::default(),
                        close_rect: RECT::default(),
                    });
                }
                st.active_index = active_index;
                let (w, h) = (st.last_w, st.last_h);
                if w > 0 && h > 0 {
                    st.compute_layout(w, h);
                }
            }
        });
    }

    pub fn move_to(&self, rect: RECT, show: bool) {
        if self.hwnd.is_invalid() {
            return;
        }
        let w = (rect.right - rect.left).max(1);
        let h = (rect.bottom - rect.top).max(1);
        BAR_STATES.with(|map| {
            if let Some(st) = map.borrow_mut().get_mut(&self.group_id) {
                st.last_w = w;
                st.last_h = h;
                st.compute_layout(w, h);
            }
        });
        let mut flags = SWP_NOACTIVATE | SWP_NOZORDER;
        if show {
            flags |= SWP_SHOWWINDOW;
        }
        unsafe {
            let _ = SetWindowPos(
                self.hwnd,
                HWND::default(),
                rect.left,
                rect.top,
                w,
                h,
                flags,
            );
        }
    }

    pub fn move_pos_only(&self, x: i32, y: i32) {
        if self.hwnd.is_invalid() {
            return;
        }
        unsafe {
            let _ = SetWindowPos(
                self.hwnd,
                HWND::default(),
                x,
                y,
                0,
                0,
                SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE,
            );
        }
    }

    pub fn hide(&self) {
        if self.hwnd.is_invalid() {
            return;
        }
        hide_tooltip();
        unsafe {
            let _ = ShowWindow(self.hwnd, SW_HIDE);
        }
    }

    pub fn repaint(&self) {
        if self.hwnd.is_invalid() {
            return;
        }
        unsafe {
            let _ = InvalidateRect(self.hwnd, None, false);
        }
    }

    pub fn destroy(&mut self) {
        hide_tooltip();
        if !self.hwnd.is_invalid() {
            unsafe {
                let _ = DestroyWindow(self.hwnd);
            }
            self.hwnd = HWND::default();
        }
        BAR_STATES.with(|map| {
            map.borrow_mut().remove(&self.group_id);
        });
    }
}

fn register_tab_bar_class() {
    REGISTER_ONCE.call_once(|| unsafe {
        let hinstance = GetModuleHandleW(None).unwrap_or_default();
        let wc = WNDCLASSW {
            style: CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS,
            lpfnWndProc: Some(tab_bar_wnd_proc),
            hInstance: hinstance.into(),
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            lpszClassName: TAB_BAR_CLASS,
            ..Default::default()
        };
        let _ = RegisterClassW(&wc);

        let gwc = WNDCLASSW {
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(ghost_wnd_proc),
            hInstance: hinstance.into(),
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            lpszClassName: GHOST_CLASS,
            ..Default::default()
        };
        let _ = RegisterClassW(&gwc);

        let twc = WNDCLASSW {
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(tooltip_wnd_proc),
            hInstance: hinstance.into(),
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            lpszClassName: TOOLTIP_CLASS,
            ..Default::default()
        };
        let _ = RegisterClassW(&twc);
    });
}

fn group_id_from_hwnd(hwnd: HWND) -> Option<usize> {
    let id = unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) };
    if id > 0 {
        Some(id as usize)
    } else {
        None
    }
}

fn query_dark_mode_registry() -> bool {
    unsafe {
        let mut val: u32 = 1;
        let mut size = size_of::<u32>() as u32;
        let status = RegGetValueW(
            HKEY_CURRENT_USER,
            w!("Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize"),
            w!("AppsUseLightTheme"),
            RRF_RT_REG_DWORD,
            None,
            Some(&mut val as *mut u32 as *mut _),
            Some(&mut size),
        );
        if status.is_ok() {
            val == 0
        } else {
            false
        }
    }
}

fn is_dark_mode() -> bool {
    DARK_MODE_CACHE.with(|c| {
        if let Some(v) = c.get() {
            v
        } else {
            let v = query_dark_mode_registry();
            c.set(Some(v));
            v
        }
    })
}

struct Palette {
    bar_bg: u32,
    bar_border: u32,
    tab_active_bg: u32,
    tab_hover_bg: u32,
    tab_inactive_bg: u32,
    text_active: u32,
    text_inactive: u32,
    close_hover_bg: u32,
    close_hover_fg: u32,
    cap_hover_bg: u32,
    accent: u32,
}

fn palette_for(app: OfficeApp, dark: bool) -> Palette {
    if dark {
        Palette {
            bar_bg: 0x001F1F1F,
            bar_border: 0x003A3A3A,
            tab_active_bg: 0x00333333,
            tab_hover_bg: 0x002B2B2B,
            tab_inactive_bg: 0x00242424,
            text_active: 0x00F3F3F3,
            text_inactive: 0x00B8B8B8,
            close_hover_bg: 0x002311E8,
            close_hover_fg: 0x00FFFFFF,
            cap_hover_bg: 0x00444444,
            accent: app.accent_colorref(),
        }
    } else {
        Palette {
            bar_bg: 0x00EBE7E3,
            bar_border: 0x00D4CFC9,
            tab_active_bg: 0x00FFFFFF,
            tab_hover_bg: 0x00DFDBD6,
            tab_inactive_bg: 0x00E5E1DC,
            text_active: 0x001A1A1A,
            text_inactive: 0x004D4D4D,
            close_hover_bg: 0x002311E8,
            close_hover_fg: 0x00FFFFFF,
            cap_hover_bg: 0x00DFDBD6,
            accent: app.accent_colorref(),
        }
    }
}

fn pt_in_rect(x: i32, y: i32, r: RECT) -> bool {
    x >= r.left && x < r.right && y >= r.top && y < r.bottom
}

fn unpack_xy(lparam: LPARAM) -> (i32, i32) {
    let x = (lparam.0 & 0xFFFF) as i16 as i32;
    let y = ((lparam.0 >> 16) & 0xFFFF) as i16 as i32;
    (x, y)
}

unsafe extern "system" fn tooltip_wnd_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_ERASEBKGND => LRESULT(1),
        WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            let hdc = BeginPaint(hwnd, &mut ps);
            if !hdc.is_invalid() {
                let mut rc = RECT::default();
                let _ = GetClientRect(hwnd, &mut rc);
                let w = (rc.right - rc.left).max(1);
                let h = (rc.bottom - rc.top).max(1);

                let dark = is_dark_mode();
                let bg = if dark { 0x002B2B2B } else { 0x00FFFFFF };
                let border = if dark { 0x00555555 } else { 0x00BDBDBD };
                let fg = if dark { 0x00F3F3F3 } else { 0x001A1A1A };

                TOOLTIP.with(|t| {
                    let t = t.borrow();
                    let scale = |px: i32| ((px as i64 * t.dpi as i64) / 96).max(1) as i32;

                    let brush = CreateSolidBrush(COLORREF(bg));
                    let pen = CreatePen(PS_SOLID, 1, COLORREF(border));
                    let ob = SelectObject(hdc, brush);
                    let op = SelectObject(hdc, pen);
                    let _ = Rectangle(hdc, 0, 0, w, h);
                    SelectObject(hdc, ob);
                    SelectObject(hdc, op);
                    let _ = DeleteObject(brush);
                    let _ = DeleteObject(pen);

                    let (font_reg, _) = get_cached_fonts(t.dpi);
                    let of = SelectObject(hdc, font_reg);
                    SetBkMode(hdc, TRANSPARENT);
                    SetTextColor(hdc, COLORREF(fg));
                    let mut trc = RECT {
                        left: scale(8),
                        top: 0,
                        right: w - scale(8),
                        bottom: h,
                    };
                    let mut wide = middle_ellipsize(hdc, &t.text, trc.right - trc.left);
                    let _ = DrawTextW(
                        hdc,
                        &mut wide,
                        &mut trc,
                        DT_LEFT | DT_VCENTER | DT_SINGLELINE,
                    );
                    SelectObject(hdc, of);
                });
            }
            let _ = EndPaint(hwnd, &ps);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe extern "system" fn ghost_wnd_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_ERASEBKGND => LRESULT(1),
        WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            let hdc = BeginPaint(hwnd, &mut ps);
            if !hdc.is_invalid() {
                let mut rc = RECT::default();
                let _ = GetClientRect(hwnd, &mut rc);
                let w = (rc.right - rc.left).max(1);
                let h = (rc.bottom - rc.top).max(1);

                let dark = is_dark_mode();
                let bg = if dark { 0x002C2C2C } else { 0x00FFFFFF };
                let fg = if dark { 0x00F5F5F5 } else { 0x001A1A1A };

                GHOST.with(|g| {
                    let g = g.borrow();
                    let scale = |px: i32| ((px as i64 * g.dpi as i64) / 96).max(1) as i32;

                    let brush = CreateSolidBrush(COLORREF(bg));
                    let pen = CreatePen(PS_SOLID, scale(2), COLORREF(g.accent));
                    let ob = SelectObject(hdc, brush);
                    let op = SelectObject(hdc, pen);
                    let _ = Rectangle(hdc, 0, 0, w, h);
                    SelectObject(hdc, ob);
                    SelectObject(hdc, op);
                    let _ = DeleteObject(brush);
                    let _ = DeleteObject(pen);

                    let acc_rc = RECT {
                        left: 0,
                        top: 0,
                        right: w,
                        bottom: scale(3),
                    };
                    let ab = CreateSolidBrush(COLORREF(g.accent));
                    FillRect(hdc, &acc_rc, ab);
                    let _ = DeleteObject(ab);

                    let (_, font_bold) = get_cached_fonts(g.dpi);
                    let of = SelectObject(hdc, font_bold);
                    SetBkMode(hdc, TRANSPARENT);
                    SetTextColor(hdc, COLORREF(fg));
                    let mut trc = RECT {
                        left: scale(10),
                        top: scale(2),
                        right: w - scale(8),
                        bottom: h,
                    };
                    let mut wide = middle_ellipsize(hdc, &g.title, trc.right - trc.left);
                    let _ = DrawTextW(
                        hdc,
                        &mut wide,
                        &mut trc,
                        DT_LEFT | DT_VCENTER | DT_SINGLELINE,
                    );
                    SelectObject(hdc, of);
                });
            }
            let _ = EndPaint(hwnd, &ps);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe extern "system" fn tab_bar_wnd_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_ERASEBKGND => LRESULT(1),
        WM_PAINT => {
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                paint_tab_bar(hwnd, gid);
            }
            LRESULT(0)
        }
        WM_TIMER => {
            if wparam.0 == TOOLTIP_TIMER_ID {
                let _ = KillTimer(hwnd, TOOLTIP_TIMER_ID);
                if let Some(gid) = group_id_from_hwnd(hwnd) {
                    let tip = BAR_STATES.with(|map| {
                        let borrow = map.borrow();
                        let st = borrow.get(&gid)?;
                        if st.dragging_window || st.tab_drag_active {
                            return None;
                        }
                        st.tooltip_for(st.hover).map(|text| (text, st.dpi))
                    });
                    if let Some((text, dpi)) = tip {
                        let mut pt = POINT::default();
                        if GetCursorPos(&mut pt).is_ok() {
                            TOOLTIP.with(|t| t.borrow_mut().show_at(pt, text, dpi));
                        }
                    }
                }
            }
            LRESULT(0)
        }
        WM_MOUSEMOVE => {
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                let (x, y) = unpack_xy(lparam);
                let mut drag_delta: Option<(i32, i32, POINT)> = None;
                let mut active_tab_drag: Option<(usize, String, u32, u32, usize, i32, i32, POINT)> =
                    None;
                let mut hover_changed: Option<HitTarget> = None;

                BAR_STATES.with(|map| {
                    let mut borrow = map.borrow_mut();
                    let Some(st) = borrow.get_mut(&gid) else {
                        return;
                    };

                    if st.dragging_window {
                        let mut pt = POINT::default();
                        if GetCursorPos(&mut pt).is_ok() {
                            let dx = pt.x - st.drag_last_screen.x;
                            let dy = pt.y - st.drag_last_screen.y;
                            if dx != 0 || dy != 0 {
                                st.drag_last_screen = pt;
                                drag_delta = Some((dx, dy, pt));
                            }
                        }
                        return;
                    }

                    if let Some(cur_idx) = st.dragging_tab_idx {
                        let mut pt = POINT::default();
                        if GetCursorPos(&mut pt).is_ok() {
                            if !st.tab_drag_active {
                                let dx = (pt.x - st.tab_drag_start_screen.x).abs();
                                let dy = (pt.y - st.tab_drag_start_screen.y).abs();
                                if dx > 6 || dy > 6 {
                                    st.tab_drag_active = true;
                                }
                            }
                            if st.tab_drag_active {
                                let title = st
                                    .tabs
                                    .get(cur_idx)
                                    .map(|t| t.title.clone())
                                    .unwrap_or_default();
                                active_tab_drag = Some((
                                    cur_idx,
                                    title,
                                    st.app.accent_colorref(),
                                    st.dpi,
                                    st.tabs.len(),
                                    st.last_h,
                                    st.scale(26),
                                    pt,
                                ));
                            }
                        }
                        return;
                    }

                    if !st.tracking_leave {
                        let mut tme = TRACKMOUSEEVENT {
                            cbSize: size_of::<TRACKMOUSEEVENT>() as u32,
                            dwFlags: TME_LEAVE,
                            hwndTrack: hwnd,
                            dwHoverTime: 0,
                        };
                        let _ = TrackMouseEvent(&mut tme);
                        st.tracking_leave = true;
                    }

                    let new_hover = st.hit_test(x, y);
                    if new_hover != st.hover {
                        st.hover = new_hover;
                        hover_changed = Some(new_hover);
                    }
                });

                if let Some((_idx, title, accent, dpi, tab_count, bar_h, tear_thresh, pt)) =
                    active_tab_drag
                {
                    hide_tooltip();
                    let _ = KillTimer(hwnd, TOOLTIP_TIMER_ID);

                    let mut cli = pt;
                    let _ = ScreenToClient(hwnd, &mut cli);

                    let other_target =
                        manager::with_manager(|mgr| mgr.find_merge_target_bar(gid, pt)).flatten();

                    let (new_outcome, ghost_label) = if let Some((dst_gid, dst_hwnd)) = other_target
                    {
                        let mut dst_cli = pt;
                        let _ = ScreenToClient(dst_hwnd, &mut dst_cli);
                        let slot = BAR_STATES.with(|map| {
                            map.borrow()
                                .get(&dst_gid)
                                .map(|dst_st| dst_st.insertion_slot_at_x(dst_cli.x))
                                .unwrap_or(0)
                        });
                        (
                            DragOutcome::MergeOtherBar(dst_gid, dst_hwnd, slot),
                            format!("+ {}", title),
                        )
                    } else if cli.y >= -tear_thresh && cli.y <= bar_h + tear_thresh {
                        let slot = BAR_STATES.with(|map| {
                            map.borrow()
                                .get(&gid)
                                .map(|st| st.insertion_slot_at_x(cli.x))
                                .unwrap_or(0)
                        });
                        (DragOutcome::ReorderSameBar(slot), title)
                    } else if tab_count >= 2 {
                        (DragOutcome::DetachNewWindow, format!("↗ {}", title))
                    } else {
                        (DragOutcome::None, title)
                    };

                    let mut repaint_hwnds: Vec<HWND> = Vec::new();
                    BAR_STATES.with(|map| {
                        let mut borrow = map.borrow_mut();
                        let prev_outcome = borrow
                            .get(&gid)
                            .map(|st| st.drag_outcome)
                            .unwrap_or(DragOutcome::None);

                        if prev_outcome != new_outcome {
                            if let DragOutcome::MergeOtherBar(old_dst, old_h, _) = prev_outcome {
                                if let Some(ost) = borrow.get_mut(&old_dst) {
                                    ost.drop_indicator_slot = None;
                                    ost.drop_highlight_border = false;
                                }
                                repaint_hwnds.push(old_h);
                            }

                            if let Some(st) = borrow.get_mut(&gid) {
                                st.drag_outcome = new_outcome;
                                match new_outcome {
                                    DragOutcome::ReorderSameBar(slot) => {
                                        st.drop_indicator_slot = Some(slot);
                                        st.drop_highlight_border = false;
                                    }
                                    _ => {
                                        st.drop_indicator_slot = None;
                                        st.drop_highlight_border = false;
                                    }
                                }
                            }
                            repaint_hwnds.push(hwnd);

                            if let DragOutcome::MergeOtherBar(dst_gid, dst_h, slot) = new_outcome {
                                if let Some(dst_st) = borrow.get_mut(&dst_gid) {
                                    dst_st.drop_indicator_slot = Some(slot);
                                    dst_st.drop_highlight_border = true;
                                }
                                repaint_hwnds.push(dst_h);
                            }
                        }
                    });

                    for rh in repaint_hwnds {
                        if !rh.is_invalid() {
                            let _ = InvalidateRect(rh, None, false);
                        }
                    }

                    GHOST.with(|g| {
                        g.borrow_mut().show_at(pt, ghost_label, accent, dpi);
                    });
                } else if let Some((dx, dy, pt)) = drag_delta {
                    hide_tooltip();
                    manager::with_manager(|mgr| mgr.drag_active_window_by(gid, dx, dy, pt));
                } else if let Some(new_hover) = hover_changed {
                    hide_tooltip();
                    let _ = KillTimer(hwnd, TOOLTIP_TIMER_ID);
                    if new_hover != HitTarget::None {
                        let _ = SetTimer(hwnd, TOOLTIP_TIMER_ID, 350, None);
                    }
                    let _ = InvalidateRect(hwnd, None, false);
                }
            }
            LRESULT(0)
        }
        WM_MOUSELEAVE => {
            let _ = KillTimer(hwnd, TOOLTIP_TIMER_ID);
            hide_tooltip();
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                BAR_STATES.with(|map| {
                    if let Some(st) = map.borrow_mut().get_mut(&gid) {
                        st.tracking_leave = false;
                        if st.hover != HitTarget::None {
                            st.hover = HitTarget::None;
                            let _ = InvalidateRect(hwnd, None, false);
                        }
                    }
                });
            }
            LRESULT(0)
        }
        WM_LBUTTONDBLCLK => {
            hide_tooltip();
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                let (x, y) = unpack_xy(lparam);
                let hit = BAR_STATES.with(|map| {
                    map.borrow()
                        .get(&gid)
                        .map(|st| st.hit_test(x, y))
                        .unwrap_or(HitTarget::None)
                });
                if hit == HitTarget::None {
                    manager::with_manager(|mgr| mgr.toggle_maximize_group(gid));
                }
            }
            LRESULT(0)
        }
        WM_LBUTTONDOWN => {
            let _ = KillTimer(hwnd, TOOLTIP_TIMER_ID);
            hide_tooltip();
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                let (x, y) = unpack_xy(lparam);
                let hit = BAR_STATES.with(|map| {
                    let mut borrow = map.borrow_mut();
                    let Some(st) = borrow.get_mut(&gid) else {
                        return HitTarget::None;
                    };
                    let hit = st.hit_test(x, y);
                    match hit {
                        HitTarget::None => {
                            let mut pt = POINT::default();
                            if GetCursorPos(&mut pt).is_ok() {
                                st.dragging_window = true;
                                st.drag_last_screen = pt;
                                SetCapture(hwnd);
                            }
                        }
                        HitTarget::Tab(idx) => {
                            let mut pt = POINT::default();
                            if GetCursorPos(&mut pt).is_ok() {
                                st.dragging_tab_idx = Some(idx);
                                st.tab_drag_start_screen = pt;
                                st.tab_drag_active = false;
                                st.drag_outcome = DragOutcome::None;
                                SetCapture(hwnd);
                            }
                        }
                        _ => {}
                    }
                    hit
                });

                match hit {
                    HitTarget::None => {}
                    HitTarget::Tab(idx) => {
                        manager::with_manager(|mgr| mgr.switch_to_tab(gid, idx));
                    }
                    HitTarget::FolderBtn(idx) => {
                        trigger_open_folder(hwnd, gid, idx);
                    }
                    HitTarget::RenameBtn(idx) => {
                        trigger_rename_file(hwnd, gid, idx);
                    }
                    HitTarget::CloseBtn(idx) => {
                        manager::with_manager(|mgr| mgr.close_tab(gid, idx));
                    }
                    HitTarget::NewTabBtn => {
                        manager::with_manager(|mgr| mgr.new_tab_in_group(gid));
                    }
                    HitTarget::BarMenuBtn => {
                        show_bar_close_menu(hwnd, gid);
                    }
                    HitTarget::WinMinimize => {
                        manager::with_manager(|mgr| mgr.minimize_group(gid));
                    }
                    HitTarget::WinMaximize => {
                        manager::with_manager(|mgr| mgr.toggle_maximize_group(gid));
                    }
                    HitTarget::WinClose => {
                        handle_window_close_button(hwnd, gid);
                    }
                }
            }
            LRESULT(0)
        }
        WM_CAPTURECHANGED => {
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                BAR_STATES.with(|map| {
                    if let Some(st) = map.borrow_mut().get_mut(&gid) {
                        st.dragging_window = false;
                        st.dragging_tab_idx = None;
                        st.tab_drag_active = false;
                        st.drag_outcome = DragOutcome::None;
                        st.drop_indicator_slot = None;
                        st.drop_highlight_border = false;
                    }
                });
                GHOST.with(|g| g.borrow_mut().hide());
                clear_all_drop_indicators();
            }
            LRESULT(0)
        }
        WM_LBUTTONUP => {
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                let (was_win_drag, had_capture, tab_commit) = BAR_STATES.with(|map| {
                    let mut borrow = map.borrow_mut();
                    if let Some(st) = borrow.get_mut(&gid) {
                        let wd = st.dragging_window;
                        let commit = if st.tab_drag_active {
                            st.dragging_tab_idx.map(|idx| (idx, st.drag_outcome))
                        } else {
                            None
                        };
                        let had_tab = st.dragging_tab_idx.is_some();
                        st.dragging_window = false;
                        st.dragging_tab_idx = None;
                        st.tab_drag_active = false;
                        st.drag_outcome = DragOutcome::None;
                        st.drop_indicator_slot = None;
                        st.drop_highlight_border = false;
                        (wd, wd || had_tab, commit)
                    } else {
                        (false, false, None)
                    }
                });

                if had_capture {
                    let _ = ReleaseCapture();
                }

                GHOST.with(|g| g.borrow_mut().hide());
                clear_all_drop_indicators();

                if was_win_drag {
                    manager::with_manager(|mgr| mgr.finish_window_drag(gid));
                }

                if let Some((tab_idx, outcome)) = tab_commit {
                    let mut pt = POINT::default();
                    let _ = GetCursorPos(&mut pt);
                    match outcome {
                        DragOutcome::ReorderSameBar(slot) => {
                            manager::with_manager(|mgr| mgr.reorder_tab(gid, tab_idx, slot));
                        }
                        DragOutcome::MergeOtherBar(dst_gid, _, slot) => {
                            manager::with_manager(|mgr| {
                                mgr.move_tab_to_group(gid, tab_idx, dst_gid, slot);
                            });
                        }
                        DragOutcome::DetachNewWindow => {
                            manager::with_manager(|mgr| {
                                mgr.detach_tab(gid, tab_idx, pt);
                            });
                        }
                        DragOutcome::None => {}
                    }
                }
            }
            LRESULT(0)
        }
        WM_MBUTTONUP => {
            hide_tooltip();
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                let (x, y) = unpack_xy(lparam);
                let hit = BAR_STATES.with(|map| {
                    map.borrow()
                        .get(&gid)
                        .map(|st| st.hit_test(x, y))
                        .unwrap_or(HitTarget::None)
                });
                if let HitTarget::Tab(idx) | HitTarget::CloseBtn(idx) = hit {
                    manager::with_manager(|mgr| mgr.close_tab(gid, idx));
                }
            }
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

fn trigger_open_folder(bar_hwnd: HWND, group_id: usize, tab_idx: usize) {
    let info = manager::with_manager(|mgr| mgr.tab_info(group_id, tab_idx)).flatten();
    if let Some((app, _office_hwnd, title)) = info {
        match file_ops::find_office_file_path(app, &title) {
            Some(path) => file_ops::open_containing_folder(&path),
            None => {
                file_ops::show_warning(
                    bar_hwnd,
                    "File này chưa được lưu trên máy nên chưa có thư mục chứa.",
                );
            }
        }
    }
}

fn trigger_rename_file(bar_hwnd: HWND, group_id: usize, tab_idx: usize) {
    let info = manager::with_manager(|mgr| mgr.tab_info(group_id, tab_idx)).flatten();
    if let Some((app, office_hwnd, title)) = info {
        match file_ops::find_office_file_path(app, &title) {
            Some(path) => {
                let stem = path
                    .file_stem()
                    .and_then(|s| s.to_str())
                    .unwrap_or(&title)
                    .to_string();

                let layout = BAR_STATES.with(|map| {
                    let borrow = map.borrow();
                    let st = borrow.get(&group_id)?;
                    let tab = st.tabs.get(tab_idx)?;
                    Some((tab.rect, st.dpi, st.app.accent_colorref()))
                });

                if let Some((tab_rc, dpi, accent)) = layout {
                    let mut tl = POINT {
                        x: tab_rc.left + 2,
                        y: tab_rc.top + 1,
                    };
                    let mut br = POINT {
                        x: tab_rc.right - 2,
                        y: tab_rc.bottom - 1,
                    };
                    unsafe {
                        let _ = ClientToScreen(bar_hwnd, &mut tl);
                        let _ = ClientToScreen(bar_hwnd, &mut br);
                    }
                    let screen_rc = RECT {
                        left: tl.x,
                        top: tl.y,
                        right: br.x,
                        bottom: br.y,
                    };
                    if let Some(new_name) = file_ops::prompt_inline_rename(
                        screen_rc,
                        dpi,
                        is_dark_mode(),
                        accent,
                        &stem,
                    ) {
                        manager::with_manager(|mgr| mgr.begin_rename(group_id, tab_idx));
                        file_ops::rename_open_office_file(bar_hwnd, office_hwnd, path, new_name);
                    }
                }
            }
            None => {
                file_ops::show_warning(
                    bar_hwnd,
                    "Không tìm thấy đường dẫn file trên máy.\nVui lòng lưu (Save) file này trước khi đổi tên.",
                );
            }
        }
    }
}

unsafe fn show_bar_close_menu(bar_hwnd: HWND, group_id: usize) {
    let Ok(menu) = CreatePopupMenu() else {
        return;
    };
    let _ = AppendMenuW(
        menu,
        MF_STRING,
        CMD_CLOSE_CURRENT as usize,
        w!("Đóng tab hiện tại"),
    );
    let _ = AppendMenuW(
        menu,
        MF_STRING,
        CMD_CLOSE_OTHERS as usize,
        w!("Đóng tất cả tab khác"),
    );

    let anchor = BAR_STATES.with(|map| {
        map.borrow()
            .get(&group_id)
            .map(|st| (st.bar_menu_rect.left, st.bar_menu_rect.bottom))
            .unwrap_or((0, 30))
    });
    let mut pt = POINT {
        x: anchor.0,
        y: anchor.1,
    };
    let _ = ClientToScreen(bar_hwnd, &mut pt);

    let cmd = TrackPopupMenu(
        menu,
        TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RETURNCMD | TPM_NONOTIFY,
        pt.x,
        pt.y,
        0,
        bar_hwnd,
        None,
    );
    let _ = DestroyMenu(menu);

    match cmd.0 as u32 {
        CMD_CLOSE_CURRENT => {
            manager::with_manager(|mgr| mgr.close_active_tab(group_id));
        }
        CMD_CLOSE_OTHERS => {
            manager::with_manager(|mgr| mgr.close_other_tabs_keep_active(group_id));
        }
        _ => {}
    }
}

unsafe fn handle_window_close_button(bar_hwnd: HWND, group_id: usize) {
    let info = manager::with_manager(|mgr| mgr.group_info_for_close(group_id)).flatten();
    let Some((count, active_title)) = info else {
        return;
    };

    if count <= 1 {
        manager::with_manager(|mgr| mgr.close_active_tab(group_id));
        return;
    }

    let msg: Vec<u16> = format!(
        "Cửa sổ này đang mở {} tab.\n\n• Chọn [Yes] để đóng TẤT CẢ {} tab\n• Chọn [No] để chỉ đóng tab hiện tại (\"{}\")\n• Chọn [Cancel] để hủy\0",
        count, count, active_title
    )
    .encode_utf16()
    .collect();

    let res = MessageBoxW(
        bar_hwnd,
        PCWSTR(msg.as_ptr()),
        w!("OfficeTab RS — Xác nhận đóng"),
        MB_YESNOCANCEL | MB_ICONQUESTION | MB_DEFBUTTON2,
    );

    if res == IDYES {
        manager::with_manager(|mgr| mgr.close_all_tabs(group_id));
    } else if res == IDNO {
        manager::with_manager(|mgr| mgr.close_active_tab(group_id));
    }
}

unsafe fn draw_icon_pill(hdc: HDC, r: RECT, bg: u32, radius: i32) {
    let b = CreateSolidBrush(COLORREF(bg));
    let p = CreatePen(PS_SOLID, 1, COLORREF(bg));
    let ob = SelectObject(hdc, b);
    let op = SelectObject(hdc, p);
    let _ = RoundRect(hdc, r.left, r.top, r.right, r.bottom, radius, radius);
    SelectObject(hdc, ob);
    SelectObject(hdc, op);
    let _ = DeleteObject(b);
    let _ = DeleteObject(p);
}

unsafe fn draw_folder_icon(hdc: HDC, r: RECT, color: u32, stroke: i32, scale: impl Fn(i32) -> i32) {
    let pen = CreatePen(PS_SOLID, stroke, COLORREF(color));
    let op = SelectObject(hdc, pen);
    let ob = SelectObject(hdc, GetStockObject(NULL_BRUSH));

    let l = r.left + scale(3);
    let t = r.top + scale(4);
    let ri = r.right - scale(3);
    let b = r.bottom - scale(3);
    let tab_w = ((ri - l) * 45) / 100;
    let tab_h = scale(2).max(2);

    // Top folder tab + outer folder outline
    let _ = MoveToEx(hdc, l, t + tab_h, None);
    let _ = LineTo(hdc, l, t);
    let _ = LineTo(hdc, l + tab_w, t);
    let _ = LineTo(hdc, l + tab_w + tab_h, t + tab_h);
    let _ = LineTo(hdc, ri, t + tab_h);
    let _ = LineTo(hdc, ri, b);
    let _ = LineTo(hdc, l, b);
    let _ = LineTo(hdc, l, t + tab_h);

    SelectObject(hdc, ob);
    SelectObject(hdc, op);
    let _ = DeleteObject(pen);
}

unsafe fn draw_pencil_icon(hdc: HDC, r: RECT, color: u32, stroke: i32, scale: impl Fn(i32) -> i32) {
    let pen = CreatePen(PS_SOLID, stroke, COLORREF(color));
    let op = SelectObject(hdc, pen);

    let l = r.left + scale(4);
    let t = r.top + scale(4);
    let ri = r.right - scale(4);
    let b = r.bottom - scale(4);
    let d = scale(2).max(2);

    // Diagonal pencil shaft from bottom-left to top-right
    let _ = MoveToEx(hdc, l, b, None);
    let _ = LineTo(hdc, l + d, b - d);
    let _ = LineTo(hdc, ri - d, t);
    let _ = LineTo(hdc, ri, t + d);
    let _ = LineTo(hdc, l + d + 1, b);
    let _ = LineTo(hdc, l, b);
    // Tiny underline bar under pencil tip for instant "rename" recognition
    let _ = MoveToEx(hdc, l, b + scale(1), None);
    let _ = LineTo(hdc, ri, b + scale(1));

    SelectObject(hdc, op);
    let _ = DeleteObject(pen);
}

unsafe fn paint_tab_bar(hwnd: HWND, group_id: usize) {
    let mut ps = PAINTSTRUCT::default();
    let hdc = BeginPaint(hwnd, &mut ps);
    if hdc.is_invalid() {
        return;
    }

    let mut rc = RECT::default();
    let _ = GetClientRect(hwnd, &mut rc);
    let w = (rc.right - rc.left).max(1);
    let h = (rc.bottom - rc.top).max(1);

    let mem_dc = CreateCompatibleDC(hdc);
    let mem_bmp = CreateCompatibleBitmap(hdc, w, h);
    let old_bmp = SelectObject(mem_dc, mem_bmp);

    let dark = is_dark_mode();

    BAR_STATES.with(|map| {
        let mut borrow = map.borrow_mut();
        let Some(st) = borrow.get_mut(&group_id) else {
            return;
        };
        st.last_w = w;
        st.last_h = h;
        st.compute_layout(w, h);

        let pal = palette_for(st.app, dark);

        let bg_brush = CreateSolidBrush(COLORREF(pal.bar_bg));
        FillRect(mem_dc, &rc, bg_brush);
        let _ = DeleteObject(bg_brush);

        if st.drop_highlight_border {
            let hp = CreatePen(PS_SOLID, st.scale(2).max(2), COLORREF(pal.accent));
            let op = SelectObject(mem_dc, hp);
            let ob = SelectObject(mem_dc, GetStockObject(NULL_BRUSH));
            let _ = Rectangle(mem_dc, 1, 1, w - 1, h - 1);
            SelectObject(mem_dc, ob);
            SelectObject(mem_dc, op);
            let _ = DeleteObject(hp);
        } else {
            let border_pen = CreatePen(PS_SOLID, 1, COLORREF(pal.bar_border));
            let old_pen = SelectObject(mem_dc, border_pen);
            let _ = MoveToEx(mem_dc, 0, h - 1, None);
            let _ = LineTo(mem_dc, w, h - 1);
            SelectObject(mem_dc, old_pen);
            let _ = DeleteObject(border_pen);
        }

        let (font_regular, font_bold) = get_cached_fonts(st.dpi);

        SetBkMode(mem_dc, TRANSPARENT);
        let radius = st.scale(6);
        let accent_h = st.scale(2).max(2);
        let text_left_pad = st.scale(10);
        let text_right_gap = st.scale(4);
        let stroke = st.scale(1).max(1);

        // Draw tabs
        for (i, tab) in st.tabs.iter().enumerate() {
            let is_active = i == st.active_index;
            let is_being_dragged = st.tab_drag_active && st.dragging_tab_idx == Some(i);
            let is_hovered = matches!(
                st.hover,
                HitTarget::Tab(idx)
                    | HitTarget::FolderBtn(idx)
                    | HitTarget::RenameBtn(idx)
                    | HitTarget::CloseBtn(idx)
                    if idx == i
            );
            let is_folder_hover = st.hover == HitTarget::FolderBtn(i);
            let is_rename_hover = st.hover == HitTarget::RenameBtn(i);
            let is_close_hover = st.hover == HitTarget::CloseBtn(i);

            let tab_bg = if is_being_dragged {
                pal.tab_hover_bg
            } else if is_active {
                pal.tab_active_bg
            } else if is_hovered {
                pal.tab_hover_bg
            } else {
                pal.tab_inactive_bg
            };

            let brush = CreateSolidBrush(COLORREF(tab_bg));
            let pen = CreatePen(
                PS_SOLID,
                1,
                COLORREF(if is_being_dragged {
                    pal.accent
                } else if is_active {
                    pal.bar_border
                } else {
                    tab_bg
                }),
            );
            let prev_b = SelectObject(mem_dc, brush);
            let prev_p = SelectObject(mem_dc, pen);
            let _ = RoundRect(
                mem_dc,
                tab.rect.left,
                tab.rect.top,
                tab.rect.right,
                tab.rect.bottom + radius,
                radius,
                radius,
            );
            SelectObject(mem_dc, prev_b);
            SelectObject(mem_dc, prev_p);
            let _ = DeleteObject(brush);
            let _ = DeleteObject(pen);

            if is_active {
                let accent_rc = RECT {
                    left: tab.rect.left + st.scale(4),
                    top: tab.rect.top,
                    right: tab.rect.right - st.scale(4),
                    bottom: tab.rect.top + accent_h,
                };
                let accent_brush = CreateSolidBrush(COLORREF(pal.accent));
                FillRect(mem_dc, &accent_rc, accent_brush);
                let _ = DeleteObject(accent_brush);
            }

            // Compute right boundary of text (before Folder icon if active, else before Close X)
            let right_edge = if tab.folder_rect.right > tab.folder_rect.left {
                tab.folder_rect.left - text_right_gap
            } else {
                tab.close_rect.left - text_right_gap
            };

            let old_font = SelectObject(mem_dc, if is_active { font_bold } else { font_regular });
            SetTextColor(
                mem_dc,
                COLORREF(if is_being_dragged {
                    pal.text_inactive
                } else if is_active {
                    pal.text_active
                } else {
                    pal.text_inactive
                }),
            );
            let mut text_rc = RECT {
                left: tab.rect.left + text_left_pad,
                top: tab.rect.top + st.scale(1),
                right: right_edge.max(tab.rect.left + text_left_pad),
                bottom: tab.rect.bottom,
            };
            let mut wide = middle_ellipsize(mem_dc, &tab.title, text_rc.right - text_rc.left);
            let _ = DrawTextW(
                mem_dc,
                &mut wide,
                &mut text_rc,
                DT_LEFT | DT_VCENTER | DT_SINGLELINE,
            );
            SelectObject(mem_dc, old_font);

            // Active-only inline action buttons: Folder + Rename
            if tab.folder_rect.right > tab.folder_rect.left {
                if is_folder_hover {
                    draw_icon_pill(mem_dc, tab.folder_rect, pal.cap_hover_bg, st.scale(4));
                }
                let f_col = if is_folder_hover {
                    pal.accent
                } else {
                    pal.text_inactive
                };
                draw_folder_icon(mem_dc, tab.folder_rect, f_col, stroke, |px| st.scale(px));
            }

            if tab.rename_rect.right > tab.rename_rect.left {
                if is_rename_hover {
                    draw_icon_pill(mem_dc, tab.rename_rect, pal.cap_hover_bg, st.scale(4));
                }
                let r_col = if is_rename_hover {
                    pal.accent
                } else {
                    pal.text_inactive
                };
                draw_pencil_icon(mem_dc, tab.rename_rect, r_col, stroke, |px| st.scale(px));
            }

            // Close button (×)
            if is_close_hover {
                draw_icon_pill(mem_dc, tab.close_rect, pal.close_hover_bg, st.scale(4));
            }
            let x_color = if is_close_hover {
                pal.close_hover_fg
            } else if is_active || is_hovered {
                pal.text_active
            } else {
                pal.text_inactive
            };
            let x_pen = CreatePen(PS_SOLID, stroke, COLORREF(x_color));
            let old_xp = SelectObject(mem_dc, x_pen);
            let inset = st.scale(5);
            let _ = MoveToEx(
                mem_dc,
                tab.close_rect.left + inset,
                tab.close_rect.top + inset,
                None,
            );
            let _ = LineTo(
                mem_dc,
                tab.close_rect.right - inset,
                tab.close_rect.bottom - inset,
            );
            let _ = MoveToEx(
                mem_dc,
                tab.close_rect.right - inset,
                tab.close_rect.top + inset,
                None,
            );
            let _ = LineTo(
                mem_dc,
                tab.close_rect.left + inset,
                tab.close_rect.bottom - inset,
            );
            SelectObject(mem_dc, old_xp);
            let _ = DeleteObject(x_pen);
        }

        // Draw `+` New Tab button
        if st.new_tab_rect.right > st.new_tab_rect.left + 8 {
            let is_new_hover = st.hover == HitTarget::NewTabBtn;
            if is_new_hover {
                draw_icon_pill(mem_dc, st.new_tab_rect, pal.cap_hover_bg, st.scale(5));
            }
            let cx = (st.new_tab_rect.left + st.new_tab_rect.right) / 2;
            let cy = (st.new_tab_rect.top + st.new_tab_rect.bottom) / 2;
            let arm = st.scale(5).max(4);
            let p_color = if is_new_hover {
                pal.text_active
            } else {
                pal.text_inactive
            };
            let plus_pen = CreatePen(PS_SOLID, stroke, COLORREF(p_color));
            let op = SelectObject(mem_dc, plus_pen);
            let _ = MoveToEx(mem_dc, cx - arm, cy, None);
            let _ = LineTo(mem_dc, cx + arm + 1, cy);
            let _ = MoveToEx(mem_dc, cx, cy - arm, None);
            let _ = LineTo(mem_dc, cx, cy + arm + 1);
            SelectObject(mem_dc, op);
            let _ = DeleteObject(plus_pen);
        }

        // Draw crisp vertical drop-insertion indicator
        if let Some(slot) = st.drop_indicator_slot {
            let ix = st.slot_indicator_x(slot);
            let line_w = st.scale(3).max(3);
            let cap_w = st.scale(7).max(5);
            let cap_h = st.scale(3).max(3);
            let ind_brush = CreateSolidBrush(COLORREF(pal.accent));
            let v_rc = RECT {
                left: ix - line_w / 2,
                top: st.scale(2),
                right: ix - line_w / 2 + line_w,
                bottom: h - st.scale(2),
            };
            FillRect(mem_dc, &v_rc, ind_brush);
            let top_cap = RECT {
                left: ix - cap_w / 2,
                top: st.scale(1),
                right: ix - cap_w / 2 + cap_w,
                bottom: st.scale(1) + cap_h,
            };
            let bot_cap = RECT {
                left: ix - cap_w / 2,
                top: h - st.scale(1) - cap_h,
                right: ix - cap_w / 2 + cap_w,
                bottom: h - st.scale(1),
            };
            FillRect(mem_dc, &top_cap, ind_brush);
            FillRect(mem_dc, &bot_cap, ind_brush);
            let _ = DeleteObject(ind_brush);
        }

        // Draw right-side window caption buttons: Dropdown (▾), Minimize (—), Maximize/Restore (☐), Close (×)
        let glyph_half = st.scale(5);

        if st.hover == HitTarget::BarMenuBtn {
            let b = CreateSolidBrush(COLORREF(pal.cap_hover_bg));
            FillRect(mem_dc, &st.bar_menu_rect, b);
            let _ = DeleteObject(b);
        }
        {
            let cx = (st.bar_menu_rect.left + st.bar_menu_rect.right) / 2;
            let cy = (st.bar_menu_rect.top + st.bar_menu_rect.bottom) / 2;
            let arm = st.scale(4).max(3);
            let p = CreatePen(PS_SOLID, stroke, COLORREF(pal.text_active));
            let op = SelectObject(mem_dc, p);
            let _ = MoveToEx(mem_dc, cx - arm, cy - arm / 2, None);
            let _ = LineTo(mem_dc, cx, cy + arm / 2 + 1);
            let _ = LineTo(mem_dc, cx + arm + 1, cy - arm / 2 - 1);
            SelectObject(mem_dc, op);
            let _ = DeleteObject(p);
        }

        if st.hover == HitTarget::WinMinimize {
            let b = CreateSolidBrush(COLORREF(pal.cap_hover_bg));
            FillRect(mem_dc, &st.min_rect, b);
            let _ = DeleteObject(b);
        }
        {
            let cx = (st.min_rect.left + st.min_rect.right) / 2;
            let cy = (st.min_rect.top + st.min_rect.bottom) / 2;
            let p = CreatePen(PS_SOLID, stroke, COLORREF(pal.text_active));
            let op = SelectObject(mem_dc, p);
            let _ = MoveToEx(mem_dc, cx - glyph_half, cy, None);
            let _ = LineTo(mem_dc, cx + glyph_half, cy);
            SelectObject(mem_dc, op);
            let _ = DeleteObject(p);
        }

        if st.hover == HitTarget::WinMaximize {
            let b = CreateSolidBrush(COLORREF(pal.cap_hover_bg));
            FillRect(mem_dc, &st.max_rect, b);
            let _ = DeleteObject(b);
        }
        {
            let cx = (st.max_rect.left + st.max_rect.right) / 2;
            let cy = (st.max_rect.top + st.max_rect.bottom) / 2;
            let p = CreatePen(PS_SOLID, stroke, COLORREF(pal.text_active));
            let op = SelectObject(mem_dc, p);
            let ob = SelectObject(mem_dc, GetStockObject(NULL_BRUSH));
            if st.is_maximized {
                let off = st.scale(2);
                let _ = Rectangle(
                    mem_dc,
                    cx - glyph_half + off,
                    cy - glyph_half,
                    cx + glyph_half + off,
                    cy + glyph_half - off,
                );
                let fill_bg = if st.hover == HitTarget::WinMaximize {
                    pal.cap_hover_bg
                } else {
                    pal.bar_bg
                };
                let fb = CreateSolidBrush(COLORREF(fill_bg));
                let front_rc = RECT {
                    left: cx - glyph_half,
                    top: cy - glyph_half + off,
                    right: cx + glyph_half - off,
                    bottom: cy + glyph_half,
                };
                FillRect(mem_dc, &front_rc, fb);
                let _ = DeleteObject(fb);
                let _ = Rectangle(
                    mem_dc,
                    front_rc.left,
                    front_rc.top,
                    front_rc.right,
                    front_rc.bottom,
                );
            } else {
                let _ = Rectangle(
                    mem_dc,
                    cx - glyph_half,
                    cy - glyph_half,
                    cx + glyph_half,
                    cy + glyph_half,
                );
            }
            SelectObject(mem_dc, ob);
            SelectObject(mem_dc, op);
            let _ = DeleteObject(p);
        }

        let win_close_hover = st.hover == HitTarget::WinClose;
        if win_close_hover {
            let b = CreateSolidBrush(COLORREF(pal.close_hover_bg));
            FillRect(mem_dc, &st.win_close_rect, b);
            let _ = DeleteObject(b);
        }
        {
            let cx = (st.win_close_rect.left + st.win_close_rect.right) / 2;
            let cy = (st.win_close_rect.top + st.win_close_rect.bottom) / 2;
            let fg = if win_close_hover {
                pal.close_hover_fg
            } else {
                pal.text_active
            };
            let p = CreatePen(PS_SOLID, stroke, COLORREF(fg));
            let op = SelectObject(mem_dc, p);
            let _ = MoveToEx(mem_dc, cx - glyph_half, cy - glyph_half, None);
            let _ = LineTo(mem_dc, cx + glyph_half + 1, cy + glyph_half + 1);
            let _ = MoveToEx(mem_dc, cx + glyph_half, cy - glyph_half, None);
            let _ = LineTo(mem_dc, cx - glyph_half - 1, cy + glyph_half + 1);
            SelectObject(mem_dc, op);
            let _ = DeleteObject(p);
        }
    });

    let _ = BitBlt(hdc, 0, 0, w, h, mem_dc, 0, 0, SRCCOPY);
    SelectObject(mem_dc, old_bmp);
    let _ = DeleteObject(mem_bmp);
    let _ = DeleteDC(mem_dc);
    let _ = EndPaint(hwnd, &ps);
}
