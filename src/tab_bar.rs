use std::cell::RefCell;
use std::collections::HashMap;
use std::mem::size_of;
use std::sync::Once;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, LRESULT, POINT, RECT, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, BitBlt, ClientToScreen, CreateCompatibleBitmap, CreateCompatibleDC, CreateFontW,
    CreatePen, CreateSolidBrush, DeleteDC, DeleteObject, DrawTextW, EndPaint, FillRect,
    InvalidateRect, LineTo, MoveToEx, Rectangle, RoundRect, ScreenToClient, SelectObject,
    SetBkMode, SetTextColor, CLEARTYPE_QUALITY, CLIP_DEFAULT_PRECIS, DEFAULT_CHARSET,
    DEFAULT_PITCH, DT_END_ELLIPSIS, DT_LEFT, DT_SINGLELINE, DT_VCENTER, FF_SWISS, FW_NORMAL,
    FW_SEMIBOLD, NULL_BRUSH, OUT_DEFAULT_PRECIS, PAINTSTRUCT, PS_SOLID, SRCCOPY, TRANSPARENT,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Registry::{RegGetValueW, HKEY_CURRENT_USER, RRF_RT_REG_DWORD};
use windows::Win32::UI::Input::KeyboardAndMouse::{
    ReleaseCapture, SetCapture, TrackMouseEvent, TME_LEAVE, TRACKMOUSEEVENT,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu, DestroyWindow,
    GetClientRect, GetCursorPos, GetWindowLongPtrW, LoadCursorW, MessageBoxW, RegisterClassW,
    SetWindowLongPtrW, SetWindowPos, ShowWindow, TrackPopupMenu, CS_DBLCLKS, CS_HREDRAW,
    CS_VREDRAW, GWLP_USERDATA, IDC_ARROW, IDNO, IDYES, MB_DEFBUTTON2, MB_ICONQUESTION,
    MB_YESNOCANCEL, MF_STRING, SWP_NOACTIVATE, SWP_NOZORDER, SWP_SHOWWINDOW, SW_HIDE,
    TPM_LEFTALIGN, TPM_NONOTIFY, TPM_RETURNCMD, TPM_TOPALIGN, WM_ERASEBKGND, WM_LBUTTONDBLCLK,
    WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MBUTTONUP, WM_MOUSEMOVE, WM_PAINT, WM_RBUTTONUP, WNDCLASSW,
    WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW, WS_POPUP,
};

use crate::manager::{self, TabItem};
use crate::office::OfficeApp;

const TAB_BAR_CLASS: PCWSTR = w!("OfficeTabRsBarClass");
const WM_MOUSELEAVE: u32 = 0x02A3;
const CMD_CLOSE_TAB: u32 = 1001;
const CMD_CLOSE_OTHERS: u32 = 1002;

static REGISTER_ONCE: Once = Once::new();

#[derive(Clone, Copy, PartialEq, Eq)]
enum HitTarget {
    None,
    Tab(usize),
    CloseBtn(usize),
    WinMinimize,
    WinMaximize,
    WinClose,
}

struct TabVisual {
    title: String,
    rect: RECT,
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
    // Window drag (grabbing empty bar space or after tearing off a tab)
    dragging_window: bool,
    drag_last_screen: POINT,
    // Tab drag (reorder horizontally or tear-off vertically)
    dragging_tab_idx: Option<usize>,
    tab_drag_start_screen: POINT,
    tab_drag_active: bool,
    // Caption buttons on right edge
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
        // Right-side caption buttons: Minimize, Maximize/Restore, Close
        let cap_btn_w = self.scale(42);
        let close_left = (width - cap_btn_w).max(0);
        let max_left = (close_left - cap_btn_w).max(0);
        let min_left = (max_left - cap_btn_w).max(0);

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
            return;
        }

        let pad_x = self.scale(4);
        let right_limit = (min_left - self.scale(8)).max(pad_x + 40);
        let gap = self.scale(2);
        let top_pad = self.scale(3);
        let max_tab_w = self.scale(210);
        let min_tab_w = self.scale(68);

        let avail_w = (right_limit - pad_x - gap * (count as i32 - 1)).max(min_tab_w);
        let tab_w = (avail_w / count as i32).clamp(min_tab_w, max_tab_w);
        let close_sz = self.scale(16);
        let close_right_pad = self.scale(6);

        let mut x = pad_x;
        for t in &mut self.tabs {
            let right = (x + tab_w).min(right_limit);
            t.rect = RECT {
                left: x,
                top: top_pad,
                right,
                bottom: height,
            };
            let cy = (t.rect.top + t.rect.bottom) / 2;
            t.close_rect = RECT {
                left: right - close_right_pad - close_sz,
                top: cy - close_sz / 2,
                right: right - close_right_pad,
                bottom: cy + close_sz / 2,
            };
            x = right + gap;
        }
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
        for (i, t) in self.tabs.iter().enumerate() {
            if pt_in_rect(x, y, t.close_rect) {
                return HitTarget::CloseBtn(i);
            }
            if pt_in_rect(x, y, t.rect) {
                return HitTarget::Tab(i);
            }
        }
        HitTarget::None
    }

    fn tab_index_at_x(&self, x: i32) -> Option<usize> {
        for (i, t) in self.tabs.iter().enumerate() {
            if x >= t.rect.left && x <= t.rect.right {
                return Some(i);
            }
        }
        if let Some(first) = self.tabs.first() {
            if x < first.rect.left {
                return Some(0);
            }
        }
        if let Some(last) = self.tabs.last() {
            if x > last.rect.right {
                return Some(self.tabs.len() - 1);
            }
        }
        None
    }
}

thread_local! {
    static BAR_STATES: RefCell<HashMap<usize, TabBarRenderState>> = RefCell::new(HashMap::new());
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
                st.app = self.app;
                st.is_maximized = is_maximized;
                st.tabs.clear();
                for item in items {
                    st.tabs.push(TabVisual {
                        title: item.title.clone(),
                        rect: RECT::default(),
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

    pub fn hide(&self) {
        if self.hwnd.is_invalid() {
            return;
        }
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

fn is_dark_mode() -> bool {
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
            cap_hover_bg: 0x00363636,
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
            cap_hover_bg: 0x00D9D5D0,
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
        WM_MOUSEMOVE => {
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                let (x, y) = unpack_xy(lparam);
                let mut drag_delta: Option<(i32, i32)> = None;
                let mut reorder_req: Option<(usize, usize)> = None;
                let mut detach_req: Option<(usize, POINT)> = None;
                let mut need_repaint = false;

                BAR_STATES.with(|map| {
                    let mut borrow = map.borrow_mut();
                    let Some(st) = borrow.get_mut(&gid) else {
                        return;
                    };

                    // 1. Dragging the whole window via tab bar
                    if st.dragging_window {
                        let mut pt = POINT::default();
                        if GetCursorPos(&mut pt).is_ok() {
                            let dx = pt.x - st.drag_last_screen.x;
                            let dy = pt.y - st.drag_last_screen.y;
                            if dx != 0 || dy != 0 {
                                st.drag_last_screen = pt;
                                drag_delta = Some((dx, dy));
                            }
                        }
                        return;
                    }

                    // 2. Dragging a tab (reorder horizontally or detach vertically)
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
                                let mut cli = pt;
                                let _ = ScreenToClient(hwnd, &mut cli);
                                let tear_threshold = st.scale(26);
                                if st.tabs.len() >= 2
                                    && (cli.y < -tear_threshold
                                        || cli.y > st.last_h + tear_threshold)
                                {
                                    // Tear off this tab into a new independent window!
                                    st.dragging_tab_idx = None;
                                    st.tab_drag_active = false;
                                    detach_req = Some((cur_idx, pt));
                                } else if let Some(target_idx) = st.tab_index_at_x(cli.x) {
                                    if target_idx != cur_idx {
                                        st.dragging_tab_idx = Some(target_idx);
                                        reorder_req = Some((cur_idx, target_idx));
                                    }
                                }
                            }
                        }
                        return;
                    }

                    // 3. Normal hover tracking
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
                        need_repaint = true;
                    }
                });

                if let Some((tab_idx, pt)) = detach_req {
                    let _ = ReleaseCapture();
                    let detached =
                        manager::with_manager(|mgr| mgr.detach_tab(gid, tab_idx, pt)).flatten();
                    // Hand off continuous window drag to the newly created tab bar!
                    if let Some((new_gid, new_bar_hwnd)) = detached {
                        BAR_STATES.with(|map| {
                            if let Some(nst) = map.borrow_mut().get_mut(&new_gid) {
                                nst.dragging_window = true;
                                nst.drag_last_screen = pt;
                            }
                        });
                        SetCapture(new_bar_hwnd);
                    }
                } else if let Some((from_i, to_i)) = reorder_req {
                    manager::with_manager(|mgr| mgr.reorder_tab(gid, from_i, to_i));
                } else if let Some((dx, dy)) = drag_delta {
                    manager::with_manager(|mgr| mgr.drag_active_window_by(gid, dx, dy));
                } else if need_repaint {
                    let _ = InvalidateRect(hwnd, None, false);
                }
            }
            LRESULT(0)
        }
        WM_MOUSELEAVE => {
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
                                SetCapture(hwnd);
                            }
                        }
                        _ => {}
                    }
                    hit
                });

                match hit {
                    HitTarget::Tab(idx) => {
                        manager::with_manager(|mgr| mgr.switch_to_tab(gid, idx));
                    }
                    HitTarget::CloseBtn(idx) => {
                        manager::with_manager(|mgr| mgr.close_tab(gid, idx));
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
                    HitTarget::None => {}
                }
            }
            LRESULT(0)
        }
        WM_LBUTTONUP => {
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                let (was_win_drag, was_tab_drag) = BAR_STATES.with(|map| {
                    let mut borrow = map.borrow_mut();
                    if let Some(st) = borrow.get_mut(&gid) {
                        let wd = st.dragging_window;
                        let td = st.dragging_tab_idx.is_some();
                        st.dragging_window = false;
                        st.dragging_tab_idx = None;
                        st.tab_drag_active = false;
                        (wd, td)
                    } else {
                        (false, false)
                    }
                });
                if was_win_drag || was_tab_drag {
                    let _ = ReleaseCapture();
                }
                if was_win_drag {
                    let mut pt = POINT::default();
                    if GetCursorPos(&mut pt).is_ok() {
                        manager::with_manager(|mgr| mgr.try_merge_group_at_point(gid, pt));
                    }
                }
            }
            LRESULT(0)
        }
        WM_MBUTTONUP => {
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
        WM_RBUTTONUP => {
            if let Some(gid) = group_id_from_hwnd(hwnd) {
                let (x, y) = unpack_xy(lparam);
                let hit = BAR_STATES.with(|map| {
                    map.borrow()
                        .get(&gid)
                        .map(|st| st.hit_test(x, y))
                        .unwrap_or(HitTarget::None)
                });
                if let HitTarget::Tab(idx) | HitTarget::CloseBtn(idx) = hit {
                    show_tab_context_menu(hwnd, gid, idx, x, y);
                }
            }
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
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

unsafe fn show_tab_context_menu(hwnd: HWND, group_id: usize, tab_idx: usize, x: i32, y: i32) {
    let Ok(menu) = CreatePopupMenu() else {
        return;
    };
    let _ = AppendMenuW(menu, MF_STRING, CMD_CLOSE_TAB as usize, w!("Đóng tab này"));
    let _ = AppendMenuW(
        menu,
        MF_STRING,
        CMD_CLOSE_OTHERS as usize,
        w!("Đóng các tab khác"),
    );

    let mut pt = POINT { x, y };
    let _ = ClientToScreen(hwnd, &mut pt);

    let cmd = TrackPopupMenu(
        menu,
        TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RETURNCMD | TPM_NONOTIFY,
        pt.x,
        pt.y,
        0,
        hwnd,
        None,
    );
    let _ = DestroyMenu(menu);

    match cmd.0 as u32 {
        CMD_CLOSE_TAB => {
            manager::with_manager(|mgr| mgr.close_tab(group_id, tab_idx));
        }
        CMD_CLOSE_OTHERS => {
            manager::with_manager(|mgr| mgr.close_other_tabs(group_id, tab_idx));
        }
        _ => {}
    }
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

        // Fill bar background
        let bg_brush = CreateSolidBrush(COLORREF(pal.bar_bg));
        FillRect(mem_dc, &rc, bg_brush);
        let _ = DeleteObject(bg_brush);

        // Bottom hairline border
        let border_pen = CreatePen(PS_SOLID, 1, COLORREF(pal.bar_border));
        let old_pen = SelectObject(mem_dc, border_pen);
        let _ = MoveToEx(mem_dc, 0, h - 1, None);
        let _ = LineTo(mem_dc, w, h - 1);
        SelectObject(mem_dc, old_pen);
        let _ = DeleteObject(border_pen);

        let font_h = -st.scale(13);
        let font_regular = CreateFontW(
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
        let font_bold = CreateFontW(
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

        SetBkMode(mem_dc, TRANSPARENT);
        let radius = st.scale(6);
        let accent_h = st.scale(2).max(2);
        let text_left_pad = st.scale(10);
        let text_right_gap = st.scale(4);

        // Draw tabs
        for (i, tab) in st.tabs.iter().enumerate() {
            let is_active = i == st.active_index;
            let is_hovered =
                matches!(st.hover, HitTarget::Tab(idx) | HitTarget::CloseBtn(idx) if idx == i);
            let is_close_hover = st.hover == HitTarget::CloseBtn(i);

            let tab_bg = if is_active {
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
                COLORREF(if is_active { pal.bar_border } else { tab_bg }),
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

            let old_font = SelectObject(mem_dc, if is_active { font_bold } else { font_regular });
            SetTextColor(
                mem_dc,
                COLORREF(if is_active {
                    pal.text_active
                } else {
                    pal.text_inactive
                }),
            );
            let mut text_rc = RECT {
                left: tab.rect.left + text_left_pad,
                top: tab.rect.top + st.scale(1),
                right: (tab.close_rect.left - text_right_gap).max(tab.rect.left + text_left_pad),
                bottom: tab.rect.bottom,
            };
            let mut wide: Vec<u16> = tab.title.encode_utf16().collect();
            let _ = DrawTextW(
                mem_dc,
                &mut wide,
                &mut text_rc,
                DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS,
            );
            SelectObject(mem_dc, old_font);

            if is_close_hover {
                let cb = CreateSolidBrush(COLORREF(pal.close_hover_bg));
                let cp = CreatePen(PS_SOLID, 1, COLORREF(pal.close_hover_bg));
                let pb = SelectObject(mem_dc, cb);
                let pp = SelectObject(mem_dc, cp);
                let _ = RoundRect(
                    mem_dc,
                    tab.close_rect.left,
                    tab.close_rect.top,
                    tab.close_rect.right,
                    tab.close_rect.bottom,
                    st.scale(4),
                    st.scale(4),
                );
                SelectObject(mem_dc, pb);
                SelectObject(mem_dc, pp);
                let _ = DeleteObject(cb);
                let _ = DeleteObject(cp);
            }

            let x_color = if is_close_hover {
                pal.close_hover_fg
            } else if is_active || is_hovered {
                pal.text_active
            } else {
                pal.text_inactive
            };
            let x_pen = CreatePen(PS_SOLID, st.scale(1).max(1), COLORREF(x_color));
            let old_xp = SelectObject(mem_dc, x_pen);
            let inset = st.scale(4);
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

        // Draw right-side window caption buttons: Minimize (—), Maximize/Restore (☐), Close (×)
        let stroke = st.scale(1).max(1);
        let glyph_half = st.scale(5);

        // 1. Minimize button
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

        // 2. Maximize / Restore button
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
            let ob = SelectObject(
                mem_dc,
                windows::Win32::Graphics::Gdi::GetStockObject(NULL_BRUSH),
            );
            if st.is_maximized {
                let off = st.scale(2);
                // Back square
                let _ = Rectangle(
                    mem_dc,
                    cx - glyph_half + off,
                    cy - glyph_half,
                    cx + glyph_half + off,
                    cy + glyph_half - off,
                );
                // Front square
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

        // 3. Close button (red background on hover)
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

        let _ = DeleteObject(font_regular);
        let _ = DeleteObject(font_bold);
    });

    let _ = BitBlt(hdc, 0, 0, w, h, mem_dc, 0, 0, SRCCOPY);
    SelectObject(mem_dc, old_bmp);
    let _ = DeleteObject(mem_bmp);
    let _ = DeleteDC(mem_dc);
    let _ = EndPaint(hwnd, &ps);
}
