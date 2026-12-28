use std::cell::RefCell;
use windows::Win32::Foundation::{HWND, POINT, RECT};
use windows::Win32::Graphics::Gdi::{
    GetMonitorInfoW, MonitorFromPoint, MONITORINFO, MONITOR_DEFAULTTONEAREST,
};
use windows::Win32::UI::WindowsAndMessaging::{
    GetForegroundWindow, GetWindowRect, SetWindowPos, ShowWindow, SWP_NOACTIVATE, SWP_NOSIZE,
    SWP_NOZORDER, SW_MINIMIZE,
};

use crate::office::{
    self, apply_outer_rect, fit_window_below_bar, get_clean_title, get_monitor_work_area,
    get_outer_rect, get_visible_rect, get_window_dpi, is_valid_office_window, is_window_alive,
    is_window_maximized, is_window_minimized, is_window_offscreen, is_window_visible,
    park_window_offscreen, restore_window_to_rect, show_and_activate, sync_bar_z_order,
    sync_window_placement, OfficeApp,
};
use crate::tab_bar::TabBarWindow;

#[derive(Debug, Clone)]
pub struct TabItem {
    pub hwnd: HWND,
    pub title: String,
}

pub struct TabGroup {
    pub id: usize,
    pub app: OfficeApp,
    pub tabs: Vec<TabItem>,
    pub active_index: usize,
    pub tab_bar: TabBarWindow,
    pub is_moving_sizing: bool,
    pub is_pseudo_maximized: bool,
    pub saved_normal_rect: Option<RECT>,
    pub last_bar_rect: RECT,
    pub last_window_rect: Option<RECT>,
    pub last_dpi: u32,
}

impl TabGroup {
    pub fn new(id: usize, app: OfficeApp) -> Self {
        Self {
            id,
            app,
            tabs: Vec::new(),
            active_index: 0,
            tab_bar: TabBarWindow::new(id, app),
            is_moving_sizing: false,
            is_pseudo_maximized: false,
            saved_normal_rect: None,
            last_bar_rect: RECT::default(),
            last_window_rect: None,
            last_dpi: 96,
        }
    }

    pub fn active_hwnd(&self) -> Option<HWND> {
        self.tabs.get(self.active_index).map(|t| t.hwnd)
    }

    pub fn find_tab(&self, hwnd: HWND) -> Option<usize> {
        self.tabs.iter().position(|t| t.hwnd == hwnd)
    }
}

pub struct TabManager {
    pub groups: Vec<TabGroup>,
    next_group_id: usize,
    /// Guard to avoid reacting to our own ShowWindow/SetWindowPos transitions
    pub internal_switching: bool,
}

thread_local! {
    static MANAGER: RefCell<Option<TabManager>> = const { RefCell::new(None) };
}

pub fn init_manager() {
    MANAGER.with(|m| {
        let mut mgr = TabManager {
            groups: Vec::new(),
            next_group_id: 1,
            internal_switching: false,
        };
        mgr.initial_scan();
        *m.borrow_mut() = Some(mgr);
    });
}

pub fn with_manager<F, R>(f: F) -> Option<R>
where
    F: FnOnce(&mut TabManager) -> R,
{
    MANAGER.with(|m| {
        m.try_borrow_mut()
            .ok()
            .and_then(|mut guard| guard.as_mut().map(f))
    })
}

pub fn restore_all_and_cleanup() {
    with_manager(|mgr| {
        mgr.restore_all_office_windows();
        for g in &mut mgr.groups {
            g.tab_bar.destroy();
        }
        mgr.groups.clear();
    });
}

impl TabManager {
    fn alloc_group(&mut self, app: OfficeApp) -> usize {
        let id = self.next_group_id;
        self.next_group_id += 1;
        self.groups.push(TabGroup::new(id, app));
        id
    }

    fn group_pos(&self, group_id: usize) -> Option<usize> {
        self.groups.iter().position(|g| g.id == group_id)
    }

    fn find_owner_group(&self, hwnd: HWND) -> Option<(usize, usize)> {
        for g in &self.groups {
            if let Some(tab_idx) = g.find_tab(hwnd) {
                return Some((g.id, tab_idx));
            }
        }
        None
    }

    fn find_default_group_for_app(&self, app: OfficeApp) -> Option<usize> {
        // Prefer the last (most recently active) group for this app
        self.groups.iter().rev().find(|g| g.app == app).map(|g| g.id)
    }

    fn remove_empty_groups(&mut self) {
        let mut i = 0;
        while i < self.groups.len() {
            if self.groups[i].tabs.is_empty() {
                self.groups[i].tab_bar.destroy();
                self.groups.remove(i);
            } else {
                i += 1;
            }
        }
    }

    pub fn initial_scan(&mut self) {
        let fg = unsafe { GetForegroundWindow() };
        let windows = office::enumerate_visible_office_windows();

        for (hwnd, app) in windows {
            if self.find_owner_group(hwnd).is_some() {
                continue;
            }
            let title = get_clean_title(hwnd, app);
            let gid = match self.find_default_group_for_app(app) {
                Some(id) => id,
                None => self.alloc_group(app),
            };
            if let Some(pos) = self.group_pos(gid) {
                let g = &mut self.groups[pos];
                g.tabs.push(TabItem { hwnd, title });
                if hwnd == fg {
                    g.active_index = g.tabs.len() - 1;
                }
            }
        }

        self.internal_switching = true;
        let ids: Vec<usize> = self.groups.iter().map(|g| g.id).collect();
        for gid in ids {
            let to_park: Vec<HWND> = if let Some(pos) = self.group_pos(gid) {
                let g = &self.groups[pos];
                if g.tabs.len() > 1 {
                    g.tabs
                        .iter()
                        .enumerate()
                        .filter(|(i, _)| *i != g.active_index)
                        .map(|(_, t)| t.hwnd)
                        .collect()
                } else {
                    Vec::new()
                }
            } else {
                Vec::new()
            };
            for h in to_park {
                park_window_offscreen(h);
            }
            self.update_tab_bar(gid, true, true);
        }
        self.internal_switching = false;
    }

    pub fn restore_all_office_windows(&mut self) {
        self.internal_switching = true;
        for g in &self.groups {
            let fallback = g.last_window_rect;
            for t in &g.tabs {
                restore_window_to_rect(t.hwnd, fallback);
            }
        }
        self.internal_switching = false;
    }

    pub fn tab_counts(&self) -> (usize, usize, usize) {
        let mut w = 0;
        let mut e = 0;
        let mut p = 0;
        for g in &self.groups {
            match g.app {
                OfficeApp::Word => w += g.tabs.len(),
                OfficeApp::Excel => e += g.tabs.len(),
                OfficeApp::PowerPoint => p += g.tabs.len(),
            }
        }
        (w, e, p)
    }

    pub fn group_info_for_close(&self, group_id: usize) -> Option<(usize, String)> {
        let pos = self.group_pos(group_id)?;
        let g = &self.groups[pos];
        let title = g
            .tabs
            .get(g.active_index)
            .map(|t| t.title.clone())
            .unwrap_or_default();
        Some((g.tabs.len(), title))
    }

    pub fn periodic_sync(&mut self) {
        if self.internal_switching {
            return;
        }

        // 1. Prune dead HWNDs
        let ids: Vec<usize> = self.groups.iter().map(|g| g.id).collect();
        for gid in ids {
            let mut changed = false;
            let mut needs_reveal: Option<(HWND, Option<RECT>)> = None;
            if let Some(pos) = self.group_pos(gid) {
                let g = &mut self.groups[pos];
                let old_active = g.active_hwnd();
                let old_len = g.tabs.len();
                g.tabs.retain(|t| is_window_alive(t.hwnd));
                if g.tabs.len() != old_len {
                    changed = true;
                    if g.tabs.is_empty() {
                        g.active_index = 0;
                    } else if let Some(oa) = old_active {
                        if let Some(p) = g.find_tab(oa) {
                            g.active_index = p;
                        } else {
                            g.active_index = g.active_index.min(g.tabs.len() - 1);
                            if let Some(next_h) = g.active_hwnd() {
                                needs_reveal = Some((next_h, g.last_window_rect));
                            }
                        }
                    } else {
                        g.active_index = 0;
                    }
                }
            }
            if let Some((next_h, fallback)) = needs_reveal {
                self.internal_switching = true;
                if let Some(r) = fallback {
                    apply_outer_rect(next_h, r);
                }
                show_and_activate(next_h);
                self.internal_switching = false;
            }
            if changed {
                self.update_tab_bar(gid, true, true);
            }
        }
        self.remove_empty_groups();

        // 2. Discover any visible Office window not yet tracked
        let visible = office::enumerate_visible_office_windows();
        for (hwnd, app) in visible {
            if self.find_owner_group(hwnd).is_none() {
                self.on_window_discovered(hwnd, app);
            }
        }

        // 3. Keep bar geometry/titles fresh if not actively dragging
        let ids: Vec<usize> = self.groups.iter().map(|g| g.id).collect();
        for gid in ids {
            if let Some(pos) = self.group_pos(gid) {
                if !self.groups[pos].is_moving_sizing {
                    self.update_tab_bar(gid, false, false);
                }
            }
        }
    }

    pub fn on_window_discovered(&mut self, hwnd: HWND, app: OfficeApp) {
        if self.internal_switching || self.find_owner_group(hwnd).is_some() {
            return;
        }
        let title = get_clean_title(hwnd, app);
        let gid = match self.find_default_group_for_app(app) {
            Some(id) => id,
            None => self.alloc_group(app),
        };

        let prev_active = self
            .group_pos(gid)
            .and_then(|p| self.groups[p].active_hwnd());

        self.internal_switching = true;
        if let Some(prev) = prev_active {
            if prev != hwnd && is_window_alive(prev) && is_window_visible(prev) {
                sync_window_placement(prev, hwnd);
                park_window_offscreen(prev);
            }
        }

        if let Some(pos) = self.group_pos(gid) {
            let g = &mut self.groups[pos];
            g.tabs.push(TabItem { hwnd, title });
            g.active_index = g.tabs.len() - 1;
        }
        self.internal_switching = false;

        self.update_tab_bar(gid, true, true);
    }

    pub fn on_window_destroyed(&mut self, hwnd: HWND) {
        let Some((gid, idx)) = self.find_owner_group(hwnd) else {
            return;
        };
        let Some(pos) = self.group_pos(gid) else {
            return;
        };

        let was_active = self.groups[pos].active_index == idx;
        let fallback_rect = self.groups[pos].last_window_rect;
        let g = &mut self.groups[pos];
        g.tabs.remove(idx);

        if g.tabs.is_empty() {
            g.active_index = 0;
            g.is_moving_sizing = false;
            self.remove_empty_groups();
            return;
        }

        if idx < g.active_index {
            g.active_index -= 1;
        } else if g.active_index >= g.tabs.len() {
            g.active_index = g.tabs.len() - 1;
        }

        let next_hwnd = g.active_hwnd();
        if was_active {
            if let Some(next_h) = next_hwnd {
                self.internal_switching = true;
                if let Some(r) = fallback_rect {
                    apply_outer_rect(next_h, r);
                }
                show_and_activate(next_h);
                self.internal_switching = false;
            }
        }
        self.update_tab_bar(gid, true, true);
    }

    pub fn on_title_changed(&mut self, hwnd: HWND) {
        let Some((gid, idx)) = self.find_owner_group(hwnd) else {
            return;
        };
        let Some(pos) = self.group_pos(gid) else {
            return;
        };
        let app = self.groups[pos].app;
        let new_title = get_clean_title(hwnd, app);
        let g = &mut self.groups[pos];
        if g.tabs[idx].title != new_title {
            g.tabs[idx].title = new_title;
            g.tab_bar
                .sync_tabs(&g.tabs, g.active_index, g.is_pseudo_maximized);
            g.tab_bar.repaint();
        }
    }

    pub fn on_foreground_changed(&mut self, hwnd: HWND) {
        if self.internal_switching {
            return;
        }
        for g in &self.groups {
            if g.tab_bar.hwnd() == hwnd {
                return;
            }
        }

        if let Some(app) = is_valid_office_window(hwnd, true) {
            if let Some((gid, idx)) = self.find_owner_group(hwnd) {
                // Move this group to the end so newly opened files join the most recently used group
                if let Some(pos) = self.group_pos(gid) {
                    if pos + 1 < self.groups.len() {
                        let grp = self.groups.remove(pos);
                        self.groups.push(grp);
                    }
                }
                if let Some(pos) = self.group_pos(gid) {
                    if self.groups[pos].active_index != idx {
                        self.switch_to_tab(gid, idx);
                        return;
                    }
                }
            } else {
                self.on_window_discovered(hwnd, app);
                return;
            }
        }

        let ids: Vec<usize> = self.groups.iter().map(|g| g.id).collect();
        for gid in ids {
            self.update_tab_bar(gid, false, true);
        }
    }

    pub fn on_move_size_start(&mut self, hwnd: HWND) {
        if let Some(g) = self.groups.iter_mut().find(|g| g.active_hwnd() == Some(hwnd)) {
            g.is_moving_sizing = true;
            g.is_pseudo_maximized = false;
        }
    }

    pub fn on_move_size_end(&mut self, hwnd: HWND) {
        let gid = self
            .groups
            .iter()
            .find(|g| g.active_hwnd() == Some(hwnd))
            .map(|g| g.id);
        if let Some(gid) = gid {
            if let Some(pos) = self.group_pos(gid) {
                self.groups[pos].is_moving_sizing = false;
            }
            self.update_tab_bar(gid, true, true);
        }
    }

    pub fn on_location_changed(&mut self, hwnd: HWND) {
        if self.internal_switching {
            return;
        }
        let gid = self
            .groups
            .iter()
            .find(|g| g.active_hwnd() == Some(hwnd))
            .map(|g| g.id);
        if let Some(gid) = gid {
            self.update_tab_bar(gid, false, false);
        }
    }

    pub fn on_minimize_start(&mut self, hwnd: HWND) {
        if let Some(g) = self.groups.iter_mut().find(|g| g.active_hwnd() == Some(hwnd)) {
            g.tab_bar.hide();
        }
    }

    pub fn on_minimize_end(&mut self, hwnd: HWND) {
        let gid = self
            .groups
            .iter()
            .find(|g| g.active_hwnd() == Some(hwnd))
            .map(|g| g.id);
        if let Some(gid) = gid {
            self.update_tab_bar(gid, true, true);
        }
    }

    pub fn switch_to_tab(&mut self, group_id: usize, new_index: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        if new_index >= self.groups[pos].tabs.len() {
            return;
        }
        let old_hwnd = self.groups[pos].active_hwnd();
        let new_hwnd = self.groups[pos].tabs[new_index].hwnd;
        let fallback = self.groups[pos].last_window_rect;

        if !is_window_alive(new_hwnd) {
            self.on_window_destroyed(new_hwnd);
            return;
        }

        self.internal_switching = true;
        if let Some(old) = old_hwnd {
            if old != new_hwnd && is_window_alive(old) {
                let target_rect = get_outer_rect(old)
                    .filter(|r| r.left > -10000 && r.top > -10000)
                    .or(fallback);
                if let Some(r) = target_rect {
                    apply_outer_rect(new_hwnd, r);
                } else {
                    sync_window_placement(old, new_hwnd);
                }
                show_and_activate(new_hwnd);
                park_window_offscreen(old);
            } else {
                if is_window_offscreen(new_hwnd) {
                    if let Some(r) = fallback {
                        apply_outer_rect(new_hwnd, r);
                    }
                }
                show_and_activate(new_hwnd);
            }
        } else {
            if is_window_offscreen(new_hwnd) {
                if let Some(r) = fallback {
                    apply_outer_rect(new_hwnd, r);
                }
            }
            show_and_activate(new_hwnd);
        }

        if let Some(pos) = self.group_pos(group_id) {
            self.groups[pos].active_index = new_index;
        }
        self.internal_switching = false;

        self.update_tab_bar(group_id, true, true);
    }

    pub fn reorder_tab(&mut self, group_id: usize, from_idx: usize, to_idx: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let g = &mut self.groups[pos];
        if from_idx >= g.tabs.len() || to_idx >= g.tabs.len() || from_idx == to_idx {
            return;
        }
        let item = g.tabs.remove(from_idx);
        g.tabs.insert(to_idx, item);

        if g.active_index == from_idx {
            g.active_index = to_idx;
        } else if from_idx < g.active_index && to_idx >= g.active_index {
            g.active_index -= 1;
        } else if from_idx > g.active_index && to_idx <= g.active_index {
            g.active_index += 1;
        }

        g.tab_bar
            .sync_tabs(&g.tabs, g.active_index, g.is_pseudo_maximized);
        g.tab_bar.repaint();
    }

    /// Detaches a tab out of `group_id` into a brand-new independent window group positioned
    /// right under `cursor_screen`, returning the new group's tab bar HWND so dragging can continue seamlessly!
    pub fn detach_tab(
        &mut self,
        group_id: usize,
        tab_idx: usize,
        cursor_screen: POINT,
    ) -> Option<(usize, HWND)> {
        let pos = self.group_pos(group_id)?;
        if self.groups[pos].tabs.len() < 2 || tab_idx >= self.groups[pos].tabs.len() {
            return None;
        }

        let app = self.groups[pos].app;
        let was_active = self.groups[pos].active_index == tab_idx;
        let old_rect = self.groups[pos].last_window_rect;
        let saved_norm = self.groups[pos].saved_normal_rect;

        let item = self.groups[pos].tabs.remove(tab_idx);
        if tab_idx < self.groups[pos].active_index {
            self.groups[pos].active_index -= 1;
        } else if self.groups[pos].active_index >= self.groups[pos].tabs.len() {
            self.groups[pos].active_index = self.groups[pos].tabs.len() - 1;
        }
        let remaining_active = self.groups[pos].active_hwnd();

        // Compute a comfortable size for the newly detached window
        let monitor_work = unsafe {
            let hmon = MonitorFromPoint(cursor_screen, MONITOR_DEFAULTTONEAREST);
            let mut mi = MONITORINFO {
                cbSize: std::mem::size_of::<MONITORINFO>() as u32,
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
        };

        let (w, h) = if let Some(nr) = saved_norm {
            ((nr.right - nr.left).max(600), (nr.bottom - nr.top).max(400))
        } else {
            let mw = monitor_work.right - monitor_work.left;
            let mh = monitor_work.bottom - monitor_work.top;
            (((mw * 70) / 100).max(640), ((mh * 75) / 100).max(450))
        };

        let new_left = cursor_screen.x - w / 2;
        let new_top = (cursor_screen.y + 8).max(monitor_work.top + 32);
        let detached_rect = RECT {
            left: new_left,
            top: new_top,
            right: new_left + w,
            bottom: new_top + h,
        };

        // Create the new group for the detached tab
        let new_gid = self.alloc_group(app);
        if let Some(npos) = self.group_pos(new_gid) {
            let ng = &mut self.groups[npos];
            ng.tabs.push(item.clone());
            ng.active_index = 0;
            ng.last_window_rect = Some(detached_rect);
            ng.is_pseudo_maximized = false;
        }

        self.internal_switching = true;
        // Reveal remaining tab in old group if we detached the active tab
        if was_active {
            if let Some(rem) = remaining_active {
                if let Some(r) = old_rect {
                    apply_outer_rect(rem, r);
                }
                show_and_activate(rem);
            }
        }
        // Place and activate the detached tab at the cursor
        apply_outer_rect(item.hwnd, detached_rect);
        show_and_activate(item.hwnd);
        self.internal_switching = false;

        self.update_tab_bar(group_id, true, true);
        self.update_tab_bar(new_gid, true, true);

        let new_bar_hwnd = self
            .group_pos(new_gid)
            .map(|p| self.groups[p].tab_bar.hwnd())?;
        Some((new_gid, new_bar_hwnd))
    }

    /// If a tab bar drag ends directly over another tab bar of the SAME OfficeApp,
    /// merge `src_group_id`'s tabs into `dst_group_id` (just like re-docking a Chrome tab!).
    pub fn try_merge_group_at_point(&mut self, src_group_id: usize, screen_pt: POINT) -> bool {
        let Some(src_pos) = self.group_pos(src_group_id) else {
            return false;
        };
        let src_app = self.groups[src_pos].app;

        let target_gid = self
            .groups
            .iter()
            .find(|g| {
                g.id != src_group_id
                    && g.app == src_app
                    && screen_pt.x >= g.last_bar_rect.left
                    && screen_pt.x <= g.last_bar_rect.right
                    && screen_pt.y >= g.last_bar_rect.top - 12
                    && screen_pt.y <= g.last_bar_rect.bottom + 12
            })
            .map(|g| g.id);

        let Some(dst_gid) = target_gid else {
            return false;
        };

        let Some(src_pos) = self.group_pos(src_group_id) else {
            return false;
        };
        let mut src_group = self.groups.remove(src_pos);
        src_group.tab_bar.destroy();

        let src_active_hwnd = src_group.active_hwnd();
        let moved_tabs = src_group.tabs;

        let Some(dst_pos) = self.group_pos(dst_gid) else {
            return false;
        };
        let dst_old_active = self.groups[dst_pos].active_hwnd();
        let dst_rect = dst_old_active
            .and_then(get_outer_rect)
            .filter(|r| r.left > -10000 && r.top > -10000)
            .or(self.groups[dst_pos].last_window_rect);

        self.internal_switching = true;
        if let Some(old_dst) = dst_old_active {
            park_window_offscreen(old_dst);
        }
        let mut new_active_idx = self.groups[dst_pos].tabs.len();
        for tab in moved_tabs {
            let is_src_active = Some(tab.hwnd) == src_active_hwnd;
            let idx = self.groups[dst_pos].tabs.len();
            if is_src_active {
                new_active_idx = idx;
                if let Some(r) = dst_rect {
                    apply_outer_rect(tab.hwnd, r);
                }
                show_and_activate(tab.hwnd);
            } else {
                park_window_offscreen(tab.hwnd);
            }
            self.groups[dst_pos].tabs.push(tab);
        }
        self.groups[dst_pos].active_index = new_active_idx;
        self.internal_switching = false;

        self.update_tab_bar(dst_gid, true, true);
        true
    }

    pub fn minimize_group(&mut self, group_id: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        if let Some(active) = self.groups[pos].active_hwnd() {
            self.groups[pos].tab_bar.hide();
            unsafe {
                let _ = ShowWindow(active, SW_MINIMIZE);
            }
        }
    }

    pub fn toggle_maximize_group(&mut self, group_id: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let Some(active) = self.groups[pos].active_hwnd() else {
            return;
        };
        if !is_window_alive(active) {
            return;
        }

        let is_max = self.groups[pos].is_pseudo_maximized || is_window_maximized(active);
        let dpi = get_window_dpi(active);
        let bar_height = ((30 * dpi) / 96).max(24) as i32;

        self.internal_switching = true;
        if is_max {
            // Restore to saved normal rect (or a sensible default centered size)
            let restore_rect = self.groups[pos].saved_normal_rect.unwrap_or_else(|| {
                let work = get_monitor_work_area(active);
                let w = ((work.right - work.left) * 75) / 100;
                let h = ((work.bottom - work.top) * 75) / 100;
                let l = work.left + (work.right - work.left - w) / 2;
                let t = work.top + bar_height + 20;
                RECT {
                    left: l,
                    top: t,
                    right: l + w,
                    bottom: t + h,
                }
            });
            self.groups[pos].is_pseudo_maximized = false;
            apply_outer_rect(active, restore_rect);
        } else {
            // Save current normal rect before pseudo-maximizing
            if let Some(cur) = get_outer_rect(active) {
                if cur.left > -10000 && cur.top > -10000 {
                    self.groups[pos].saved_normal_rect = Some(cur);
                }
            }
            self.groups[pos].is_pseudo_maximized = true;
            fit_window_below_bar(active, bar_height);
        }
        self.internal_switching = false;

        self.update_tab_bar(group_id, true, true);
    }

    pub fn close_tab(&mut self, group_id: usize, index: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let hwnd = match self.groups[pos].tabs.get(index) {
            Some(t) => t.hwnd,
            None => return,
        };
        if self.groups[pos].active_index != index {
            self.switch_to_tab(group_id, index);
        }
        office::close_office_window(hwnd);
    }

    pub fn close_active_tab(&mut self, group_id: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let idx = self.groups[pos].active_index;
        self.close_tab(group_id, idx);
    }

    pub fn close_all_tabs(&mut self, group_id: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let all: Vec<HWND> = self.groups[pos].tabs.iter().map(|t| t.hwnd).collect();
        let fallback = self.groups[pos].last_window_rect;
        // Restore any off-screen tabs before closing so Save dialogs appear on-screen
        for h in &all {
            if is_window_offscreen(*h) {
                restore_window_to_rect(*h, fallback);
            }
        }
        for h in all {
            office::close_office_window(h);
        }
    }

    pub fn close_other_tabs(&mut self, group_id: usize, keep_index: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        if keep_index >= self.groups[pos].tabs.len() {
            return;
        }
        if self.groups[pos].active_index != keep_index {
            self.switch_to_tab(group_id, keep_index);
        }
        let others: Vec<HWND> = self.groups[pos]
            .tabs
            .iter()
            .enumerate()
            .filter(|(i, _)| *i != keep_index)
            .map(|(_, t)| t.hwnd)
            .collect();
        for h in others {
            office::close_office_window(h);
        }
    }

    /// Dragging the empty space of a tab bar moves its active Office window smoothly!
    pub fn drag_active_window_by(&mut self, group_id: usize, dx: i32, dy: i32) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let Some(active) = self.groups[pos].active_hwnd() else {
            return;
        };
        if !is_window_alive(active) || is_window_minimized(active) {
            return;
        }
        // If dragging a pseudo-maximized window, un-maximize it to normal size first (like Chrome!)
        if self.groups[pos].is_pseudo_maximized {
            self.groups[pos].is_pseudo_maximized = false;
            if let Some(nr) = self.groups[pos].saved_normal_rect {
                let w = nr.right - nr.left;
                let h = nr.bottom - nr.top;
                let mut cur = RECT::default();
                if unsafe { GetWindowRect(active, &mut cur) }.is_ok() {
                    let new_r = RECT {
                        left: cur.left + dx,
                        top: cur.top + dy,
                        right: cur.left + dx + w,
                        bottom: cur.top + dy + h,
                    };
                    self.internal_switching = true;
                    apply_outer_rect(active, new_r);
                    self.internal_switching = false;
                    self.update_tab_bar(group_id, true, false);
                    return;
                }
            }
        }
        unsafe {
            let mut r = RECT::default();
            if GetWindowRect(active, &mut r).is_ok() {
                let _ = SetWindowPos(
                    active,
                    HWND::default(),
                    r.left + dx,
                    r.top + dy,
                    0,
                    0,
                    SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE,
                );
            }
        }
        self.update_tab_bar(group_id, false, false);
    }

    pub fn update_tab_bar(&mut self, group_id: usize, force_repaint: bool, sync_z: bool) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let Some(active) = self.groups[pos].active_hwnd() else {
            self.groups[pos].tab_bar.hide();
            return;
        };

        if !is_window_alive(active)
            || !is_window_visible(active)
            || is_window_minimized(active)
            || is_window_offscreen(active)
        {
            self.groups[pos].tab_bar.hide();
            return;
        }

        let dpi = get_window_dpi(active);
        let bar_height = ((30 * dpi) / 96).max(24) as i32;
        let work_area = get_monitor_work_area(active);

        if is_window_maximized(active) {
            if !self.groups[pos].is_pseudo_maximized {
                if let Some(prev_r) = self.groups[pos].last_window_rect {
                    self.groups[pos].saved_normal_rect = Some(prev_r);
                }
            }
            self.groups[pos].is_pseudo_maximized = true;
            let prev_guard = self.internal_switching;
            self.internal_switching = true;
            fit_window_below_bar(active, bar_height);
            self.internal_switching = prev_guard;
        } else if !self.groups[pos].is_moving_sizing {
            if let Some(vr) = get_visible_rect(active) {
                if vr.top < work_area.top + bar_height {
                    if let Some(outer) = get_outer_rect(active) {
                        let shift = (work_area.top + bar_height) - vr.top;
                        let new_rect = RECT {
                            left: outer.left,
                            top: outer.top + shift,
                            right: outer.right,
                            bottom: (outer.bottom + shift).min(work_area.bottom + 12),
                        };
                        let prev_guard = self.internal_switching;
                        self.internal_switching = true;
                        apply_outer_rect(active, new_rect);
                        self.internal_switching = prev_guard;
                    }
                }
            }
        }

        let g = &mut self.groups[pos];
        if let Some(outer) = get_outer_rect(active) {
            if outer.left > -10000 && outer.top > -10000 {
                g.last_window_rect = Some(outer);
            }
        }

        let Some(vis_rect) = get_visible_rect(active) else {
            return;
        };

        let bar_top = (vis_rect.top - bar_height).max(work_area.top);
        let bar_rect = RECT {
            left: vis_rect.left,
            top: bar_top,
            right: vis_rect.right,
            bottom: bar_top + bar_height,
        };

        let old_w = g.last_bar_rect.right - g.last_bar_rect.left;
        let old_h = g.last_bar_rect.bottom - g.last_bar_rect.top;
        let new_w = bar_rect.right - bar_rect.left;
        let new_h = bar_rect.bottom - bar_rect.top;

        let pos_changed = bar_rect.left != g.last_bar_rect.left
            || bar_rect.top != g.last_bar_rect.top
            || new_w != old_w
            || new_h != old_h;
        let size_or_dpi_changed = new_w != old_w || new_h != old_h || dpi != g.last_dpi;

        g.last_bar_rect = bar_rect;
        g.last_dpi = dpi;

        g.tab_bar.ensure_created();
        g.tab_bar.set_dpi(dpi);
        g.tab_bar
            .sync_tabs(&g.tabs, g.active_index, g.is_pseudo_maximized);

        let was_visible = is_window_visible(g.tab_bar.hwnd());
        if pos_changed || !was_visible {
            g.tab_bar.move_to(bar_rect, !was_visible);
        }
        if sync_z || !was_visible {
            sync_bar_z_order(g.tab_bar.hwnd(), active, true);
        }
        if force_repaint || size_or_dpi_changed || !was_visible {
            g.tab_bar.repaint();
        }
    }
}
