use std::cell::RefCell;
use std::time::{Duration, Instant};
use windows::Win32::Foundation::{HWND, POINT, RECT};
use windows::Win32::Graphics::Gdi::{
    GetMonitorInfoW, MonitorFromPoint, MONITORINFO, MONITOR_DEFAULTTONEAREST,
};
use windows::Win32::UI::Input::KeyboardAndMouse::{GetAsyncKeyState, VK_LBUTTON};
use windows::Win32::UI::WindowsAndMessaging::{
    BeginDeferWindowPos, DeferWindowPos, EndDeferWindowPos, GetForegroundWindow, GetWindow,
    GetWindowRect, ShowWindow, GW_HWNDPREV, SWP_NOACTIVATE, SWP_NOSIZE, SWP_NOZORDER, SW_MINIMIZE,
};

use crate::office::{
    self, apply_outer_rect, fit_window_below_bar, fit_window_below_bar_on_work_area,
    get_clean_title, get_monitor_work_area, get_monitor_work_area_for_point, get_outer_rect,
    get_visible_rect, get_window_dpi, is_valid_office_window, is_window_alive,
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

pub struct PendingGeometry {
    pub hwnd: HWND,
    pub rect: RECT,
    pub is_pseudo_maximized: bool,
    pub expires_at: Instant,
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
    /// Enforces expected geometry for ~500ms after a new/renamed Office window opens,
    /// preventing Office's async phase-2 startup resize from shrinking or jumping the window!
    pub pending_geometry: Option<PendingGeometry>,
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
            pending_geometry: None,
        }
    }

    pub fn active_hwnd(&self) -> Option<HWND> {
        self.tabs.get(self.active_index).map(|t| t.hwnd)
    }

    pub fn find_tab(&self, hwnd: HWND) -> Option<usize> {
        self.tabs.iter().position(|t| t.hwnd == hwnd)
    }
}

pub struct PendingRename {
    pub app: OfficeApp,
    pub group_id: usize,
    pub tab_index: usize,
    pub target_rect: Option<RECT>,
    pub is_pseudo_maximized: bool,
    pub saved_normal_rect: Option<RECT>,
    pub expires_at: Instant,
}

pub struct TabManager {
    pub groups: Vec<TabGroup>,
    next_group_id: usize,
    pub pending_rename: Option<PendingRename>,
    /// Remembers the last monitor work area used by each OfficeApp (Word/Excel/PPT)
    /// so reopening an app or opening additional files stays on Monitor 1 / Monitor 2!
    last_app_work_area: [Option<RECT>; 3],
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
            pending_rename: None,
            last_app_work_area: [None, None, None],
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
    fn app_slot(app: OfficeApp) -> usize {
        match app {
            OfficeApp::Word => 0,
            OfficeApp::Excel => 1,
            OfficeApp::PowerPoint => 2,
        }
    }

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

    pub fn tab_info(&self, group_id: usize, tab_idx: usize) -> Option<(OfficeApp, HWND, String)> {
        let pos = self.group_pos(group_id)?;
        let g = &self.groups[pos];
        let tab = g.tabs.get(tab_idx)?;
        Some((g.app, tab.hwnd, tab.title.clone()))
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

        // 3. Self-heal visibility, Z-order, stuck drag flag, or drifted geometry (0% idle CPU!)
        let lmb_down = unsafe { GetAsyncKeyState(VK_LBUTTON.0 as i32) } < 0;
        let ids: Vec<usize> = self.groups.iter().map(|g| g.id).collect();
        for gid in ids {
            if let Some(pos) = self.group_pos(gid) {
                // Auto-clear stuck `is_moving_sizing` if Windows missed EVENT_SYSTEM_MOVESIZEEND
                if self.groups[pos].is_moving_sizing && !lmb_down {
                    self.groups[pos].is_moving_sizing = false;
                }
                if self.groups[pos].is_moving_sizing {
                    continue;
                }
                let active = self.groups[pos].active_hwnd();
                let bar_hwnd = self.groups[pos].tab_bar.hwnd();
                let last_bar = self.groups[pos].last_bar_rect;
                if let Some(active) = active {
                    let bar_vis = is_window_visible(bar_hwnd);
                    let should_vis = is_window_alive(active)
                        && is_window_visible(active)
                        && !is_window_minimized(active)
                        && !is_window_offscreen(active);

                    if bar_vis != should_vis {
                        self.update_tab_bar(gid, true, true);
                        continue;
                    }

                    if should_vis {
                        // Self-heal if Office drifted up over the tab bar or tab bar drifted off position
                        let drifted = get_visible_rect(active).is_some_and(|vr| {
                            let dpi = get_window_dpi(active);
                            let bh = ((30 * dpi) / 96).max(24) as i32;
                            let work = get_monitor_work_area(active);
                            vr.top < work.top + bh
                                || (vr.left - last_bar.left).abs() > 2
                                || ((vr.top - bh) - last_bar.top).abs() > 2
                                || ((vr.right - vr.left) - (last_bar.right - last_bar.left)).abs()
                                    > 2
                        });
                        if drifted {
                            self.update_tab_bar(gid, true, true);
                        } else {
                            // Self-heal Z-order if another window or Excel buried the tab bar
                            let above_ok = unsafe { GetWindow(active, GW_HWNDPREV) }
                                .map(|prev| prev == bar_hwnd)
                                .unwrap_or(false);
                            if !above_ok {
                                sync_bar_z_order(bar_hwnd, active, true);
                            }
                        }
                    }
                }
            }
        }
    }

    pub fn begin_rename(&mut self, group_id: usize, tab_idx: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let app = self.groups[pos].app;
        let is_pseudo_maximized = self.groups[pos].is_pseudo_maximized;
        let saved_normal_rect = self.groups[pos].saved_normal_rect;
        let rect = self.groups[pos]
            .active_hwnd()
            .and_then(get_outer_rect)
            .filter(|r| r.left > -10000 && r.top > -10000)
            .or(self.groups[pos].last_window_rect);
        self.pending_rename = Some(PendingRename {
            app,
            group_id,
            tab_index: tab_idx,
            target_rect: rect,
            is_pseudo_maximized,
            saved_normal_rect,
            expires_at: Instant::now() + Duration::from_secs(20),
        });
    }

    pub fn on_window_discovered(&mut self, hwnd: HWND, app: OfficeApp) {
        if self.internal_switching || self.find_owner_group(hwnd).is_some() {
            return;
        }
        let title = get_clean_title(hwnd, app);

        // Check if this newly opened window is the result of a smooth in-place Rename!
        let matched_rename = self
            .pending_rename
            .as_ref()
            .is_some_and(|pr| pr.app == app && Instant::now() <= pr.expires_at);
        let rename_info = if matched_rename {
            self.pending_rename.take()
        } else {
            None
        };

        let gid = if let Some(ref ri) = rename_info {
            if self.group_pos(ri.group_id).is_some() {
                ri.group_id
            } else {
                self.alloc_group(app)
            }
        } else {
            match self.find_default_group_for_app(app) {
                Some(id) => id,
                None => self.alloc_group(app),
            }
        };

        let is_brand_new_group = self
            .group_pos(gid)
            .is_some_and(|p| self.groups[p].tabs.is_empty());

        let (prev_active, inherited_rect, inherited_max, inherited_saved_norm, inherited_work) =
            if let Some(p) = self.group_pos(gid) {
                let g = &self.groups[p];
                let prev = g.active_hwnd();
                let rect = prev
                    .and_then(get_outer_rect)
                    .filter(|r| r.left > -10000 && r.top > -10000)
                    .or(g.last_window_rect);
                let work = prev
                    .filter(|&h| is_window_alive(h) && !is_window_offscreen(h))
                    .map(get_monitor_work_area)
                    .or_else(|| {
                        rect.map(|r| {
                            get_monitor_work_area_for_point(POINT {
                                x: (r.left + r.right) / 2,
                                y: (r.top + r.bottom) / 2,
                            })
                        })
                    })
                    .or(self.last_app_work_area[Self::app_slot(app)]);
                (prev, rect, g.is_pseudo_maximized, g.saved_normal_rect, work)
            } else {
                (
                    None,
                    None,
                    false,
                    None,
                    self.last_app_work_area[Self::app_slot(app)],
                )
            };

        let target_rect = rename_info
            .as_ref()
            .and_then(|ri| ri.target_rect)
            .or(inherited_rect);
        // Default first window of a brand-new group to maximized below tab bar,
        // and preserve maximized state when adding tabs to an existing group!
        let target_max = if let Some(ref ri) = rename_info {
            ri.is_pseudo_maximized
        } else if is_brand_new_group {
            true
        } else {
            inherited_max
        };
        let target_saved_norm = rename_info
            .as_ref()
            .and_then(|ri| ri.saved_normal_rect)
            .or(inherited_saved_norm);
        let target_work = rename_info
            .as_ref()
            .and_then(|ri| ri.target_rect)
            .map(|r| {
                get_monitor_work_area_for_point(POINT {
                    x: (r.left + r.right) / 2,
                    y: (r.top + r.bottom) / 2,
                })
            })
            .or(inherited_work)
            .unwrap_or_else(|| get_monitor_work_area(hwnd));

        self.internal_switching = true;
        if target_max {
            // Fit pixel-flush below the tab bar ON THE GROUP'S MONITOR (Monitor 1 or Monitor 2)!
            fit_window_below_bar_on_work_area(hwnd, target_work);
        } else if let Some(r) = target_rect {
            apply_outer_rect(hwnd, r);
        } else if let Some(prev) = prev_active {
            if prev != hwnd && is_window_alive(prev) && is_window_visible(prev) {
                sync_window_placement(prev, hwnd);
            }
        }
        if let Some(prev) = prev_active {
            if prev != hwnd && is_window_alive(prev) && is_window_visible(prev) {
                park_window_offscreen(prev);
            }
        }

        let effective_rect = if target_max {
            get_outer_rect(hwnd)
                .filter(|r| r.left > -10000 && r.top > -10000)
                .or(target_rect)
        } else {
            target_rect
        };

        if let Some(pos) = self.group_pos(gid) {
            let g = &mut self.groups[pos];
            g.is_pseudo_maximized = target_max;
            if g.saved_normal_rect.is_none() {
                g.saved_normal_rect = target_saved_norm;
            }
            if let Some(r) = effective_rect {
                g.last_window_rect = Some(r);
                // Guard for 1200ms against Office's async phase-2 startup self-resize / cascade!
                g.pending_geometry = Some(PendingGeometry {
                    hwnd,
                    rect: r,
                    is_pseudo_maximized: target_max,
                    expires_at: Instant::now() + Duration::from_millis(1200),
                });
            }
            if let Some(ref ri) = rename_info {
                let insert_at = ri.tab_index.min(g.tabs.len());
                g.tabs.insert(insert_at, TabItem { hwnd, title });
                g.active_index = insert_at;
            } else {
                g.tabs.push(TabItem { hwnd, title });
                g.active_index = g.tabs.len() - 1;
            }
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

        let is_renaming_this_group = self
            .pending_rename
            .as_ref()
            .is_some_and(|pr| pr.group_id == gid && Instant::now() <= pr.expires_at);

        let next_hwnd = g.active_hwnd();
        if was_active && !is_renaming_this_group {
            if let Some(next_h) = next_hwnd {
                self.internal_switching = true;
                if let Some(r) = fallback_rect {
                    apply_outer_rect(next_h, r);
                }
                show_and_activate(next_h);
                self.internal_switching = false;
            }
        }
        if !is_renaming_this_group {
            self.update_tab_bar(gid, true, true);
        }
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
            g.pending_geometry = None;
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
        let pos = self.groups.iter().position(|g| g.active_hwnd() == Some(hwnd));
        let Some(pos) = pos else {
            return;
        };

        // If a brand-new or renamed Office window tries to self-resize during its async phase-2 startup,
        // immediately re-enforce our expected geometry so it NEVER shrinks or jumps!
        let enforce_info = self.groups[pos].pending_geometry.as_ref().and_then(|pg| {
            if pg.hwnd == hwnd && Instant::now() <= pg.expires_at && !self.groups[pos].is_moving_sizing {
                Some((pg.rect, pg.is_pseudo_maximized))
            } else {
                None
            }
        });
        if let Some((expected_rect, expected_max)) = enforce_info {
            let drifted = get_outer_rect(hwnd).is_some_and(|cur| {
                (cur.left - expected_rect.left).abs() > 4
                    || (cur.top - expected_rect.top).abs() > 4
                    || (cur.right - expected_rect.right).abs() > 4
                    || (cur.bottom - expected_rect.bottom).abs() > 4
            }) || is_window_maximized(hwnd);
            if drifted {
                let gid = self.groups[pos].id;
                self.internal_switching = true;
                apply_outer_rect(hwnd, expected_rect);
                self.groups[pos].is_pseudo_maximized = expected_max;
                self.internal_switching = false;
                self.update_tab_bar(gid, true, false);
                return;
            }
        } else if self.groups[pos].pending_geometry.is_some() {
            self.groups[pos].pending_geometry = None;
        }

        // Zero-allocation fast path: during drags, only query visible bounds + DPI and move bar (x, y).
        // No String clones, no sync_tabs, no monitor/registry queries, no CPU repaints!
        let Some(vis_rect) = get_visible_rect(hwnd) else {
            return;
        };
        if vis_rect.left <= -10000 || vis_rect.top <= -10000 {
            return;
        }

        let dpi = get_window_dpi(hwnd);
        let bar_height = ((30 * dpi) / 96).max(24) as i32;
        let work_area = get_monitor_work_area(hwnd);
        let new_x = vis_rect.left;
        let new_y = vis_rect.top - bar_height;
        let new_w = vis_rect.right - vis_rect.left;
        let new_h = bar_height;

        // If Office moved above the tab-bar headroom (e.g. snapped/restored to y=0) while not dragging,
        // fall through to `update_tab_bar` so Office is pushed down cleanly instead of putting the bar at y=-30!
        if !self.groups[pos].is_moving_sizing && new_y < work_area.top {
            let gid = self.groups[pos].id;
            self.update_tab_bar(gid, true, true);
            return;
        }

        let g = &mut self.groups[pos];
        let old_w = g.last_bar_rect.right - g.last_bar_rect.left;
        let old_h = g.last_bar_rect.bottom - g.last_bar_rect.top;

        if new_w == old_w && new_h == old_h && dpi == g.last_dpi && is_window_visible(g.tab_bar.hwnd()) {
            let clamped_y = new_y.max(work_area.top);
            if new_x != g.last_bar_rect.left || clamped_y != g.last_bar_rect.top {
                g.last_bar_rect = RECT {
                    left: new_x,
                    top: clamped_y,
                    right: new_x + new_w,
                    bottom: clamped_y + new_h,
                };
                g.tab_bar.move_pos_only(new_x, clamped_y);
            }
        } else {
            // Width, height, or DPI changed (e.g. crossed onto Monitor 2 or resized) -> full update once
            let gid = g.id;
            self.update_tab_bar(gid, true, true);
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

    pub fn reorder_tab(&mut self, group_id: usize, from_idx: usize, insert_slot: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let g = &mut self.groups[pos];
        let len = g.tabs.len();
        if from_idx >= len || insert_slot > len {
            return;
        }
        // Dropping right before or right after the same tab is a no-op
        if insert_slot == from_idx || insert_slot == from_idx + 1 {
            return;
        }
        let target_idx = if insert_slot > from_idx {
            insert_slot - 1
        } else {
            insert_slot
        };
        let item = g.tabs.remove(from_idx);
        g.tabs.insert(target_idx, item);

        if g.active_index == from_idx {
            g.active_index = target_idx;
        } else if from_idx < g.active_index && target_idx >= g.active_index {
            g.active_index -= 1;
        } else if from_idx > g.active_index && target_idx <= g.active_index {
            g.active_index += 1;
        }

        g.tab_bar
            .sync_tabs(&g.tabs, g.active_index, g.is_pseudo_maximized);
        g.tab_bar.repaint();
    }

    /// Finds another tab bar of the SAME `OfficeApp` currently under `screen_pt`.
    pub fn find_merge_target_bar(&self, src_group_id: usize, screen_pt: POINT) -> Option<(usize, HWND)> {
        let src_pos = self.group_pos(src_group_id)?;
        let src_app = self.groups[src_pos].app;
        self.groups
            .iter()
            .find(|g| {
                g.id != src_group_id
                    && g.app == src_app
                    && screen_pt.x >= g.last_bar_rect.left
                    && screen_pt.x <= g.last_bar_rect.right
                    && screen_pt.y >= g.last_bar_rect.top - 10
                    && screen_pt.y <= g.last_bar_rect.bottom + 10
            })
            .map(|g| (g.id, g.tab_bar.hwnd()))
    }

    /// Moves a single tab from `src_group_id` into `dst_group_id` at `insert_slot`.
    pub fn move_tab_to_group(
        &mut self,
        src_group_id: usize,
        tab_idx: usize,
        dst_group_id: usize,
        insert_slot: usize,
    ) {
        if src_group_id == dst_group_id {
            self.reorder_tab(src_group_id, tab_idx, insert_slot);
            return;
        }
        let Some(src_pos) = self.group_pos(src_group_id) else {
            return;
        };
        if tab_idx >= self.groups[src_pos].tabs.len() {
            return;
        }
        let was_src_active = self.groups[src_pos].active_index == tab_idx;
        let src_old_rect = self.groups[src_pos].last_window_rect;
        let item = self.groups[src_pos].tabs.remove(tab_idx);

        if tab_idx < self.groups[src_pos].active_index {
            self.groups[src_pos].active_index -= 1;
        } else if !self.groups[src_pos].tabs.is_empty()
            && self.groups[src_pos].active_index >= self.groups[src_pos].tabs.len()
        {
            self.groups[src_pos].active_index = self.groups[src_pos].tabs.len() - 1;
        }
        let src_remaining = self.groups[src_pos].active_hwnd();

        let Some(dst_pos) = self.group_pos(dst_group_id) else {
            return;
        };
        let dst_old_active = self.groups[dst_pos].active_hwnd();
        let dst_rect = dst_old_active
            .and_then(get_outer_rect)
            .filter(|r| r.left > -10000 && r.top > -10000)
            .or(self.groups[dst_pos].last_window_rect);

        self.internal_switching = true;
        if was_src_active {
            if let Some(rem) = src_remaining {
                if let Some(r) = src_old_rect {
                    apply_outer_rect(rem, r);
                }
                show_and_activate(rem);
            }
        }
        if let Some(old_dst) = dst_old_active {
            park_window_offscreen(old_dst);
        }
        if let Some(r) = dst_rect {
            apply_outer_rect(item.hwnd, r);
        }
        show_and_activate(item.hwnd);

        let slot = insert_slot.min(self.groups[dst_pos].tabs.len());
        self.groups[dst_pos].tabs.insert(slot, item);
        self.groups[dst_pos].active_index = slot;
        self.internal_switching = false;

        self.remove_empty_groups();
        if self.group_pos(src_group_id).is_some() {
            self.update_tab_bar(src_group_id, true, true);
        }
        self.update_tab_bar(dst_group_id, true, true);
    }

    /// Detaches a tab out of `group_id` into a brand-new independent window group positioned
    /// at `cursor_screen`.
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
            ng.pending_geometry = Some(PendingGeometry {
                hwnd: item.hwnd,
                rect: detached_rect,
                is_pseudo_maximized: false,
                expires_at: Instant::now() + Duration::from_millis(500),
            });
        }

        self.internal_switching = true;
        // Restore remaining tab in old group WITHOUT stealing foreground focus from the newly detached tab!
        if was_active {
            if let Some(rem) = remaining_active {
                if let Some(r) = old_rect {
                    apply_outer_rect(rem, r);
                }
            }
        }
        // Place and activate ONLY the newly detached tab at the cursor
        apply_outer_rect(item.hwnd, detached_rect);
        show_and_activate(item.hwnd);
        self.internal_switching = false;

        self.update_tab_bar(group_id, true, true);
        self.update_tab_bar(new_gid, true, true);

        // Guarantee the newly detached tab bar is immediately visible & above the detached window
        if let Some(npos) = self.group_pos(new_gid) {
            let bar_hwnd = self.groups[npos].tab_bar.hwnd();
            if !bar_hwnd.is_invalid() {
                sync_bar_z_order(bar_hwnd, item.hwnd, true);
                self.groups[npos].tab_bar.repaint();
            }
            return Some((new_gid, bar_hwnd));
        }
        None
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

    pub fn new_tab_in_group(&mut self, group_id: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        if let Some(active) = self.groups[pos].active_hwnd() {
            // Move this group to the end so the newly created Office window joins THIS group
            if pos + 1 < self.groups.len() {
                let grp = self.groups.remove(pos);
                self.groups.push(grp);
            }
            office::send_ctrl_n(active);
        }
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

    pub fn close_other_tabs_keep_active(&mut self, group_id: usize) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let keep_idx = self.groups[pos].active_index;
        let fallback = self.groups[pos].last_window_rect;
        let others: Vec<HWND> = self.groups[pos]
            .tabs
            .iter()
            .enumerate()
            .filter(|(i, _)| *i != keep_idx)
            .map(|(_, t)| t.hwnd)
            .collect();
        for h in &others {
            if is_window_offscreen(*h) {
                restore_window_to_rect(*h, fallback);
            }
        }
        for h in others {
            office::close_office_window(h);
        }
    }

    /// Moves BOTH the active Office window AND its tab bar in a SINGLE atomic DWM frame
    /// via `DeferWindowPos` (zero allocations, zero repaints, zero 1-frame lag, never sticky!).
    pub fn drag_active_window_by(&mut self, group_id: usize, dx: i32, dy: i32, cursor_pt: POINT) {
        let Some(pos) = self.group_pos(group_id) else {
            return;
        };
        let Some(active) = self.groups[pos].active_hwnd() else {
            return;
        };
        if !is_window_alive(active) || is_window_minimized(active) {
            return;
        }

        // If dragging a pseudo-maximized window, smoothly un-maximize it centered under cursor first
        if self.groups[pos].is_pseudo_maximized {
            self.groups[pos].is_pseudo_maximized = false;
            if let Some(nr) = self.groups[pos].saved_normal_rect {
                let w = (nr.right - nr.left).max(600);
                let h = (nr.bottom - nr.top).max(400);
                let new_r = RECT {
                    left: cursor_pt.x - w / 2,
                    top: cursor_pt.y,
                    right: cursor_pt.x - w / 2 + w,
                    bottom: cursor_pt.y + h,
                };
                self.internal_switching = true;
                apply_outer_rect(active, new_r);
                self.internal_switching = false;
                self.update_tab_bar(group_id, true, false);
                return;
            }
        }

        let bar_hwnd = self.groups[pos].tab_bar.hwnd();
        let new_bar_x = self.groups[pos].last_bar_rect.left + dx;
        let new_bar_y = self.groups[pos].last_bar_rect.top + dy;
        let bar_w = self.groups[pos].last_bar_rect.right - self.groups[pos].last_bar_rect.left;
        let bar_h = self.groups[pos].last_bar_rect.bottom - self.groups[pos].last_bar_rect.top;

        let mut win_r = RECT::default();
        if unsafe { GetWindowRect(active, &mut win_r) }.is_err() {
            return;
        }

        self.internal_switching = true;
        unsafe {
            if let Ok(hdwp) = BeginDeferWindowPos(2) {
                let flags = SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE;
                let hdwp = DeferWindowPos(
                    hdwp,
                    active,
                    HWND::default(),
                    win_r.left + dx,
                    win_r.top + dy,
                    0,
                    0,
                    flags,
                )
                .unwrap_or(hdwp);
                let hdwp = if !bar_hwnd.is_invalid() {
                    DeferWindowPos(
                        hdwp,
                        bar_hwnd,
                        HWND::default(),
                        new_bar_x,
                        new_bar_y,
                        0,
                        0,
                        flags,
                    )
                    .unwrap_or(hdwp)
                } else {
                    hdwp
                };
                let _ = EndDeferWindowPos(hdwp);
            }
        }
        self.groups[pos].last_bar_rect = RECT {
            left: new_bar_x,
            top: new_bar_y,
            right: new_bar_x + bar_w,
            bottom: new_bar_y + bar_h,
        };
        self.internal_switching = false;
    }

    pub fn finish_window_drag(&mut self, group_id: usize) {
        self.update_tab_bar(group_id, false, true);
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

        if is_window_maximized(active) || (self.groups[pos].is_pseudo_maximized && !self.groups[pos].is_moving_sizing) {
            if is_window_maximized(active) && !self.groups[pos].is_pseudo_maximized {
                if let Some(prev_r) = self.groups[pos].last_window_rect {
                    self.groups[pos].saved_normal_rect = Some(prev_r);
                }
            }
            self.groups[pos].is_pseudo_maximized = true;
            let needs_refit = is_window_maximized(active)
                || get_visible_rect(active).is_none_or(|vr| {
                    (vr.left - work_area.left).abs() > 2
                        || (vr.top - (work_area.top + bar_height)).abs() > 2
                        || (vr.right - work_area.right).abs() > 2
                });
            if needs_refit {
                let prev_guard = self.internal_switching;
                self.internal_switching = true;
                fit_window_below_bar(active, bar_height);
                self.internal_switching = prev_guard;
            }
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

        let app_slot = Self::app_slot(self.groups[pos].app);
        self.last_app_work_area[app_slot] = Some(work_area);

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
