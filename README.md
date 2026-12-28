<div align="center">
  <img src="assets/icon_preview.png" alt="OfficeTab RS Logo" width="110" />
  <h1>OfficeTab RS</h1>
  <p><strong>Ultra-lightweight native tab manager for Microsoft Word, Excel &amp; PowerPoint on Windows — built with pure Rust + Win32 API.</strong></p>

  <p>
    <strong>English</strong> &nbsp;|&nbsp; <a href="README.vi.md">Tiếng Việt</a>
  </p>

  <p>
    <img src="https://img.shields.io/badge/Language-Rust-orange?style=flat-square&logo=rust" alt="Rust" />
    <img src="https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-0078D6?style=flat-square&logo=windows" alt="Windows" />
    <img src="https://img.shields.io/badge/Binary-~445%20KB-2EA043?style=flat-square" alt="Size" />
    <img src="https://img.shields.io/badge/RAM-~2--4%20MB-1F6FEB?style=flat-square" alt="RAM" />
    <img src="https://img.shields.io/badge/DPI-Per--Monitor%20V2-8957E5?style=flat-square" alt="DPI" />
    <img src="https://img.shields.io/badge/i18n-EN%20%2F%20VI-0969DA?style=flat-square" alt="Bilingual" />
  </p>
</div>

---

## Why OfficeTab RS?

Traditional Microsoft Office tab add-ins inject directly into Office's UI thread (COM Add-in), which frequently causes **stuttering, lag, or layout glitches** when dragging windows across **dual-monitor setups** (especially with mixed resolutions or DPI scaling).

**OfficeTab RS** runs as a standalone, ultra-lightweight Win32 process (~445 KB executable, ~2–4 MB RAM, 0% idle CPU):
- **No `SetParent` hacks:** Never breaks Office's Ribbon, right-click menus, or drag-and-drop.
- **Zero UI obstruction:** When maximized, Office windows automatically shift down by `30px` so the tab bar sits cleanly at the very top edge — keeping `AutoSave`, `Save`, `Undo/Redo`, and `Search` 100% accessible.
- **Butter-smooth multi-monitor dragging:** Built with `Per-Monitor DPI Awareness V2`, atomic single-frame window + tab bar movement (`DeferWindowPos`), and zero-allocation hot paths.

---

## Features

| Category | Details |
| :--- | :--- |
| **Per-App Tab Grouping** | Automatically groups **Word** (`OpusApp`), **Excel** (`XLMAIN`), and **PowerPoint** (`PPTFrameClass`) into dedicated tab bars with signature accent colors (Blue / Green / Orange-Red). |
| **Browser-Like Drag & Drop** | • **Drag horizontally on a tab:** reorder tabs with a crisp drop-insertion indicator.<br>• **Drag vertically out of the tab bar:** detach into a new standalone window (ideal for moving to Monitor 2).<br>• **Drop onto another tab bar of the same app:** merge into the exact indicated slot.<br>• **Drag empty tab bar space:** move the entire window smoothly. |
| **Inline Rename & Open Folder** | Active tab displays two crisp vector icons right next to `×`:<br>• **Folder (`📁`):** Opens Windows Explorer with the file highlighted.<br>• **Pencil (`✎`):** Rename the file **directly inline on the tab** (`Enter` to save, `Esc` to cancel).<br>• Full support for both local files and **OneDrive / SharePoint** synced documents (including Unicode filenames). |
| **New Tab & Smart Closing** | • **`+` button** after the last tab: instantly creates a new blank document (`Ctrl+N`).<br>• **`▾` button** next to Minimize: **Close current tab** / **Close other tabs**.<br>• Window **`×`** button: prompts whether to close **all tabs** or **only the active tab** when multiple tabs are open. |
| **Polished Visuals** | • Long filenames use **middle ellipsis (`...`)** so both the beginning and trailing version/date remain readable.<br>• Hover **tooltips** display full filenames and button labels.<br>• Automatically follows Windows **Dark / Light Mode**. |
| **System Tray & Bilingual UI** | Clean tray menu with **Start with Windows**, 1-click **English ↔ Tiếng Việt** language switcher (persisted in Registry), and safe **Exit** (always restores all Office windows on exit or crash). |

---

## Quick Start

1. Run `office_tab.exe` (runs quietly in the **System Tray** with no console window).
2. Open **Word / Excel / PowerPoint** files as usual — the tab bar automatically docks above each app window.
3. Handy shortcuts & gestures:
   - **Click a tab:** switch documents instantly.
   - **Middle-click a tab / click `×`:** safely close that file (Office still prompts to save unsaved changes).
   - **Double-click empty tab bar space:** toggle Maximize / Restore.
   - **Right-click System Tray icon:** toggle **Start with Windows**, switch **EN / VI**, or **Exit**.

---

## Project Structure

```text
office_tab/
├── Cargo.toml           # `windows` 0.58 features & release size optimization (LTO, strip, opt-level = "s")
├── build.rs             # Compiles & embeds multi-size app icon via `windres`
├── assets/
│   ├── app.ico          # Multi-resolution 16×16 → 256×256 icon for .exe & System Tray
│   ├── app.rc           # Windows resource script
│   └── icon_preview.png # High-res icon preview
└── src/
    ├── main.rs          # Entry point, Per-Monitor DPI v2, Single-Instance Mutex, WinEvent hooks
    ├── office.rs        # Office window detection, DWM bounds, Z-order sync, SendInput (Ctrl+N)
    ├── manager.rs       # Multi-group management, tear-off/merge, geometry guard & DeferWindowPos
    ├── tab_bar.rs       # Double-buffered GDI tab bar, middle-ellipsis, tooltip, ghost drag preview
    ├── file_ops.rs      # Windows ROT lookup (Local & OneDrive), Explorer reveal, inline tab rename
    ├── i18n.rs          # Bilingual English / Vietnamese strings (persisted in HKCU Registry)
    └── tray.rs          # System Tray host, Windows autostart toggle & language switcher
```

---

## Build from Source

**Prerequisites:**
- [Rust toolchain](https://rustup.rs/) (`x86_64-pc-windows-gnu`)
- `windres` (bundled with MinGW / WinLibs) to embed the application icon

```powershell
git clone https://github.com/phampetro/office_tab.git
cd office_tab
cargo build --release
```

The compiled executable will be at: `target\release\office_tab.exe`.
