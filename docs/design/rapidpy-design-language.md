# RapidPy Design Language v2

**Status:** Design specification (no code changes in this milestone)  
**Scope:** Shared PySide6 UI architecture (`RapidPy/rapidpy_common/`) and all 18 RapidPy desktop apps driving the 2G SQUID rock magnetometer.  
**References:**
- Existing RapidPy theme & safety infrastructure: `RapidPy/rapidpy_common/glass.py`, `RapidPy/rapidpy_common/ui.py`, `RapidPy/rapidpy_common/palette.py`, `RapidPy/rapidpy_common/safety_ui.py`, `RapidPy/rapidpy_common/dense_plot.py`, `RapidPy/rapidpy_common/flow_layout.py`.
- Built & tested workspace reference implementation: `RapidPy/adwin_comms/adwin_comms/workspace.py` and `RapidPy/adwin_comms/adwin_comms/app.py` (tested in `RapidPy/rapid_main/tests/test_adwin_dock_layout.py` and `test_adwin_control_tabs.py`).
- External design reference (structural inspiration only, read-only): GrainAtlas (`grainatlas_ref/ui/src/`) — borrow spatial discipline, quiet chrome, and keyboard ergonomics; **never** borrow its blue/cool-slate palette.

---

## 1. Design Principles

RapidPy v2 adopts the **spatial discipline, quiet chrome, keyboard ergonomics, and deterministic card workspace** piloted in `adwin_comms/workspace.py` (informed by GrainAtlas) while **preserving RAPID's warm maroon-and-parchment identity** and enforcing **non-negotiable safety rules for live physical hardware**.

### 1.1 What We Borrow from GrainAtlas & the `adwin_comms` Reference Implementation
1. **Tighter geometry, less visual bloat.** Use `8px–16px` radii (`radius_md = 8px`, `radius_card = 16px`), `32px` standard control heights, and `44px` single-row headers instead of RapidPy v1's `20–24px` card corners, `14px` pill buttons, and `200px+` stacked header bands.
2. **Cards with explicit headers, painted grips, and collapse controls.** Already built and tested in `adwin_comms/workspace.py`: every rearrangeable card has a `38px` header (`40px` collapsed card height including 1px top/bottom card borders) with a painted 2×3 Braille-dot grip, left-aligned title, optional compact header actions, and optically centered vector collapse chevrons.
3. **Hairline splitters with generous hit targets.** Built in `adwin_comms/workspace.py:34-104` as `Divider(QSlider)`: a `10px` interactive gutter paints a quiet `2px` hairline at rest that lights up in maroon accent on hover/focus/drag, with keyboard `Arrow` / `Shift+Arrow` / `Home` and double-click reset support.
4. **Collapsible side rail instead of abrupt tab-mode cliffs.** Built in `adwin_comms/workspace.py:12,287-292` as a `36px` left rail (`RAIL = 36`). Operators hide configuration panels during live runs without losing window context.
5. **Segmented controls & side tabs over raw `QGroupBox` stacks.** Group mutually exclusive view modes in crisp segmented bars (`grainatlas_ref/ui/src/lib/ui/SegmentedControl.svelte`) and partition multi-section control columns with vertical side tabs (`adwin_comms/app.py` `#sideTabs`) instead of endlessly scrolling `QGroupBox` stacks.
6. **Consistent keyboard access & focus rings.** High-contrast `2px` focus borders on every interactive widget, `Esc` cancels drags/popovers/dialogs cleanly, and every drag action has a keyboard equivalent.
7. **One shared token stylesheet, zero per-app theme drift.** Today RapidPy apps carry ~4,000+ lines of copy-pasted per-app QSS (`CHANGER_GLASS_QSS` 430 lines, `DATA_VIEWER_GLASS_QSS` 357 lines, `AF_TUNER_QSS` + `_HISTORY_VIEW_QSS` 600 lines, `vrm_logger` 6 parallel themes, `_ADWIN_COMMS_QSS` 207 lines). v2 moves all shared surfaces, controls, chips, tables, and cards into `rapidpy_common`.

### 1.2 What Stays Unmistakably RAPID (Anti-Drift Rule)
- **Brand colour theme:** Maroon primary accent (`#7A0219`, dark `#4C0010`), California Gold highlight (`#FDB515` for accents, focus rings on solid dark buttons, progress gradient ends, and indicators — never bare yellow text or yellow plot strokes on light backgrounds), Deep Teal secondary (`#0F766E`), warm rose-charcoal ink (`#241C1E`), warm muted taupe (`#5F5154`).
- **Warm glass backdrop:** `GlassBackdrop` (`glass.py:46-86`) with its warm parchment gradient (`#FBF4EA -> #F1E4DC -> #E4DCE4`) and soft radial maroon `(122, 2, 25, 70)`, gold `(253, 181, 21, 92)` & `(253, 181, 21, 46)`, and teal `(15, 118, 110, 52)` fields stays intact.
- **Explicit anti-drift prohibition:** Never introduce GrainAtlas's cool blue accent (`#2F6FDE`), electric royal blue (`#2563EB`), cool blue-gray wallpaper (`#EEF2F8`, `#C9DBFF`), or cool slate inks (`#17202E`, `#556172`, `#7D8899`).
- **Typography stack:** `SF Pro Text` -> `Avenir Next` -> `Segoe UI` (sans, `10pt`), `Consolas` / `Cascadia Mono` (mono), as established in `ui.py:332-337` and `glass.py:158`.
- **Single-window Windows station ergonomics:** Standard Windows window chrome, `Fusion` base style, and native Qt accessibility — retiring experimental macOS traffic-light chrome in `rapid_main`.

### 1.3 Safety-First Rules for Instrument UIs (Non-Negotiable)
A magnetometer, AF degausser, vacuum lift, and 4-axis motor stage can damage samples, coils, or quartz sample rods if controls disappear or misreport state. Every RapidPy app MUST obey these seven rules:

1. **Pinned Safety & Status Zone.** The window's top stack — `GlassHeader` (with its hardware-state `status_chip`), `SafetyBanner` (`safety_ui.py:11`), any active interlock warning banner (e.g., `relayWiringWarning`, `#benchInterlock`), and the `TelemetryStrip` (live safety metrics + `Stop` / `Halt` / `Recover Outputs Off`) — sits **outside** `CardWorkspace` and outside every `QScrollArea`. It is **never collapsible, never closable, never movable, never hidden at narrow widths, and never scrolled off-screen**.
2. **Always-Visible Stop & Recover.** Any app that energizes coils, drives DAC/DIO outputs, moves motors, or runs >2 s hardware loops MUST pin a `Stop` / `Halt` button and (where applicable) a `Recover Outputs Off` action in the pinned top zone. Moving `Stop` inside a closable dock (as in `vrm_logger`'s `umn_soft` design) or burying `Recover` inside a scrolled card (as in `af_tuner` Card 5) is forbidden.
3. **Word + Colour Hardware-State Chips.** State chips MUST render an explicit word/phrase (`Idle`, `Connected`, `Armed`, `Energized`, `Fault`, `SIMULATED`) plus semantic colour (`set_status_chip`). Never rely on colour alone, never hide `header.status_chip` on hardware apps, never infer status by parsing hex strings (`af_clip_test._color_to_status_level`), and never overwrite the header status chip with raw console log lines (`dc_motor_control._log`).
4. **Explicit `SIMULATED` / `No-Comm` Isolation.** Simulated or bench-mock sessions MUST display a distinct `simulated` status chip (`SIMULATED — No Hardware`) in the header so an operator can never mistake simulated readings for a live SQUID or energized coil.
5. **Legible Disabled & Refused States.** No stylesheet rule may hide, wash out, or visually disguise `:disabled` or refused (`[refused="true"]` / `[invalid="true"]`) states. Disabled buttons (especially `#safetyStop` and `#safetyRecover`) MUST stay clearly readable with dashed borders and muted fill (matching `adwin_comms/app.py:308-335`) so operators can distinguish "control present but inactive" from "control enabled". Refused hardware inputs (such as `DriveVoltageSpinBox` over-limit entries) MUST render an unambiguous red border + error-tinted fill alongside an explicit text warning.
6. **Zero Shadow Effects on Live Plots.** Never apply `QGraphicsDropShadowEffect` (`glass.apply_glass_shadow` or `ui.apply_card_shadow`) to any `pg.PlotWidget`, `pg.GraphicsLayoutWidget`, `StageScene`, `VerticalProfileWidget`, `WebcamWidget`, or any ancestor container of a live plot. Cards use outline-only painting in `CardWorkspace.paintEvent` (`adwin_comms/workspace.py:388-397`).
7. **Non-Blocking Safety Flows, Verified Closeout & Arming Interlocks.** Hardware probes, sweeps, and closeouts MUST run off the Qt GUI thread (`LifecycleRunner` / worker threads) so `Stop` and `Cancel` remain responsive. Closeout MUST use `CloseoutGuard` + `ask_close_unverified` (`safety_ui.py:89-172`) with `Cancel` as default and escape button. Bench output tools (`usb234_output_test`, relay toggles, AF firing) keep outputs disabled until an explicit arming interlock is checked, and highlight the energized channel/state in solid high-contrast fill.

---

## 2. Design Tokens

All tokens live in `RapidPy/rapidpy_common/tokens.py` as a frozen dataclass `RapidTokens` (singleton `TOKENS`). `GLASS` in `glass.py` and `MAROON`/`GOLD`/`NEUTRAL_BG`/`CARD_BG`/`TEXT` in `palette.py` stay intact as backward-compatible views; new code and shared QSS read from `TOKENS`. No migrated app may hardcode palette hexes in QSS or Python paint code.

### 2.1 Colour Tokens (Light Warm-Parchment Theme — Single Required Theme for Round 1)

| `RapidTokens` Field | Type | Value | Usage |
|---|---|---|---|
| `bg` | `str` | `#F3EEE2` | Opaque fallback window/dialog base (`palette.py:3`) |
| `wallpaper_stops` | `tuple[str, str, str]` | `("#FBF4EA", "#F1E4DC", "#E4DCE4")` | Diagonal warm parchment base painted by `GlassBackdrop` (`glass.py:74-76`) |
| `accent` | `str` | `#7A0219` | Primary CTAs, active indicators, active splitter, focus borders (`MAROON`) |
| `accent_hover` | `str` | `#920523` | Primary CTA hover |
| `accent_pressed` | `str` | `#4C0010` | Primary CTA pressed (`GLASS.maroon_dark`) |
| `accent_contrast` | `str` | `#FFFDF9` | Text/icons on solid `accent` fill (contrast 10.6:1) |
| `accent_soft` | `str` | `rgba(122, 2, 25, 0.11)` | Selected segmented item, table row selection, drop zone tint |
| `highlight` | `str` | `#FDB515` | California Gold: focus border on solid dark/red buttons, progress gradient end, overview region brush (`GLASS.gold`; never bare text or line stroke on light bg) |
| `secondary` | `str` | `#0F766E` | Deep Teal: secondary plot trace, passive info accent (`GLASS.teal`) |
| `glass` | `str` | `rgba(255, 253, 250, 0.62)` | Standard glass card (`#workspaceCard`, `#telemetryStrip`) |
| `glass_strong` | `str` | `rgba(255, 253, 250, 0.84)` | `GlassHeader`, inputs, segmented track, active side-tab, table header |
| `panel_opaque` | `str` | `#FFFDF9` | Modal dialogs, menus, tooltips, opaque plot canvas, table viewport |
| `glass_border` | `str` | `rgba(255, 255, 255, 0.86)` | Outer frosted card top/side highlight border |
| `glass_edge` | `str` | `rgba(76, 0, 16, 0.14)` | Warm bottom rim on cards & buttons |
| `hairline` | `str` | `rgba(46, 27, 32, 0.13)` | Card header dividers, table gridlines, input borders |
| `divider_idle` | `str` | `rgba(60, 34, 40, 0.16)` | `HairlineDivider` resting track (`QColor(60, 34, 40, 40)`, matching `workspace.py:69`) |
| `card_shadow_rgba` | `tuple[int, int, int, int]` | `(70, 27, 37, 10)` | Painted 3-ring card outline shadow (`widths=(10, 6, 3)`, `dy=+2`, matching `workspace.py:394-397`) |
| `row_hover` | `str` | `rgba(122, 2, 25, 0.06)` | Table row, side-tab, segmented item, and icon-button hover |
| `press` | `str` | `rgba(46, 27, 32, 0.08)` | Control active/pressed tint |
| `text` | `str` | `#241C1E` | Primary labels, values, inputs (`GLASS.ink`, contrast 14.5:1 on `#FFFDF9`) |
| `text_muted` | `str` | `#5F5154` | Subtitles, form labels, axis labels, table headers (`GLASS.muted`, contrast 6.9:1 on `#FFFDF9`, ≥4.5:1 on `glass`) |
| `text_faint` | `str` | `#7A6A6E` | Non-text affordances (grip dots) and placeholders ONLY — never body/status text |
| `focus_ring` | `str` | `rgba(122, 2, 25, 0.85)` | `2px` focus border on light controls |
| `focus_ring_on_solid` | `str` | `#FDB515` | `2px` focus border on solid maroon/red buttons (`#accent`, `#safetyRecover`, `#danger-solid`) |
| `status_neutral` | `StatusStyle` | fg `#493B3E` / bg `rgba(255, 253, 250, 0.72)` / bd `rgba(73, 59, 62, 0.26)` | Idle, disconnected |
| `status_info` | `StatusStyle` | fg `#115E59` / bg `rgba(240, 253, 250, 0.90)` / bd `rgba(15, 118, 110, 0.38)` | Informational banner (`GlassBanner(level="info")`) — Deep Teal, **never blue** |
| `status_ready` | `StatusStyle` | fg `#14532D` / bg `rgba(220, 252, 231, 0.88)` / bd `rgba(21, 128, 61, 0.44)` | Connected, outputs verified off, passed |
| `status_active` | `StatusStyle` | fg `#713F12` / bg `rgba(254, 243, 199, 0.92)` / bd `rgba(180, 120, 4, 0.50)` | Running, moving, sampling |
| `status_warning` | `StatusStyle` | fg `#7C2D12` / bg `rgba(255, 237, 213, 0.94)` / bd `rgba(180, 83, 9, 0.54)` | Interlock, caution, pending recovery, manual outputs held |
| `status_error` | `StatusStyle` | fg `#881318` / bg `rgba(254, 226, 226, 0.94)` / bd `rgba(185, 28, 28, 0.54)` | Fault, limit tripped, refused input, energized danger |
| `status_simulated` | `StatusStyle` | fg `#4C1D95` / bg `rgba(237, 233, 254, 0.92)` / bd `rgba(109, 40, 217, 0.46)` | No-Comm / Demo / Simulated hardware |
| `plot_bg` | `str` | `#FFFDF9` | Opaque warm plot canvas (`panel_opaque`) |
| `plot_grid` | `str` | `rgba(76, 0, 16, 0.14)` | Major plot gridlines (`alpha=0.14` in pyqtgraph) |
| `plot_pens` | `tuple[str, ...]` | `("#7A0219", "#0F766E", "#B45309", "#3B5BA9", "#6B21A8")` | High-contrast series pens preserving RAPID's `glass.py:38` palette (with `#B45309` amber-ochre replacing low-contrast yellow; muted `#3B5BA9` instead of GrainAtlas electric blue) |
| `console_bg` / `console_fg` | `str` / `str` | `#22191C` / `#FFF3D6` | Warm espresso log well (13.9:1 contrast); line formats: `console_dim="#BFAEA8"`, `console_ok="#86EFAC"`, `console_warn="#FDE68A"`, `console_err="#FCA5A5"` |

```python
# RapidPy/rapidpy_common/tokens.py
@dataclass(frozen=True)
class StatusStyle:
    fg: str
    bg: str
    border: str
```

### 2.2 Spacing, Radii, and Control Height Scales
Integer pixels for crisp 100% / 125% / 150% Windows DPI rendering, stored as integer fields on `RapidTokens`:

- **Spacing:** `space_1 = 4`, `space_2 = 6`, `space_3 = 8`, `space_4 = 10` (window outer margin & workspace `GAP`), `space_5 = 12` (card body padding), `space_6 = 16` (dialog padding).
- **Radii (replacing v1's `20–24px`):** `radius_xs = 4` (checkboxes, inline badges), `radius_sm = 6` (icon/chevron buttons, menu items, spin buttons), `radius_md = 8` (inputs, combos, spinboxes, standard buttons, segmented tracks, status chips, banners, console/table wells), `radius_lg = 12` (dialogs, nested `#card` sub-panels, `GlassHeader`, `TelemetryStrip`), `radius_card = 16` (top-level `#workspaceCard`; `DropOverlay` zones `14px`).
- **Control heights (always `min-height` on text-bearing controls, never `setFixedHeight(< 28)`):**
  - `header_min_height = 44` (single-row `GlassHeader`; grows gracefully up to `~52px` when a subtitle wraps)
  - `card_header_height = 38` (`HEADER = 40` including 1px top/bottom card borders, matching `adwin_comms/workspace.py:11,141`)
  - `telemetry_min_height = 40` (`TelemetryStrip`, grows gracefully at 125–150% DPI)
  - `control_height = 32` (`min-height: 30px` with vertical padding so standard buttons/inputs render `~32px` at 100% DPI and expand at 150% DPI)
  - `control_compact = 26` (`min-height: 24px` for compact inline actions; exact `26×26px` for vector-painted `Chevron` icon buttons)
  - `side_rail_width = 36` (`RAIL = 36`, matching `adwin_comms/workspace.py:12`)
  - `splitter_gutter = 10` (`GAP = 10`, painting a `2px` idle / `3px` active hairline)

### 2.3 Typography Scale
Base application font (`ui.py:332-337`): `SF Pro Text`, fallback `Avenir Next`, fallback `Segoe UI`, `10pt` (`~13px` at 96 DPI). Never apply global `-0.3pt`/`-0.4pt` font shrinking hacks (`gaussmeter_control`, `changer_xy_control`).

| Role | Size | Weight | Colour | Notes |
|---|---|---|---|---|
| `app_title` | `17px` | `700` | `accent` | Window title in `GlassHeader` |
| `card_title` | `14px` | `650` | `text` | `CardHeader` `#panelTitle` (matching `adwin_comms/app.py:232-236`) |
| `section_label` | `12px` | `650` | `accent` | Sub-section heading inside a card (`letter-spacing: 0.3px`) |
| `body` / `control` | `13px` | `400` / `550` | `text` | Inputs, labels, table cells, buttons (`550` on buttons) |
| `caption` / `hint` | `11.5px` | `400` | `text_muted` | Subtitles, plot interaction hints, field help (must wrap) |
| `chip` / `badge` | `11.5px` | `650` | semantic fg | Status chips, app badge (`letter-spacing: 0.3px`) |
| `mono` | `12px` | `400` | `text` / `console_fg` | `Consolas, "Cascadia Mono", monospace`; hex, paths, console |
| `kpi_value` | `14px` | `700` | `text` | Telemetry strip & KPI pills; **tabular numerals required** |
| `hero_reading` | `32px` | `700` | `accent` | Primary live readout (gaussmeter, susceptibility); tabular numerals |

*Tabular numerals in PySide6:* Use monospace (`Consolas`/`Cascadia Mono`) on numeric telemetry pills and live readouts (matching `adwin_comms/app.py:282,292`), or set `font.setFeature(QtGui.QFont.Tag("tnum"), 1)` when Qt ≥ 6.7 so digits never jitter horizontally during polling.

### 2.4 Focus Ring Specification (Valid PySide6 QSS & `QPainter`)
Qt Style Sheets do **not** support CSS `outline-offset` reliably on buttons; use explicit `2px` borders with `1px` padding compensation so widgets never jump on focus:
- **Light-surface controls** (Secondary buttons, inputs, combos, spinboxes, side-tabs, tables): `:focus { border: 2px solid rgba(122, 2, 25, 0.85); }` with padding reduced by `1px` on all sides.
- **Solid dark/maroon/red buttons** (`#accent`, `#safetyRecover`, `variant="danger-solid"`, checked `#relayToggle`): `:focus:enabled { border: 2px solid #FDB515; }` (California Gold ring, matching `adwin_comms/app.py:327-329` and `sample_prep_queue_builder/app.py:283-285`), with padding reduced by `1px`.
- **Custom-painted widgets** (`HairlineDivider`, `Chevron`, `CardHeader`, `SideRail`): check `self.hasFocus()` in `paintEvent` and paint a `2px` rounded frame (or active accent state) in `focus_ring`.

### 2.5 Theme Policy & Explicit Non-Goals for Round 1
- **Light warm-parchment theme ONLY in Round 1.** The 2G magnetometer lab runs under normal bench lighting, RAPID's identity is defined in light mode, and a single verified token table eliminates the 6-theme fragmentation currently broken in `vrm_logger`.
- **Explicitly OUT OF SCOPE for Round 1 (cut as gold-plating):**
  - **Dark theme** (`DARK_TOKENS`, `theme="dark"` switches, per-app light/dark toggles). `RapidTokens` is structured cleanly so a future milestone can add a dark token instance if needed, but Round 1 ships and tests `TOKENS` (light) only. Apps MUST NOT keep private dark stylesheets (`umn_soft.py`, dark plots inside light cards like `gaussmeter_control`).
  - **Floating draggable panels (`FloatingToolPanel`).** All multi-card layouts use docked 2-column `CardWorkspace` slots so tool windows cannot drift over or occlude pinned safety controls.
  - **Functional rewrites unrelated to UI/safety** (e.g., Undo/Redo engines in `settings_editor`, multi-threaded video rescaler rewrites in `webcam_viewer`, or full `tiling.py` architectural rewrites in `rapid_main`).

---

## 3. Component Specifications (PySide6 Implementer Guide)

### 3.1 App Top Bar / Header (`GlassHeader` v2 in `rapidpy_common/glass.py`)
- **Geometry:** Single-row `QFrame#glassHeader`, `min-height: 44px`, layout margins `(14, 6, 12, 6)`, `spacing: 10px`, `border-radius: 12px`, `background: glass_strong`, `border: 1px solid glass_border`, `border-bottom: 1px solid glass_edge`. Remove the existing `apply_glass_shadow` call from `GlassHeader.__init__` (`glass.py:501`).
- **Left-to-right slots:**
  1. Optional app icon (`28×28px`, passed via `icon: QtGui.QIcon | None = None` — replaces ad-hoc icon injection repeated across 10 apps, e.g., `adwin_comms/app.py:1406-1413`).
  2. Title (`17px` bold `accent`, `self.title_label`) + optional concise subtitle (`11.5px` `text_muted`, `self.subtitle_label`, word-wrapped or elided so it never pushes header height past `~54px`).
  3. Optional `mode_widget` (center-left, passed via `mode_widget: QtWidgets.QWidget | None = None`): e.g., `SegmentedControl` for `Tuner | History` in `af_tuner` or `Live | History` in `vrm_logger`.
  4. `stretch(1)`.
  5. `self.trailing` (`QHBoxLayout`, `spacing: 6px`): pinned `Stop` / `Halt` / `Recover` buttons when the app has no separate `TelemetryStrip`, plus compact utility buttons.
  6. `self.status_chip` (`QLabel#statusChip`, `min-height: 24px`, word + semantic level). **Never hidden** on hardware apps and **never elided** in a way that hides its state word.
  7. Optional `self.badge_label` (`11px`, uppercase, `padding: 3px 8px`, `border-radius: 6px`; store as attribute on `GlassHeader` and auto-hide in `resizeEvent` when `self.width() < 1020`).
- **Menu bar rule:** Remove single-item `File -> Exit` menu bars (`dc_motor_control`, `updown_control`). Keep `QMenuBar` on apps with real menus (`rapid_main`, `data_viewer`, `settings_editor`, and Tier A apps that expose `View -> Reset Layout` with `Ctrl+Shift+R`, matching `adwin_comms/app.py:1429-1431`).
- **Cursor & keyboard:** Header background uses `ArrowCursor`; buttons/segments use `PointingHandCursor`. `Reset Layout` binds `Ctrl+Shift+R`.

### 3.2 Pinned Hardware Telemetry & Safety Strip (`TelemetryStrip` in `rapidpy_common/widgets.py`)
- **Reference:** Generalized from `adwin_comms/app.py:1514-1570` (`#telemetryStrip` / `#telemetryCell`).
- **Geometry:** Placed immediately below `GlassHeader` (and pinned `SafetyBanner` / interlock banners), **outside** `CardWorkspace` and outside every `QScrollArea`. `QFrame#telemetryStrip`, `min-height: 40px`, `border-radius: 12px`, `background: glass`, `border: 1px solid glass_border`, `border-bottom: 1px solid glass_edge`, margins `(10, 5, 10, 5)`, `spacing: 8px`. **No `apply_glass_shadow`.**
- **Contents:**
  - Left: 2–4 compact `KpiPill` cells (`QFrame#telemetryCell`, `border-radius: 8px`, `padding: 3px 9px`, uppercase `9.5px` `text_muted` key `#telemetryKey` above `13–14px` bold monospace `#telemetryValue` or a semantic `statusChip` via `add_widget`).
  - Middle: `stretch(1)`.
  - Right: pinned hardware safety actions (`Stop` / `Halt` button + `Recover Outputs Off` button), added via `add_safety_action(button)`.
- **Safety invariant:** Tested by asserting every pinned widget is a descendant of `window.centralWidget()` and NOT of `CardWorkspace`, and remains visible above `CardWorkspace` in every slot permutation and with `side_collapsed=True` (matching `test_adwin_dock_layout.py:277-301`).

### 3.3 Segmented Button Groups (`SegmentedControl` in `rapidpy_common/widgets.py`)
- **Reference:** `grainatlas_ref/ui/src/lib/ui/SegmentedControl.svelte`, adapted to PySide6 + RAPID tokens.
- **Implementation:** `QFrame#segmentedControl` with `QHBoxLayout` (margins `0`, spacing `0`) + exclusive `QButtonGroup` of checkable `QPushButton`s (`objectName="segmentBtn"`, dynamic property `pos="first"|"middle"|"last"|"only"` for outer corner radii).
- **Geometry:** `min-height: 30px` (`24px` when `compact=True`); outer `border: 1px solid hairline`, `border-radius: 8px`, `background: glass_strong`. Inner buttons have `border: none`, `border-left: 1px solid hairline` on index `> 0`, padding `4px 10px` (`2px 8px` compact).
- **States (pure QSS — never use CSS `opacity`):**
  - Rest: `background: transparent`, `color: text_muted`, weight `550`.
  - Hover: `background: row_hover`, `color: text`.
  - Checked: `background: accent_soft`, `color: accent`, weight `650`, `border: 1px solid accent`.
  - Focus: `border: 2px solid focus_ring` (padding `-1px`).
  - Disabled: `color: rgba(36, 28, 30, 0.45)`, `background: rgba(255, 253, 250, 0.38)` — visibly dimmed but readable.
- **Cursor & keyboard:** `PointingHandCursor` when enabled (`ArrowCursor` when disabled). Roving focus (`ArrowLeft`/`ArrowRight`/`Home`/`End` moves selection and focus; `Space`/`Enter` confirms). Sets `accessibleName` on group and each button.

### 3.4 Buttons (Primary, Secondary, Safety Stop, Safety Recover / Danger, Relay Toggle, Icon)
- **Geometry:** Standard `QPushButton`: `min-height: 30px` (renders ~32px), padding `5px 12px`, `border-radius: 8px`, `font-size: 13px`. Compact (`#compactBtn` or `property("size", "compact")`): `min-height: 24px`, padding `3px 9px`, `border-radius: 6px`, `font-size: 12px`. Never call `setFixedHeight(< 28)` on text-bearing buttons.
- **Variants (canonical `objectName`s matching existing apps + dynamic `variant` property):**
  - **Secondary (default):** `background: glass_strong`, `border: 1px solid hairline`, `border-bottom-color: glass_edge`, `color: text`, weight `550`. Hover: `rgba(255, 253, 250, 0.96)`, `border-color: rgba(122, 2, 25, 0.38)`. Pressed: `press`. Checked: `accent_soft`, `border-color: accent`, `color: accent`, weight `650`. **Disabled:** `color: rgba(56, 46, 48, 0.48)`, `background: rgba(255, 253, 250, 0.42)`, `border: 1px dashed rgba(122, 2, 25, 0.24)`.
  - **Primary (`#accent`):** `background: accent`, `color: accent_contrast`, `border: 1px solid accent_pressed`, weight `650`. Hover: `accent_hover`. Pressed: `accent_pressed`. Focus: `2px solid highlight` (`#FDB515`). **Disabled:** `background: rgba(122, 2, 25, 0.35)`, `color: rgba(255, 253, 249, 0.80)`, `border: 1px dashed rgba(122, 2, 25, 0.42)`.
  - **Safety Stop (`#safetyStop` — matching `adwin_comms/app.py:296-313`):** Enabled: `status_active` amber (`#7C2D12` on `rgba(254, 243, 199, 0.94)`, `1px solid rgba(180, 83, 9, 0.55)`, weight `700`), or solid crimson (`#B91C1C` bg + `#FFFDF9` text) when halting energized coils/motors (`variant="danger-solid"`). **Disabled:** `color: rgba(73, 59, 62, 0.62)`, `background: rgba(255, 253, 250, 0.45)`, `border: 1px dashed rgba(122, 2, 25, 0.30)` — clearly visible as present-but-inactive.
  - **Safety Recover / Danger (`#safetyRecover` / `#danger`):**
    - `#danger` (destructive/clear): `status_error.fg` on `status_error.bg`, `1px solid status_error.border`, weight `650`. Hover: `#FECACA`. **Disabled:** `color: rgba(127, 29, 29, 0.58)`, `background: rgba(254, 226, 226, 0.46)`, `border: 1px dashed rgba(185, 28, 28, 0.36)`.
    - `#safetyRecover` / `variant="danger-solid"` (always-ready output recovery or active emergency Halt): solid `#B91C1C` (or `#B91C1C -> #4C0010` gradient, matching `adwin_comms/app.py:314-335`) with `#FFF9EB` text, `focus:enabled` border `2px solid #FDB515`. **Disabled:** same dashed muted-red style as `#danger:disabled`.
  - **Relay / Energized Output Toggle (`#relayToggle`):** Secondary when off; checked = solid `#166534` fill + `#FFFFFF` text + `1px solid #14532D` border (`focus:enabled` border `2px solid #FDB515`) so energized physical channels cannot be missed. **Disabled while off:** standard dashed secondary; **disabled while checked/held:** desaturated green with dashed border so held energized state is never hidden!
  - **Ghost / Card Control (`QToolButton#iconBtn`, `QToolButton#cardToggle`):** `26×26px` (`32×32px` in header), `border-radius: 6px`, `background: rgba(255, 253, 250, 0.55)` on card headers (`transparent` elsewhere), `color: text_muted`. Hover/Focus: `accent_soft`, `border-color: accent`, `color: accent`.
- **Cursor & keyboard:** `PointingHandCursor` when enabled (`ArrowCursor` when disabled). `Space`/`Enter` activates.

### 3.5 Status Chips (`set_status_chip` in `rapidpy_common/glass.py`)
- **Geometry:** `QLabel#statusChip`, `min-height: 24px`, `border-radius: 8px`, `padding: 3px 9px`, `font-size: 11.5px`, `font-weight: 650`.
- **Levels (`_STATUS_LEVELS`):** `"neutral"`, `"ready"`, `"active"`, `"warning"`, `"error"`, `"simulated"` (adds `"simulated"` to `glass.py:43`).
- **Rule:** One canonical helper `set_status_chip(label, text, level="neutral")` in `glass.py` (exact existing signature). Delete all private reimplementations (`gaussmeter_control._set_semantic_chip`, `com_port_mapper._set_semantic_chip`, `sample_prep_queue_builder._set_semantic_chip`, `af_tuner._style_status`, `af_clip_test._color_to_status_level`, `rapid_main.glass_theme.set_semantic_status`). Always sets `accessibleDescription(f"{normalized} state: {text}")`.

### 3.6 Glass Card, Card Header & Slot Workspace (`rapidpy_common/workspace.py`)
Generalized directly from the built and tested `RapidPy/adwin_comms/adwin_comms/workspace.py`:

- **Pilot-to-Shared Rename Mapping:**
  - `adwin_comms/workspace.py:Workspace` -> `rapidpy_common/workspace.py:CardWorkspace`
  - `Card` -> `GlassCard`, `CardHeader` -> `CardHeader`, `Divider` -> `HairlineDivider`, `Chevron` -> `Chevron`, `DropOverlay` -> `DropOverlay`
  - `valid_workspace` -> `layout_store.validate_layout_record`
- **Container (`GlassCard`, `QFrame#workspaceCard`):**
  - `background: glass`, `border: 1px solid glass_border`, `border-bottom-color: glass_edge`, `border-radius: 16px`. Zero outer margins.
  - Shadow is painted as 3 outline rings in `CardWorkspace.paintEvent` (`widths=(10, 6, 3)`, `dy=+2`, `card_shadow_rgba`, `radius=16`), matching `workspace.py:388-397` — **never** `QGraphicsDropShadowEffect`.
  - Attributes: `spec: CardSpec`, `header: CardHeader`, `content: QtWidgets.QWidget` (original `spec.body`), `body: QtWidgets.QWidget` (either a frameless `QScrollArea` wrapping `spec.body` when `spec.scrollable=True`, or `spec.body` directly when `scrollable=False`).
  - Nested sub-panels inside a card (`QFrame#card`) use `border-radius: 12px` and **never** call `apply_glass_shadow`.
- **Header (`CardHeader`, fixed height `HEADER - 2 = 38px`):**
  - Layout: `QHBoxLayout`, margins `(14, 0, 9, 0)`, spacing `6px` (matching `workspace.py:143-145`).
  - **Grip (`spec.draggable=True` only):** Leading `18px` spacer + painted 2×3 Braille-dot grip (`x in (15, 20)`, `y in (-5, 0, 5)`, `r = 1.35px`, `QColor(75, 55, 60, 140)` at rest, `text_muted` on hover/focus, matching `workspace.py:162-165`). Omitted when `draggable=False`.
  - **Title (`QLabel#panelTitle`):** `14px`, weight `650`, `color: text`, `WA_TransparentForMouseEvents`.
  - **Header actions slot (`spec.header_actions`):** Optional compact (`26px`) card-scoped actions placed between title and chevrons.
  - **Card controls (rightmost, exact 2 chevrons matching `workspace.py:150-155` and `test_adwin_dock_layout.py:69-70`):**
    1. `self.side = Chevron("‹", "Collapse left column")` — visible only on `slots["left"][0]` when `collapsible_side=True`.
    2. `self.toggle = Chevron("⌃", ...)` — visible when `spec.collapsible=True`; collapses `spec.collapse_target` if provided (keeping `card.body` visible and card unfolded, using `spec.collapse_target_name` in tooltip/a11y, matching `workspace.py:329-335`), otherwise collapses `card.body` to `HEADER = 40px`.
  - **Bottom separator:** `1px` line in `hairline`, inset `12px` left/right, painted only when `not card.body.isHidden()` (matching `workspace.py:166-167`).
  - **Deliberate enhancements over `workspace.py:138`:**
    1. Focus policy changed from `ClickFocus` to `StrongFocus` (painting a `2px` `focus_ring` when focused) so keyboard users can Tab to any draggable `CardHeader` and press `Enter`, `Space`, or `Shift+F10` (or right-click) to open a native `QMenu` listing the exact `Above / Below / Swap` slot targets — achieving full keyboard parity **without** adding a 3rd button to `CardHeader`.
    2. Optional `spec.header_actions` widgets between title and `self.side`.
  - **Preserved drag behaviors (`workspace.py:175-215`):** Dragging past `QApplication.startDragDistance()` temporarily reveals a collapsed left column (`revealed_side`) so cards can be dropped into it; `Esc` or `focusOut` cancels cleanly and re-collapses `revealed_side` if unchanged; cursor switches `OpenHandCursor -> ClosedHandCursor -> OpenHandCursor`.
- **Slot & Geometry Rules (`CardWorkspace`):**
  - Supports **2 to 4 cards** across `{"left", "right"}`, enforcing **`1 <= len(column) <= 2`** in both columns:
    - 2 cards (`1+1`): dragging swaps the two columns (no insert above/below, since a column cannot be empty).
    - 3 cards (`2+1` or `1+2`): hovering a 1-card other column splits it into 3 vertical thirds (`Above <Title>`, `Swap with <Title>`, `Below <Title>`); hovering a 2-card column or source column highlights each other card as `Swap with <Title>`.
    - 4 cards (`2+2`): all drags swap with the hovered card (both columns are already at max 2).
  - Column min width = `max(spec.min_width for key in slots[side])` (default `344`, plot cards `440`, matching `workspace.py:353`). Row min heights = `[spec.min_height for key in slots[side]]` (default `160`; e.g., `console=196`, `plot=320`, matching `workspace.py:371`).
  - Retains `workspace.py:354-355,374-375` small-screen fallback: if `sum(limits) + 48 > width`, columns fall back to `[round(width * 0.44)] * 2`; if `sum(limits) + 48 > available`, rows fall back to `[round(available * 0.40)] * 2` so dividers always keep travel.
  - **Deliberate additions over `workspace.py`:** `layoutChanged = QtCore.Signal()` (emits on `move_card`, `set_split`, `toggle`, `collapse_side`, `reset`; **not** during `restore()` to avoid save loops) and `restore(state) -> bool` returning whether the state was accepted.

### 3.7 Hairline Splitter (`HairlineDivider` in `rapidpy_common/workspace.py`)
- **Reference:** Generalized from `adwin_comms/workspace.py:34-104` (`Divider(QSlider)`), plus matching `QSplitter` QSS (`handleWidth = 10px`) for Tier C fixed-split apps.
- **Visuals:** `10px` hit target (`GAP = 10`), centered hairline inset `12px` from both ends: `2px` in `divider_idle` at rest; `3px` in `accent` (`#7A0219`) with faint `accent_soft` gutter wash on hover/drag/focus.
- **Preserved from `workspace.py`:** `QSlider` subclass, `StrongFocus`, `SizeHorCursor`/`SizeVerCursor`, `singleStep = 16`, `invertedAppearance = not across`, `wheelEvent` ignored, `Arrow` nudges `16px`, `Home` resets to `default_splits[self.name]`.
- **Deliberate additions over `workspace.py:95-103`:** `Shift+Arrow` nudges `40px`; `mouseDoubleClickEvent` resets to `default_splits[self.name]`.

### 3.8 Collapsible Side Column (`SideRail` in `rapidpy_common/workspace.py`)
- **Reference:** Generalized from `adwin_comms/workspace.py:287-292` (`workspace.rail` + `workspace.expand`).
- **Geometry:** When `side_collapsed=True`, left-column cards and column divider hide, and a `36px`-wide `SideRail(QFrame)` (`objectName="workspaceCard"`) spans full workspace height at `x = 0`.
- **Deliberate enhancement over `workspace.py:287-292`:** Retains `self.expand = Chevron("›", "Expand left column")` at `(5, 7)` and adds a `-90°` rotated label (`side_rail_label`, default `"Controls"`, `12px`, `text_muted`) below the chevron plus click-anywhere (and `Space`/`Enter` when focused) expand behavior.

### 3.9 Side Tabs (`SideTabRail` in `rapidpy_common/widgets.py`)
- **Reference:** Generalized from `adwin_comms/app.py:1452-1511` (`#sideTabs` + `#sideTabPages`).
- **Geometry:** Left `QListWidget#sideTabs` (`rail_width = 104–116px`, `HorizontalScrollBarAlwaysOff`) paired with `QStackedWidget#sideTabPages`, where each page sits inside a frameless `QScrollArea#panelScroll` (`widgetResizable=True`).
- **Item styling:** Row height `34px`, padding `4px 8px`, `border-radius: 6px`, `font-size: 12.5px`, `color: text_muted`, `border-left: 3px solid transparent`. Hover: `row_hover`, `color: text`. Selected: `background: glass_strong`, `color: accent`, weight `650`, `border-left: 3px solid accent`.
- **Keyboard:** `Up`/`Down`/`Home`/`End` selects page immediately; `Tab` moves focus into the active page's first control.

### 3.10 Tables (`QTableView` / `QTableWidget` Shared QSS)
- **Geometry:** `border: 1px solid hairline`, `border-radius: 8px`, `background: panel_opaque`, `alternate-background-color: rgba(122, 2, 25, 0.025)`.
  - Header height: `min-height: 28px`, `background: glass_strong`, `color: text_muted`, `font-size: 12px`, weight `650`, bottom border `1px solid hairline`, no noisy vertical box borders.
  - Row height: `28px` (`24px` for dense 100-cup calibration tables in `changer_xy_control`).
  - Selection: `background: accent_soft`, `color: text` (replaces v1's muddy yellow selection `rgba(253, 181, 21, 0.45)` in `glass.py:339` and `ui.py:707`).
  - Numbers: Right-aligned, monospace/tabular numerals. Status cells use `StatusStyle` colours, never arbitrary raw `QColor` washes (`com_port_mapper`).
- **Keyboard:** `SelectRows`, `Up`/`Down`/`Home`/`End`/`PageUp`/`PageDown`.

### 3.11 Forms, Inputs, Spin Boxes, Refused State & Readout Pills
- **Geometry:** `QLineEdit`, `QComboBox`, `QSpinBox`, `QDoubleSpinBox` share `min-height: 30px` (`24px` compact), `border-radius: 8px`, `padding: 4px 8px`, `background: rgba(255, 253, 250, 0.90)`, `border: 1px solid hairline`.
  - **Focus:** `border: 2px solid focus_ring`, `background: #FFFFFF` (padding `-1px` to prevent layout shift).
  - **Disabled:** `background: rgba(255, 253, 250, 0.44)`, `color: rgba(56, 46, 48, 0.50)`, `border: 1px dashed rgba(46, 27, 32, 0.22)` — clearly distinct from enabled inputs.
  - **Refused / Invalid (`[refused="true"]`, `[invalid="true"]`):** `border: 2px solid status_error.border`, `background: status_error.bg`, `color: status_error.fg` — used for rejected hardware setpoints (e.g., `DriveVoltageSpinBox` over-limit entries) alongside a visible warning message. Never silently clamp or disguise a refused setpoint.
  - **Spinbox arrows:** `22px` wide, `border-radius: 5px`, `rgba(122, 2, 25, 0.10)` bg -> `0.18` hover, existing `rapidpy_common/assets/arrow_up.svg` and `arrow_down.svg`. Never strip arrows with `NoButtons` unless paired with explicit steppers. Always include physical units (`setSuffix(" mT")`, `" cm"`, `" ms"`, `" V"`).
- **Cursor & keyboard:** `IBeamCursor` inside edit areas, `PointingHandCursor` on combo drop-downs and spin buttons. Install a wheel-guard (`focusPolicy = StrongFocus`; ignore wheel events when unfocused inside a `QScrollArea`) on hardware setpoint spinboxes so scrolling never mutates a setpoint accidentally.
- **Value pills (`QLabel#valuePill`):** `border-radius: 8px`, `padding: 6px 10px`, `background: rgba(255, 253, 250, 0.72)`, `border: 1px solid hairline`, monospace/tabular numerals.

### 3.12 Dialogs (`QDialog` / `QMessageBox` Shared QSS in `ui.py`)
- **Geometry:** Opaque warm surface (`panel_opaque: #FFFDF9`, never semi-transparent over unknown OS windows), `border: 1px solid hairline`, `border-radius: 12px`, layout margins `16px`, spacing `12px`. Width clamped to `min(560px, availableWidth - 40px)` for confirmation/prompt dialogs.
- **Footer:** Right-aligned `QDialogButtonBox` / `QHBoxLayout` (`spacing: 8px`).
- **Safety closeout dialogs (`ask_close_unverified` in `safety_ui.py:89-112`):** Always default AND escape to `Cancel` (`DestructiveRole` for `Close anyway`, never default).

### 3.13 Banners (`GlassBanner` in `widgets.py` & `SafetyBanner` in `safety_ui.py`)
- **Implementation:** `GlassBanner(level="info"|"warning"|"danger", text="", *, dismissible=False)` in `rapidpy_common/widgets.py`.
  - **Safety rule:** `dismissible=True` is ONLY permitted when `level == "info"`; `"warning"` and `"danger"` banners ignore `dismissible=True` so active hardware warnings and interlocks can never be dismissed by accident.
  - `SafetyBanner` (`safety_ui.py:11-50`) keeps its exact class name, `recover_requested` signal, `self.label`, `self.recover_button`, and `show_status(result_or_status)` API; removes its inline hardcoded QSS (`safety_ui.py:17-24`), enables `self.label.setWordWrap(True)`, and styles via `QFrame#safetyBanner` in shared `GLASSMORPHISM_QSS` using `status_warning` tokens.
- **Geometry:** `min-height: 36px`, `border-radius: 8px`, `padding: 6px 12px`, `border: 1px solid <semantic.border>`, `border-left: 4px solid <semantic.fg>`, `background: <semantic.bg>`, `color: <semantic.fg>` (`info` uses `status_info` Deep Teal — never blue).
- **Layout:** Plain-text wrapped label (`stretch=1`) -> optional inline action button (`Recover now`, `Relay Wiring Setup...`) -> optional dismiss `✕` (`info` only).

### 3.14 Progress & Non-Blocking Busy Indicators
- **`QProgressBar` (shared QSS):** Slim `6px` height track (`border-radius: 3px`, `background: hairline`, `textVisible=False` by default), `accent` chunk (or `accent -> highlight` for multi-step sweeps), paired with a separate `11.5px` `text_muted` caption (`"Step 14 of 40 · 35%"`) instead of cramped overlaid text.
- **Non-blocking hardware probes:** Show an indeterminate `QProgressBar` (`setRange(0, 0)`) + muted phase label + enabled `Cancel` / `Stop` button while `LifecycleRunner` or a worker `QThread` runs; never freeze the GUI thread.

### 3.15 Live Plots (`style_glass_plot` v2 in `glass.py`, `DensePlot` in `dense_plot.py`, `PlotReadoutRow` in `widgets.py`)
- **Visual styling (`style_glass_plot` v2):**
  - Canvas background: opaque warm `#FFFDF9` (`TOKENS.plot_bg`) — replaces `QColor(255, 255, 255, 150)` (`glass.py:537`), fixing both `gaussmeter_control`'s pitch-black plot and expensive alpha compositing over `GlassBackdrop`.
  - Axis lines & ticks: `1px` `text_muted` (`#5F5154`); tick labels & axis titles: `text` (`#241C1E`).
  - Grid: `showGrid(x=True, y=True, alpha=0.14)` using `plot_grid`.
  - Curve pens: `TOKENS.plot_pens = ("#7A0219", "#0F766E", "#B45309", "#3B5BA9", "#6B21A8")` (`width=1.8–2.0px`). **Never** use raw `#FFCD34` / `#FDB515` yellow as a line stroke on light backgrounds (fixes `vrm_logger`'s illegible Y-axis trace; use `#B45309` amber-ochre instead).
  - Legend: `brush=pg.mkBrush(255, 253, 249, 235)`, `pen=pg.mkPen(122, 2, 25, 45)`, `labelTextColor=TOKENS.text`.
  - Interaction hint (`WAVEFORM_HINT`): `11.5px` `text_muted`, **`setWordWrap(True)`**.
  - Live hover readout (`PlotReadoutRow`, generalized from `adwin_comms/app.py:1050-1060` `_ReadoutRow`): fixed-height container that positions its `QLabel` in `resizeEvent` so per-sample hover text updates never emit `LayoutRequest` onto the plot (tested in `test_adwin_dock_layout.py:88-105`).
- **Performance rules (≥30 fps requirement):**
  - **Zero `QGraphicsDropShadowEffect`** on any `PlotWidget`, `GraphicsLayoutWidget`, `StageScene`, or any ancestor widget up to `QMainWindow`.
  - High-sample-rate waveforms (`>5,000` points) MUST use `DensePlot` + `waveform_curve` (`dense_plot.py`) (`antialias=False`, `clipToView=True`, `skipFiniteCheck=True`, `useOpenGL(False)`).
  - Never call global `pg.setConfigOptions(...)` inside widget `__init__` (`data_viewer`); configure per-plot via `style_glass_plot`.
  - Optional collapsible overview strip (`62px` `LinearRegionItem` in `adwin_comms`) uses `CardSpec.collapse_target` + `collapse_target_name="plot overview"` so collapsing the plot header folds only the overview strip while keeping the main trace visible.
- **Cursor & keyboard:** `CrossCursor` over plot canvas; `Home` / `F` or double-click resets view; `Wheel` zooms X, `Ctrl+Wheel` zooms Y (`dense_plot.py:12-15,384-403`).

### 3.16 Console / Log Panel (`ConsolePanel` in `rapidpy_common/widgets.py`)
- **Visuals:** Wraps `self.edit: QPlainTextEdit` (`objectName="console"`) with `background: #22191C` (`console_bg`), `color: #FFF3D6` (`console_fg`), `border: 1px solid rgba(255, 255, 255, 0.14)`, `border-radius: 8px`, `padding: 6px 8px`, `font: 12px Consolas / Cascadia Mono`. Scoped as `QWidget#glassBackdrop QPlainTextEdit#console` (higher specificity than generic card text rules, fixing the yellow-on-white bug in `gaussmeter_control`).
- **Required ergonomics:**
  - Mandatory `setMaximumBlockCount(max_blocks)` (default `2000`, cap ≤ `5000`) so long runs never leak memory or stall plots.
  - `setReadOnly(True)`, `setUndoRedoEnabled(False)`, `setTabChangesFocus(True)` (so Tab never traps inside the log well).
  - Provides `header_actions()` returning compact (`26px`) `Copy`, `Clear`, and checkable `Auto-scroll` buttons suitable for `CardSpec.header_actions` (or an inline footer when mounted inside a tab widget like `adwin_comms`).
  - Semantic line colouring via `append_line(text, level="info"|"ok"|"warn"|"error")` using `QTextCharFormat` (`console_fg`, `console_ok`, `console_warn`, `console_err`).

### 3.17 Drop Overlays for Rearranging (`DropOverlay` in `rapidpy_common/workspace.py`)
- **Reference:** Matches `adwin_comms/workspace.py:240-276,410-436` verbatim.
- **Activation:** Dragging a draggable `CardHeader` past `QApplication.startDragDistance()` shows `DropOverlay` (`WA_TransparentForMouseEvents`) over `CardWorkspace.rect()`.
- **Visuals:** Translucent warm veil `QColor(255, 251, 248, 125)`; each zone inset `4px`, `border-radius: 14px`, `1px` (inactive) or `3px` (active) `accent` border, fill `accent` at alpha `31` (inactive) or `55` (active); centered pill badge (`radius 8px`, padding `14px × 6px`, fill `#FFFBF8` inactive / `accent` active, text `accent` inactive / white active).
- **Cancellation & Keyboard parity:** `Esc` or `focusOut` immediately hides the overlay, restores `OpenHandCursor`, and re-collapses `revealed_side` if applicable. Keyboard users open the Move menu from `CardHeader` (`Enter` / `Space` / `Shift+F10`).

### 3.18 Layout Persistence Record (`rapidpy_common/layout_store.py`)
- **Reference:** Generalized from `adwin_comms/app.py:473-491,1014-1047,2933-2974` (`LAYOUT_VERSION = 2`).
- **Storage & Sibling-Key Preservation:** Stored under top-level `"layout"` inside the app's existing JSON config file (e.g., `~/.rapidpy_<app_slug>.json`). `save_layout()` and `clear_layout()` MUST read the existing JSON object, update or delete ONLY `"layout"` (and explicit `legacy_keys`), preserve all sibling config keys (such as `board_num`, `legacy_relay_settings`), and commit atomically via `QtCore.QSaveFile` (preserving `test_adwin_dock_layout.py:267`).
- **Canonical schema (`LAYOUT_VERSION = 2`):**
```json
{
  "layout": {
    "version": 2,
    "geometry": [120, 80, 1440, 880],
    "maximized": false,
    "slots": { "left": ["controls", "console"], "right": ["plot"] },
    "splits": { "columns": 0.41, "left": 0.64, "right": 0.64 },
    "collapsed": { "controls": false, "console": false, "plot": false },
    "side_collapsed": false,
    "tabs": { "controls": "board", "diagnostics": 0 }
  }
}
```
  *Delta from `adwin_comms/app.py:2934-2941`:* `adwin_comms` currently saves `"controls_tab"` and `"diagnostics_tab"` at the top level of `"layout"`. Generalizing them under `"tabs": {...}` lets any app persist arbitrary tab bars cleanly; pre-migration `adwin_comms` layout records fall back cleanly to defaults once on upgrade.
- **Validation rules (`validate_layout_record`):**
  1. `type(record.get("version")) is int and record["version"] == 2`.
  2. `slots`: exact keys `{"left", "right"}`, each a list of `1..max_per_col` (default `2`) strings forming an exact permutation of `card_keys`.
  3. `splits`: exact keys `{"columns", "left", "right"}`, each `type(v) in (int, float)` with `math.isfinite(v)` and `0 < v < 1` (matching `workspace.py:27`).
  4. `collapsed`: exact keys `set(card_keys)`, each `type(v) is bool`; `type(record.get("side_collapsed")) is bool`.
  5. `geometry`: 4-int list with `all(type(v) is int and abs(v) < 1_000_000)` and `0 < w <= 65535 and 0 < h <= 65535`; `type(record.get("maximized")) is bool`.
  6. `tabs` (when `tab_specs` provided): exact keys `set(tab_specs)`, each value validated against allowed strings (`Sequence[str]`) or index range (`range(n)`).
  7. Any validation failure discards the record as a whole and falls back silently to defaults (never crashes startup).
- **Screen clamping & `_WindowBoundsGuard` integration:**
  - `clamp_window_to_screen(window, fallback_screen=None, *, screen=None)` (generalized from `adwin_comms/app.py:1014-1047`) shrinks a window only if it exceeds the target screen's available area minus frame margins, and shifts it inside `availableGeometry()` without shrinking a valid restored size down to `0.94 * area`.
  - `restore_window_geometry()` sets `window.setProperty("_rapidpy_layout_managed", True)`. `_WindowBoundsGuard` (`ui.py:239-312`) checks this property and delegates to `clamp_window_to_screen` instead of `_fit_window_to_screen` so restored geometry is never clobbered on `showEvent`.
- **Save trigger ownership & Reset Layout:**
  - Each Tier A window connects `workspace.layoutChanged` to a `250ms` single-shot `QTimer` calling `_save_layout()`, AND calls `_save_layout()` synchronously in `closeEvent()` (before waiting on hardware closeout, matching `adwin_comms/app.py:3069`).
  - Every Tier A app exposes `View -> Reset Layout` (`Ctrl+Shift+R`), which calls `workspace.reset()`, resets tabs to defaults, and calls `clear_layout(config_path, legacy_keys=...)`.

---

## 4. Shared Code Plan (`RapidPy/rapidpy_common/`)

### 4.1 Module Ownership, Dependency Direction & Public APIs

**Import DAG (strictly acyclic):**  
`tokens.py` -> `ui.py` -> `glass.py` -> `widgets.py` -> `workspace.py`  
`safety_ui.py` imports `startup_closeout` (+ `PySide6`); `layout_store.py` imports stdlib + `PySide6` only.

| Module | Status | Public Classes / Functions | Ownership |
|---|---|---|---|
| `rapidpy_common/tokens.py` | **New** | `StatusStyle`, `RapidTokens`, `TOKENS` | Single source of truth for all light-theme colours, spacing, radii, heights, and typography. |
| `rapidpy_common/ui.py` | **Evolve** | Keep `apply_liquid_glass_theme`, `workspace_window_size`, `apply_window_bounds_guard`, `load_app_icon`, `set_app_icon`, `apply_card_shadow` | Align global/dialog/menu/tooltip/input/table QSS with `TOKENS` (8px controls, 12px dialogs, maroon selection, legible `:disabled` & `[refused="true"]`); make `_WindowBoundsGuard` honor `_rapidpy_layout_managed` via `clamp_window_to_screen`; document `apply_card_shadow` as forbidden on live plots and plot ancestors. |
| `rapidpy_common/glass.py` | **Evolve** | Keep `GlassPalette`, `GLASS`, `GLASSMORPHISM_QSS`, `GlassBackdrop`, `GlassHeader`, `set_status_chip`, `install_glass_shell`, `apply_glassmorphism_theme`, `style_glass_plot`, `fit_workspace_window`, `apply_glass_shadow`; add `build_glass_qss(tokens=TOKENS)` | Generate `GLASSMORPHISM_QSS` from `TOKENS` (v2 radii/heights, `#workspaceCard`, `#cardToggle`, `#sideTabs`, `#segmentedControl`, `#telemetryStrip`, `#telemetryCell`, `#safetyBanner`, `#safetyStop`, `#safetyRecover`, `#console`, `simulated` status chip); extend `GlassHeader` & `install_glass_shell` with additive kwargs; remove `apply_glass_shadow` from `GlassHeader`; update `style_glass_plot` to `#FFFDF9` + `TOKENS.plot_pens`; mark `apply_glass_shadow` forbidden on live plots/ancestors. |
| `rapidpy_common/widgets.py` | **New** | `SegmentedControl`, `SideTabRail`, `GlassBanner`, `TelemetryStrip`, `KpiPill`, `ConsolePanel`, `PlotReadoutRow` | Lean, tested v2 components obeying Section 3 specs. (No redundant `IconButton`/`EmptyStateWidget`/`BusyBanner` bloat — use styled `QToolButton#iconBtn`, `QLabel`, and `QProgressBar`.) |
| `rapidpy_common/workspace.py` | **New** (generalized from `adwin_comms/workspace.py`) | `GAP`, `HEADER`, `RAIL`, `DEFAULT_SPLITS`, `CardSpec`, `CardWorkspace`, `GlassCard`, `CardHeader`, `HairlineDivider`, `SideRail`, `Chevron`, `DropOverlay` | Parameterized 2-column slot workspace (2–4 cards, `1..2` per column), outline-painted shadows, drag-to-slot + keyboard Move menu, collapsible left rail (`36px`), `snapshot()` / `restore()` / `reset()`, `layoutChanged` signal. |
| `rapidpy_common/layout_store.py` | **New** | `LAYOUT_VERSION = 2`, `validate_layout_record`, `load_layout`, `save_layout`, `clear_layout`, `clamp_window_to_screen`, `restore_window_geometry` | Atomic `QSaveFile` JSON merge persistence (preserving sibling keys), strict validation, multi-monitor clamping. |
| `rapidpy_common/safety_ui.py` | **Evolve** | Keep `SafetyBanner`, `LifecycleRunner`, `CloseoutGuard`, `ask_close_unverified` | Remove inline QSS from `SafetyBanner` (styled by shared `#safetyBanner` tokens), add `self.label.setWordWrap(True)`. |

#### Core Public API Signatures

```python
# rapidpy_common/glass.py (additive kwargs only — 100% backward compatible)
class GlassHeader(QtWidgets.QFrame):
    def __init__(
        self,
        title: str,
        subtitle: str = "",
        *,
        badge: str = "",
        icon: QtGui.QIcon | None = None,
        mode_widget: QtWidgets.QWidget | None = None,
        parent: QtWidgets.QWidget | None = None,
    ) -> None: ...
    # Attributes: title_label, subtitle_label, icon_label, mode_widget, trailing, status_chip, badge_label

def install_glass_shell(
    window: QtWidgets.QMainWindow,
    content: QtWidgets.QWidget,
    *,
    title: str,
    subtitle: str = "",
    badge: str = "RapidPy",
    margins: int = 14,  # v2 apps pass margins=10; default 14 preserves unmigrated apps
    icon: QtGui.QIcon | None = None,
    mode_widget: QtWidgets.QWidget | None = None,
    banner: QtWidgets.QWidget | Sequence[QtWidgets.QWidget] | None = None,
    telemetry_strip: QtWidgets.QWidget | None = None,
) -> GlassHeader: ...

# rapidpy_common/workspace.py
GAP = 10
HEADER = 40
RAIL = 36
DEFAULT_SPLITS: dict[str, float] = {"columns": 0.41, "left": 0.64, "right": 0.64}

@dataclass(frozen=True)
class CardSpec:
    key: str
    title: str
    body: QtWidgets.QWidget
    default_slot: tuple[Literal["left", "right"], int]
    min_width: int = 344
    min_height: int = 160
    scrollable: bool = True
    draggable: bool = True
    collapsible: bool = True
    collapse_target: QtWidgets.QWidget | None = None
    collapse_target_name: str = ""
    header_actions: Sequence[QtWidgets.QWidget] = ()

class CardWorkspace(QtWidgets.QWidget):
    layoutChanged = QtCore.Signal()
    def __init__(
        self,
        cards: Sequence[CardSpec],
        *,
        default_splits: dict[str, float] | None = None,
        collapsible_side: bool = True,
        side_rail_label: str = "Controls",
        parent: QtWidgets.QWidget | None = None,
    ) -> None: ...
    # Preserved attributes: cards, dividers, slots, splits, collapsed, side_collapsed, rail, expand, overlay
    def snapshot(self) -> dict: ...
    def restore(self, state: dict) -> bool: ...
    def reset(self) -> None: ...
    def set_split(self, name: str, fraction: float) -> None: ...
    def collapse_side(self, collapsed: bool) -> None: ...
    def toggle(self, key: str) -> None: ...
    def move_card(self, key: str, side: str, row: int, swap: bool = False) -> None: ...

# rapidpy_common/widgets.py
class SegmentedControl(QtWidgets.QFrame):
    changed = QtCore.Signal(str)
    def __init__(self, options: Sequence[tuple[str, str]], *, value: str | None = None,
                 compact: bool = False, parent: QtWidgets.QWidget | None = None) -> None: ...
    def value(self) -> str: ...
    def set_value(self, key: str) -> None: ...

class SideTabRail(QtWidgets.QWidget):
    currentChanged = QtCore.Signal(str)
    def __init__(
        self,
        pages: Sequence[tuple[str, str, QtWidgets.QWidget] | tuple[str, str, str, QtWidgets.QWidget]],
        *,
        rail_width: int = 108,
        parent: QtWidgets.QWidget | None = None,
    ) -> None: ...  # 3-tuple: (key, title, widget); 4-tuple: (key, title, tooltip, widget)
    # Attributes: nav (QListWidget#sideTabs), stack (QStackedWidget#sideTabPages), pages (dict[str, QScrollArea])
    def current_key(self) -> str: ...
    def set_current_key(self, key: str) -> None: ...

class GlassBanner(QtWidgets.QFrame):
    dismissed = QtCore.Signal()
    def __init__(self, level: Literal["info", "warning", "danger"] = "info", text: str = "", *,
                 dismissible: bool = False, parent: QtWidgets.QWidget | None = None) -> None: ...
    def set_text(self, text: str) -> None: ...
    def add_action(self, button: QtWidgets.QAbstractButton) -> None: ...

class KpiPill(QtWidgets.QFrame):
    def __init__(self, label: str, initial: str = "—", parent: QtWidgets.QWidget | None = None) -> None: ...
    def set_value(self, text: str) -> None: ...

class TelemetryStrip(QtWidgets.QFrame):
    def add_kpi(self, key: str, label: str, initial: str = "—") -> KpiPill: ...
    def add_widget(self, label: str, widget: QtWidgets.QWidget) -> QtWidgets.QFrame: ...
    def add_safety_action(self, button: QtWidgets.QAbstractButton) -> None: ...

class ConsolePanel(QtWidgets.QWidget):
    def __init__(self, *, max_blocks: int = 2000, show_footer: bool = False,
                 parent: QtWidgets.QWidget | None = None) -> None: ...
    # Attributes: edit (QPlainTextEdit#console)
    def header_actions(self) -> tuple[QtWidgets.QWidget, ...]: ...
    def append_line(self, text: str, level: str = "info") -> None: ...
    def clear(self) -> None: ...

class PlotReadoutRow(QtWidgets.QWidget):
    # Fixed-height hover readout container preventing LayoutRequest storms on live plots
    def __init__(self, initial: str = "", *, height: int = 18, parent: QtWidgets.QWidget | None = None) -> None: ...
    # Attributes: label (QLabel#hint)
    def set_text(self, text: str) -> None: ...

# rapidpy_common/layout_store.py
LAYOUT_VERSION = 2
def validate_layout_record(
    record: object, *, card_keys: Sequence[str],
    tab_specs: dict[str, Sequence[str] | range] | None = None, max_per_col: int = 2,
) -> bool: ...
def load_layout(
    path: Path, *, card_keys: Sequence[str],
    tab_specs: dict[str, Sequence[str] | range] | None = None,
) -> dict | None: ...
def save_layout(path: Path, record: dict, *, legacy_keys: Sequence[str] = ()) -> bool: ...
def clear_layout(path: Path, *, legacy_keys: Sequence[str] = ()) -> bool: ...
def clamp_window_to_screen(
    window: QtWidgets.QWidget, fallback_screen: QtGui.QScreen | None = None, *,
    screen: QtGui.QScreen | None = None,
) -> None: ...
def restore_window_geometry(
    window: QtWidgets.QWidget, record: dict | None, preferred: tuple[int, int], *,
    min_size: tuple[int, int] = (680, 560),
) -> bool: ...
```

### 4.2 Backward-Compatibility Guarantees
1. **Zero breaking imports:** `GLASS`, `GlassPalette`, `GLASSMORPHISM_QSS`, `GlassHeader`, `install_glass_shell`, `apply_glassmorphism_theme`, `set_status_chip`, `style_glass_plot`, `fit_workspace_window`, `apply_liquid_glass_theme`, `SafetyBanner`, and `palette.py` constants retain exact signatures.
2. **Additive parameters only:** All new kwargs default to `None` / `False` / existing values so untouched apps keep working identically mid-migration.
3. **Incremental QSS cleanup:** As each app migrates in its batch, delete its local `*_GLASS_QSS` string and private `_set_semantic_chip` / `_fit_to_screen` helpers.
4. **Retiring `rapid_main/glass_theme.py` cross-imports:** Remove cross-app imports of `rapid_main.glass_theme` in `susceptibility_meter`, `manual_measurement_harness`, and `usb234_output_test` in favor of `rapidpy_common`. Keep `rapidpy_common/tiling.py` intact in Round 1.

### 4.3 Achievable Implementation Plan (Phase 0 + 4 Balanced Single-Agent Batches)
1. **Phase 0 (Shared Foundation — MUST land first, 1 agent):** Implement `tokens.py`, `widgets.py`, `workspace.py`, `layout_store.py`, and targeted v2 updates in `glass.py`, `ui.py`, `safety_ui.py`, plus unit + offscreen render + contrast + `DensePlot` benchmark tests in `RapidPy/rapid_main/tests/`.
2. **Batch 1 (ADwin, AF & Bench Diagnostics — 1 agent, 5 apps: 1 light port + 2 medium + 2 small):** `adwin_comms` (port existing reference pilot onto shared `rapidpy_common`), `af_clip_test`, `af_tuner`, `usb234_output_test`, `com_port_mapper`.
3. **Batch 2 (Motion, Stage & Vision — 1 agent, 4 apps: 3 medium + 1 small):** `updown_control`, `changer_xy_control`, `dc_motor_control`, `webcam_viewer`.
4. **Batch 3 (Magnetics, Sensors & Data — 1 agent, 4 apps: 3 medium + 1 small):** `vrm_logger`, `gaussmeter_control`, `susceptibility_meter`, `data_viewer`.
5. **Batch 4 (Main Suite & Offline Tools — 1 agent, 5 apps: 1 scoped shell + 1 medium + 3 light):** `rapid_main` (Round-1 scoped shell/tokens/scroll/timers), `settings_editor`, `system_shell`, `manual_measurement_harness`, `sample_prep_queue_builder`.

---

## 5. Per-App Migration Plan (All 18 Apps)

### Rearranging Policy Matrix

| Layout Tier | Policy | Apps |
|---|---|---|
| **Tier A — Full `CardWorkspace` (2–4 rearrangeable cards + collapsible side rail + persisted layout + `Reset Layout`)** | Drag-to-slot + keyboard Move menu + `HairlineDivider` + layout JSON v2 | `adwin_comms`, `af_clip_test`, `af_tuner`, `updown_control`, `changer_xy_control`, `dc_motor_control`, `gaussmeter_control`, `vrm_logger`, `data_viewer` |
| **Tier B — Structured Workbench (`rapid_main`)** | Multi-page suite with shared v2 tokens, pinned safety top zone, and scrollable settings tabs (Round-1 scoped; keeps `tiling.py` intact) | `rapid_main` |
| **Tier C — Fixed Split + Collapsible Side Column (NO card rearranging)** | Hairline `QSplitter` + collapsible left/right drawer; cards do not swap slots | `settings_editor`, `susceptibility_meter`, `webcam_viewer`, `com_port_mapper`, `system_shell`, `sample_prep_queue_builder` |
| **Tier D — Strictly Fixed Single-Purpose Layout (NO rearranging, NO collapsible rails)** | Compact fixed tool/dialog; rearranging would add clutter or safety risk | `manual_measurement_harness`, `usb234_output_test` |

---

### Batch 1 — ADwin, AF & Bench Diagnostics

#### 1. `adwin_comms` (Tier A — Reference Implementation, Light Port to Shared `rapidpy_common`)
- **Current state (`RapidPy/adwin_comms/adwin_comms/app.py` + `workspace.py`):** Already implements and tests the v2 workspace architecture (`Workspace`, `Divider`, `Chevron`, `CardHeader`, `Card`, `DropOverlay`, `#sideTabs`, `LAYOUT_VERSION = 2`, atomic `QSaveFile`, `View -> Reset Layout (Ctrl+Shift+R)`, `_clamp_window_to_screen`, `_ReadoutRow`, `help_lbl.setWordWrap(True)`, pinned `#telemetryStrip` + `#relayWiringWarning`). Remaining cleanup items:
  1. Carries 207 lines of app-local `_ADWIN_COMMS_QSS` and a private `workspace.py` module.
  2. Still calls `apply_glass_shadow` on `#telemetryStrip` (`app.py:1517`) and inner `#card` frames (`app.py:1593`).
  3. `self._console` does not cap `setMaximumBlockCount` (`app.py:2066`).
- **Batch 1 delta:** Replace private `adwin_comms/workspace.py` with `rapidpy_common.workspace.CardWorkspace` (`CardSpec` for `controls`, `console`, `plot` with `collapse_target=self._overview`, `collapse_target_name="plot overview"`), `SideTabRail`, `TelemetryStrip`, `GlassBanner` (for `_wiring_banner`), `PlotReadoutRow`, and `layout_store`; delete `_ADWIN_COMMS_QSS` and all `apply_glass_shadow` calls; cap `_console` at 2,000 blocks; update `test_adwin_dock_layout.py` & `test_adwin_control_tabs.py` only for the `"tabs"` layout key migration while keeping all safety/layout assertions green.

#### 2. `af_clip_test` (Tier A — Full `CardWorkspace`)
- **Current problems (`RapidPy/af_clip_test/af_clip_test/app.py`):**
  1. `hw_grid` allocates 5 equal stretch columns but populates only columns 0–2, wasting 40% of the card width.
  2. Connection controls and status readouts (`Connect / Probe`, `Check Comm`, `backend_status`, `relay_status`) are duplicated across two cards.
  3. Nests raw `QGroupBox` boxes inside `QFrame#card` containers; `apply_glass_shadow` wraps the live dual-plot card.
  4. `_color_to_status_level()` infers semantic status by parsing hardcoded hex strings across 315 lines of custom QSS; erratic tab order.
- **Target v2 layout:**
  - **Pinned top:** `GlassHeader` (`AF CLIP TEST`) + `SafetyBanner` + `TelemetryStrip` (Active Coil, Saved Limit, Suggested Limit, pinned `Start / Stop Auto-Test`, `Recover Outputs Off`).
  - **Workspace (3 cards, default `left: ["controls", "console"]`, `right: ["plot"]`):** `controls` (`SideTabRail`: `Coil & Auto-Test`, `ADwin & Relays` — deduplicated controls, zero raw `QGroupBox`), `console` (`ConsolePanel`), `plot` (dual-ViewBox `clip_plot` + `DensePlot` `wave_plot`, `scrollable=False`, zero drop-shadow).

#### 3. `af_tuner` (Tier A — Full `CardWorkspace`)
- **Current problems (`RapidPy/af_tuner/af_tuner/app.py` & `history_view.py`):**
  1. **Safety hazard:** `Recover Outputs Off` (`relays_off_btn`) is buried inside Card 5 near the bottom of the 6-card left scroll column.
  2. Does not use `install_glass_shell`/`GlassHeader`; carries ~600 lines of custom QSS across two files and three incompatible status-chip implementations.
  3. Duplicates `Connect / Probe`, `Check Comm`, and backend/relay status in both Card 1 and Card 5.
  4. `Run Console` is trapped beneath 5 control cards; `apply_glass_shadow` wraps the live `plot_card`; `-0.3pt` global font shrink and jarring `1240px` tab-mode cliff.
- **Target v2 layout:**
  - **Pinned top:** `GlassHeader` (`AF TUNER`) with inline `SegmentedControl` (`Tuner | History`) + `SafetyBanner` + `TelemetryStrip` (Coil, Resonance, Peak Field, pinned `Stop Sweep`, `Recover Outputs Off` — promoted out of Card 5!).
  - **Tuner mode (`CardWorkspace`, 3 cards, default `left: ["controls", "console"]`, `right: ["plot"]`):** `controls` (`SideTabRail`: `Coil & Connection`, `Resonance & Limits`, `Auto-Tune`, `Clip Capture`, `Backend`), `console` (`ConsolePanel`), `plot` (4 KPI pills + hairline-split `wave_plot` (`DensePlot`) & `sweep_plot`, zero drop-shadow).
  - **History mode (fixed hairline `QSplitter`, keeping layout persistence simple):** Left `GlassTable` runs + metadata over right hairline-split waveform & trend plots.

#### 4. `usb234_output_test` (Tier D — Strictly Fixed Safety Dialog, NO Rearranging)
- **Current problems (`RapidPy/usb234_output_test/app.py`):**
  1. Missing `apply_window_bounds_guard(app)` and no scroll guard around the 12-row output table — risks clipping `Reset All` / `Close` off-screen when `SafetyBanner` appears on 720–768p / 125% DPI screens.
  2. Off-shell flat QSS (64 lines) + cross-app import of `rapid_main.glass_theme`; no `warning` status level.
  3. `[active="true"]` highlights only the channel label, not which output button (`Low (0)` vs `High (1)` vs `0.50 V`/`1.00 V`) is actively energized.
  4. Hardcoded `56px` / `38px` label widths clip under 125–150% DPI scaling.
- **Target v2 layout:** Safety-critical bench checklist dialog — **strictly fixed layout (NO rearranging, NO collapsing).**
  - **Pinned top (never scrolled/collapsible):** Compact `GlassHeader` (icon + title + board serial + semantic chip) + `SafetyBanner` + `GlassBanner(level="warning")` arming interlock checkbox.
  - **Middle (scroll-guarded `QScrollArea` for short viewports):** `DIO0–DIO7` and `AOUT0–AOUT1` rows keeping outputs disabled until armed, with high-contrast energized styling (solid `#166534` green + white text for energized `High (1)` / driven `AOUT > 0`, distinct maroon for driven `Low (0)` — never soft `accent_soft` wash!) and DPI-safe `fontMetrics` column widths.
  - **Pinned footer:** Semantic status line + prominent `Reset All` (`#safetyRecover` / `danger-solid` whenever any output is active), `Test Guide`, `Close`.

#### 5. `com_port_mapper` (Tier C — Fixed Split + Collapsible Left Rail, NO Rearranging)
- **Current problems (`RapidPy/com_port_mapper/com_port_mapper/app.py`):**
  1. `_check_adwin()` runs `ctypes.WinDLL` + `test_version()` synchronously on the GUI thread.
  2. Auto-sweeps all COM ports 150 ms after startup before the operator can adjust scope.
  3. 299 lines of custom QSS + hardcoded cell `QColor` washes + triple status duplication + squeezed `96px` console.
  4. Table column resize conflict (`Stretch` + `ResizeToContents` + `StretchLastSection`) and jumpy tab order.
- **Target v2 layout:** Pre-flight diagnostic utility — **NO card rearranging.**
  - **Pinned top:** `GlassHeader` (`SERIAL MAPPER`, `Sweep Ports` primary + `Stop` danger in `trailing`, authoritative `status_chip`) + `SafetyBanner` + compact 4-pill `TelemetryStrip` (Ports, High-Confidence, Busy/Blocked, ADwin).
  - **Body:** Collapsible left rail (`Probe Scope`, `ADwin Check` moved off-thread via `LifecycleRunner`, `ConsolePanel`) + hairline `QSplitter` + right vertical hairline split (`Detected Serial Ports` table with `StatusStyle` chips + `Selected Port Details` copyable card). Remove auto-sweep on launch (show clear hint label + `Sweep Ports` button).

---

### Batch 2 — Motion, Stage & Vision

#### 6. `updown_control` (Tier A — Full `CardWorkspace`)
- **Current problems (`RapidPy/updown_control/updown_control/app.py`):**
  1. Zero splitters and fixed column width clamps (`1,156px`) cause an abrupt 4-tab cliff at `1200px`.
  2. Fragmented safety UI: three stacked safety text widgets (`SafetyBanner`, unstyled `_safety_line`, `safety_label`) and two separate `Recover` buttons in different cards.
  3. ~220px of permanent top chrome (`QMenuBar` + `GlassHeader` + `SafetyBanner` + full-width Connections card) stays expanded even after connecting.
  4. Dead `_build_live_card`/`_build_plot_card` code, 335 lines of custom QSS, and DPI-fragile `setFixedHeight(25..28)` controls.
- **Target v2 layout:**
  - **Pinned top:** Remove single-purpose `QMenuBar`; `GlassHeader` (`Z AXIS`) + unified `SafetyBanner` + `TelemetryStrip` (Live Z counts/cm, Top Switch chip, MeasPos/Target, pinned `Stop Motion/Scan`, single consolidated `Recover / Verify Safe`).
  - **Workspace (3 cards, default `left: ["controls", "console"]`, `right: ["profile"]`):**
    - `controls` (`SideTabRail`: `Motion & Jog`, `Z Optimization Scan`, `Connections`, `Settings & Refs`).
    - `console` (`ConsolePanel`).
    - `profile` (hero `VerticalProfileWidget` + embedded Z-scan plot, `scrollable=False`, zero drop-shadow, `RapidTokens` colours). Delete dead `_build_live_card`/`_build_plot_card`.

#### 7. `changer_xy_control` (Tier A — Full `CardWorkspace`)
- **Current problems (`RapidPy/changer_xy_control/changer_xy_control/app.py`):**
  1. **Safety gap:** No always-visible `Stop / Halt Motion` button in the header or telemetry strip.
  2. Zero splitters and `1,136px` rigid 3-column minimum prevent expanding the 100-cup `StageScene` or 100-row calibration table.
  3. `Home Z` and `Home XY` buttons are duplicated across Left and Right columns.
  4. Largest custom QSS in the repo (430 lines), `-0.4pt` font hack, fixed `25–28px` button heights, and `QGraphicsDropShadowEffect` directly on interactive `StageScene` and `rightTabs`; `Activity Console` collapses to `64px`.
- **Target v2 layout:**
  - **Pinned top:** `GlassHeader` (`XY CHANGER`) + `SafetyBanner` + `TelemetryStrip` (X/Y/Z counts, Active/Nearest Cup, Limit-Switch chips, pinned `Halt Motion` (`danger-solid`), `Recover`).
  - **Workspace (3 cards, default `left: ["controls", "sheet"]`, `right: ["stage"]`):**
    - `controls` (`SideTabRail`: `Stage & Cup`, `Velocity & Jog`, `Connections & Interlock`, `Profile INI` — deduplicated `Home Z`/`Home XY`).
    - `stage` (hero `StageScene` 100-cup map, `scrollable=False`, zero drop-shadow, card header actions: `Move To Cup`, `Capture XY`).
    - `sheet` (tabbed `100-Cup Calibration` table with compact `24px` rows + `ConsolePanel`).

#### 8. `dc_motor_control` (Tier A — Full `CardWorkspace`)
- **Current problems (`RapidPy/dc_motor_control/dc_motor_control/app.py`):**
  1. **Safety gap:** No visible `Stop / Abort Motion` button despite driving 4 physical axes including 60 s spins (`cancel.set()` is only called in `closeEvent`).
  2. `_log()` overwrites `header.status_chip` with raw log lines, and `DC_MOTOR_GLASS_QSS` overrides `#statusChip` to static gray without semantic states.
  3. Five stacked `pyqtgraph` plots are crushed into `370px` inside a `QScrollArea` that fights wheel zoom.
  4. Non-resizable right column with `60–82px` console, raw `COM4` `QLineEdit`, and redundant `File -> Exit` menu bar.
- **Target v2 layout:**
  - **Pinned top:** Remove `QMenuBar`; `GlassHeader` (`DC MOTORS`, real semantic `status_chip`) + `SafetyBanner` + `TelemetryStrip` (Axis pos/err/torque pills, pinned `Stop / Abort Motion` (`danger-solid`), `Recover`).
  - **Workspace (3 cards, default `left: ["controls", "console"]`, `right: ["telemetry"]`):**
    - `controls` (`SideTabRail`: `Connection` with editable COM discovery combo + Refresh, `Axis & Move`, `Turning & Changer`, `Homing & Ops`).
    - `telemetry` (plot card with `SegmentedControl` `All | Pos & Err | Vel & Torque` + `Pause`/`Window`/`Clear` in card header — eliminates the cramped 5-plot scroll area, zero drop-shadow).
    - `console` (`ConsolePanel`).

#### 9. `webcam_viewer` (Tier C — Collapsible Side Column Only, NO Rearranging)
- **Current problems (`RapidPy/webcam_viewer/webcam_viewer/app.py`):**
  1. Connection state and resolution are duplicated in 6 places; snapshot updates desync from header/status bar.
  2. Non-collapsible `306–368px` left rail (including static `Operator Notes`) wastes 30% width when parked beside `changer_xy_control`.
  3. 344 lines of split QSS (`WEBCAM_WIDGET_QSS` + `WEBCAM_WINDOW_QSS`) plus inline `setStyleSheet` on LED updates; broken tab chain over snapshot button.
- **Target v2 layout:** Single-purpose video monitor — **NO card rearranging.**
  - **Pinned top:** `GlassHeader` (`XY STAGE CAMERA`, single authoritative `status_chip`, `Connect/Disconnect` + `Snapshot` quick actions in `trailing`, collapse-drawer toggle `‹`/`›`).
  - **Body:** Collapsible `280px` left drawer (`Camera Source`, `Capture`, compact `Feed Info`; move `Operator Notes` to a tooltip) + hairline `QSplitter` + full-bleed dark `#141013` viewport with corner resolution pill (zero drop-shadow). Keep `WebcamWidget` embeddable and leave video capture/scaling pipeline intact in Round 1.

---

### Batch 3 — Magnetics, Sensors & Data

#### 10. `vrm_logger` (Tier A — Full `CardWorkspace`, Canonical Single Design)
- **Current problems (`RapidPy/vrm_logger/vrm_logger/app.py` & `designs/`):**
  1. Fragmentation: default UI hides `HistoryView` and `MultiAxisPlotWidget`, while `umn_soft` + 5 prototype designs (~4,500 lines) diverge and crash on launch due to missing `read_delay_spin`.
  2. Global `app.setStyleSheet(...)` mutation (288 lines) + `header.status_chip.hide()` in default mode.
  3. **Safety bug in `umn_soft`:** `Stop` lives inside a closable `QDockWidget`.
  4. Yellow Y-axis curve on pale cream plot fails contrast; unbounded `console_output` crushed to `72px`.
- **Target v2 layout:** Consolidate default launch onto one canonical light-theme v2 window (no dark toggle; remove dead design-switcher hooks without needing a risky archive purge):
  - **Pinned top:** `GlassHeader` (`SQUID VRM`) with `SegmentedControl` (`Live | History`) + visible semantic `status_chip` (including `SIMULATED` when mock) + `TelemetryStrip` (X/Y/Z live moment pills, `Take Baseline`, `Start`, pinned `Stop Logging` (`danger-solid`)).
  - **Live mode (`CardWorkspace`, 3 cards, default `left: ["controls", "console"]`, `right: ["plot"]`):** `controls` (`SideTabRail`: `Connection`, `Acquisition & CSV`, `Calibration & INI`), `console` (`ConsolePanel`), `plot` (`MultiAxisPlotWidget` with Overlay/Split toggle in card header and `TOKENS.plot_pens` — maroon X, teal Y, `#B45309` ochre Z, zero drop-shadow).
  - **History mode (fixed hairline `QSplitter`):** Left sessions table + metadata over right decay comparison plot.

#### 11. `gaussmeter_control` (Tier A — Full `CardWorkspace`)
- **Current problems (`RapidPy/gaussmeter_control/gaussmeter_control/app.py`):**
  1. Broken `#console` / `#detailsPane` readability (yellow-on-white) and a jarring pitch-black plot inside a light card.
  2. Entire right workspace (nested splitters + `PlotWidget` + `QPlainTextEdit`) is wrapped in a `QScrollArea`, causing scroll/zoom conflicts.
  3. Sampling controls are split across header and cards; status is duplicated in 5 places; 257 lines of custom QSS + local `_set_semantic_chip` + clipped fixed-height `56px`/`78px` status boxes.
- **Target v2 layout:**
  - **Pinned top:** `GlassHeader` (`GAUSSMETER`, single authoritative `status_chip`) + `SafetyBanner` + `TelemetryStrip` (Live Field pill + mode/range, pinned `Stop Sampling`).
  - **Workspace (4 cards, default `left: ["controls", "console"]`, `right: ["live_sampling", "plot"]`):**
    - `controls` (`SideTabRail`: `Connection & Driver`, `Instrument Settings`, `Commands`).
    - `live_sampling`: Live Field hero readout (`32px` tabular maroon) + Sampling Session controls together.
    - `plot`: Light `#FFFDF9` `style_glass_plot` v2 canvas (units selector in card header, zero drop-shadow, `scrollable=False`).
    - `console`: Tabbed `ConsolePanel` (dark `#22191C`) + `Instrument Details` (light `#FFFDF9` key-value view). (Route connect/probe through `LifecycleRunner` where safe; do not rewrite the `gm0.dll` transport layer in this UI pass.)

#### 12. `susceptibility_meter` (Tier C — Fixed 2-Column Split + Collapsible Left Rail, NO Rearranging)
- **Current problems (`RapidPy/susceptibility_meter/app.py`):**
  1. Off-shell `QWidget` (not `QMainWindow`), no `GlassBackdrop`/`GlassHeader`, cross-imports `rapid_main.glass_theme`.
  2. Four full-width stacked cards with no scroll area starve the bottom plot and serial console to ~130px each; RS-232 bench diagnostics clutter the measurement screen.
  3. **Safety/responsiveness gap:** No in-window `Cancel` button for 51 s `Test MS2` / 31 s `Calibrate lag` probes (`_diagnostic_stop` exists only for `closeEvent`); unbounded console.
- **Target v2 layout:** Focused single-instrument tool — **NO full slot rearranging.**
  - **Pinned top:** `QMainWindow` + `install_glass_shell` (`MS2 SUSCEPTIBILITY`) + `SafetyBanner` + pinned `Cancel Probe / Stop Logging` button in `header.trailing` wired to `_diagnostic_stop`.
  - **Left column (`340px`, collapsible via `SideRail`):** `SideTabRail` (`Measure & CSV`, `Connection`, `RS-232 Diagnostics`).
  - **Right column (vertical hairline `QSplitter`):** Hero `32px` susceptibility readout + existing plot widget restyled to `TOKENS` (`#FFFDF9` canvas, SI/CGS-aware labels, zero drop-shadow) over `ConsolePanel` (2,000-block cap).

#### 13. `data_viewer` (Tier A — Full `CardWorkspace`)
- **Current problems (`RapidPy/data_viewer/data_viewer/app.py`):**
  1. Outer `QScrollArea` wraps 4 nested `QSplitter`s, 3–4 plots, a table, and a text browser, creating severe scroll/zoom conflicts.
  2. Repeated global `pg.setConfigOptions(...)` calls inside widget `__init__`s fight `_style_viewer_plot()`; 357 lines of custom QSS.
  3. Crowded 13-widget toolbar duplicates `File` menu actions; watch state repeated 3 times; non-collapsible left rail squeezes 4 plots at `1280×800`.
  4. Unescaped HTML interpolation in `_suggestion_text`; `Vector3DWidget` hardcodes `X/Y/Z` labels even in geographic/tilt frames.
- **Target v2 layout:**
  - **Pinned top:** `GlassHeader` (`DATA VIEWER`, `status_chip` for Auto-Watch/Loaded state) + compact single-row analysis bar (`Frame` `SegmentedControl`, `PCA Fit` range, `Anchor`, `Auto-Watch` toggle — removing duplicate File buttons already in `QMenuBar`).
  - **Workspace (4 cards, collapsible left rail, remove outer `QScrollArea`, default `left: ["specimens", "table"]`, `right: ["primary_plot", "secondary_plots"]`):**
    - `specimens`: Specimen list + Dataset summary & PCA fit + escaped plain-text Next-Step hint.
    - `table`: 8-column table (`scrollable=False`).
    - `primary_plot`: `SegmentedControl` `Zijderveld | 3D Vector | Susceptibility` in card header (zero drop-shadow, frame-aware 3D labels, no global `pg.setConfigOptions`).
    - `secondary_plots`: `SegmentedControl` `Stereonet | Intensity | Paleointensity` in card header (zero drop-shadow).

---

### Batch 4 — Main Suite & Offline Tools

#### 14. `rapid_main` (Tier B — Round-1 Scoped Shell, Theme & Safety Cleanup)
- **Current problems (`RapidPy/rapid_main/rapid_main/app.py`, `glass_theme.py`, `panels/*.py`):**
  1. >240px of vertical chrome bloat before content (`QMenuBar` + `54px` `QToolBar` + `SafetyBanner` + permanent `≥104px` `InstrumentMonitorPanel` + `TileFrame` bar + `QStatusBar`).
  2. Five conflicting stacked QSS layers + inline `setStyleSheet` overrides + dark-navy `#1f374a` `TwinCompactCard` clashing with warm glass.
  3. 9 of 10 `SettingsPanel` tabs lack `QScrollArea` and clip vertically; five staggered startup resize timers (`0..1400 ms`) fight window placement.
  4. `QGraphicsDropShadowEffect` on panels hosting live plots.
- **Target Round-1 v2 scope (deliberately bounded so 1 agent finishes Batch 4 cleanly):**
  - **Pinned top (never hidden/unpinned):** Compact `GlassHeader` (`44px`, keeping `flow_lbl` status chip, active sample/step pill, pinned `Pause`, solid-red `Halt`, `No-Comm` `simulated` chip) + `SafetyBanner` + `InstrumentMonitorPanel` with a **compact/expanded density toggle** (compact single-line mode keeps all hardware-state chips, interlock warnings, and `Stop`/`Halt`/`Recover` permanently visible while saving ~70px!).
  - **Theme & safety fixes:** Retire `rapid_main/glass_theme.py` overrides into shared `rapidpy_common` v2 tokens; replace `#1f374a` `TwinCompactCard` with warm glass; strip all `QGraphicsDropShadowEffect` calls from plot ancestors; wrap all 10 `SettingsPanel` tabs in `QScrollArea`; eliminate the 5 startup resize timers in favor of `layout_store.restore_window_geometry`.
  - **Explicitly deferred past Round 1:** Deep `tiling.py` rewrite, `MeasurementPanel` / `SampleQueuePanel` layout rebuild, and `TransverseScanDialog` redesign (keep `tiling.py` functional with shared token colours only).

#### 15. `settings_editor` (Tier C — Fixed 3-Pane Master-Detail + Collapsible Inspector, NO Card Swapping)
- **Current problems (`RapidPy/settings_editor/settings_editor/app.py`):**
  1. 3-column `QSplitter` (`931px` min width) wrapped inside a `QScrollArea` creates nested horizontal scrollbars.
  2. ~250px top chrome (Header + `RelayWiringSummary` + 3 KPI tiles + `commandBar`) squeezes the INI key/value table.
  3. Right column stacks Pre-Save Snapshots and Activity Log in a plain non-resizable `QVBoxLayout`; 340 lines of custom QSS; missing `Ctrl+S`, `Ctrl+O`, `Ctrl+F` shortcuts.
- **Target v2 layout:** Fixed master-detail structure — **NO card swapping.**
  - **Pinned top:** `GlassHeader` (`SETTINGS EDITOR`, compact `Open / Save / JSON` actions + `Ctrl+S`/`Ctrl+O`/`Ctrl+F`) + `SafetyBanner` + concise 1-line `RelayWiringSummary` strip (drop the 3 redundant KPI tiles).
  - **Body (remove outer `QScrollArea`):** Collapsible left `Sections` rail (`220px`) + hairline `QSplitter` + center INI table (`Key | Value` with header search filter) + hairline `QSplitter` + collapsible right inspector (`260px`, vertical hairline split between `Pre-Save Snapshots` and `ConsolePanel`). (Undo/Redo engine is out of scope for Round 1.)

#### 16. `system_shell` (Tier C — Fixed Responsive Launcher, NO Rearranging)
- **Current problems (`RapidPy/system_shell/system_shell/app.py`):**
  1. `_PANEL_GROUPS` lists only 9 apps, omitting 8 other standalone apps (`adwin_comms`, `settings_editor`, `rapid_main`, `data_viewer`, `webcam_viewer`, `usb234_output_test`, `manual_measurement_harness`, `sample_prep_queue_builder`).
  2. Hardcoded 3-column grid (`divmod(index, 3)`) clips cards on narrow windows instead of using `rapidpy_common.flow_layout.FlowLayout`.
  3. Three static vanity KPI tiles waste ~80px; 210 lines of custom QSS.
- **Target v2 layout:** Single-purpose app launcher — **NO card rearranging.**
  - **Pinned top:** `GlassHeader` (`RAPID SYSTEM SHELL`) with inline search/filter `QLineEdit` + `SafetyBanner` (remove vanity KPI strip).
  - **Body:** Responsive `rapidpy_common.flow_layout.FlowLayout` launcher grid covering all launchable apps (grouped by `Acquisition`, `Motion & Stage`, `AF & ADwin`, `Utilities`) + collapsible right drawer (`Workspace Safety Notes` + `ConsolePanel`).

#### 17. `manual_measurement_harness` (Tier D — Fixed Layout, NO Rearranging)
- **Current problems (`RapidPy/manual_measurement_harness/manual_measurement_harness/app.py`):**
  1. `Pause`, `Resume`, `Halt`, and `Run` buttons never toggle enabled/disabled state with worker lifecycle; custom QSS lacks `:disabled` styles.
  2. Static 42:58 `QHBoxLayout` instead of `QSplitter`; unbounded log with no Clear button; tab order contradicts visual field order (`output_dir` before `labels`); mixes `rapid_main.glass_theme` + `glass.py` (202 lines custom QSS).
- **Target v2 layout:** Offline test harness — **NO card rearranging or collapsible rails.**
  - **Pinned top:** `GlassHeader` (`WORKFLOW HARNESS`, persistent `SIMULATED — NoComm` chip + run-state chip, `Measure Holder`, `Run Workflow`, `Pause/Resume`, `Halt` with proper lifecycle gating and legible `:disabled` styles).
  - **Body:** Single hairline `QSplitter` between scrollable `Specimen & Sequence` form card (fixed tab order) and `ConsolePanel` (2,000-block cap).

#### 18. `sample_prep_queue_builder` (Tier C — Light Token & QSS Alignment, NO Rearranging)
- **Current state (`RapidPy/sample_prep_queue_builder/sample_prep_queue_builder/app.py`):** Offline CIT `.sam` and queue compiler that already uses `install_glass_shell` and `apply_glassmorphism_theme`, but carries ~280 lines of app-local QSS, a private `_set_semantic_chip` helper, and `apply_glass_shadow` calls.
- **Batch 4 delta:** Replace private `_set_semantic_chip` and local QSS with shared `rapidpy_common` v2 tokens (`TOKENS`, `set_status_chip`), remove `apply_glass_shadow` calls, and keep its existing split layout intact.

---

## 6. Acceptance Checklist & Verification Protocol

Every PR migrating Phase 0 or an app batch MUST pass all six verification gates before merge. **No test may open physical COM ports, ADwin, DAQ, gaussmeter, or live hardware** — run strictly under headless/mock backends (`QT_QPA_PLATFORM=offscreen` + `NoComm` / mock fixtures), using Python `unittest` / `pytest` + `PySide6.QtTest.QTest` (matching `RapidPy/rapid_main/tests/test_adwin_dock_layout.py` — no extra `pytest-qt` dependency required).

### 6.1 Automated Offscreen Render Gate (`1280×800` and `1680×940`)
Run offscreen tests (`QT_QPA_PLATFORM=offscreen`) capturing PNGs of every migrated window at:
1. **`1280×800`** — default layout, AND with `side_collapsed=True` (Tier A/C), AND with `SafetyBanner` / interlock banner visible.
2. **`1680×940`** — default layout, AND after a non-default card swap + split drag (Tier A).
- **Pass criteria:**
  - Zero visible non-scrolled child widgets clipped outside `win.rect()`.
  - Zero overlapping sibling cards/dividers in `CardWorkspace`.
  - Pinned safety controls (`Stop`/`Halt`, `Recover`, `SafetyBanner`, interlock banners, `header.status_chip`) are descendants of `centralWidget()` (NOT `CardWorkspace`), remain visible above `CardWorkspace` in every slot permutation and when `side_collapsed=True`, and have non-empty visible rects.
  - Visual inspection of rendered PNGs confirms zero unreadable text (no yellow-on-white console, no pitch-black plot in light card, no clipped buttons or hidden disabled/refused states).

### 6.2 Contrast Gate (WCAG AA Programmatic Check)
Unit-test `TOKENS` in `RapidPy/rapid_main/tests/test_design_tokens.py`:
- Compute WCAG 2.1 relative luminance contrast ratios for every foreground/background pair **against the worst-case tinted `GlassBackdrop` colour** (maroon blob peak `#EAD7D6`, gold blob peak `#FAECD0`, teal blob peak `#DDECE8`) blended under `glass` (`alpha 0.62`) and `glass_strong` (`alpha 0.84`).
- **Pass criteria:**
  - Normal body/control/chip/table/console text (`<18px`): **≥ 4.5:1** (`text` on `glass`, `text_muted` on `glass_strong`, every `status_*.fg` on `status_*.bg`, `console_fg` on `console_bg`, `accent_contrast` on `accent`).
  - Large headings (`≥18px` bold), UI boundaries (`focus_ring`, `focus_ring_on_solid`, active dividers), and every `plot_pens` curve against `plot_bg`: **≥ 3.0:1**.
  - Status indicators NEVER rely on colour alone (verified via `accessibleDescription` + non-empty label text on `set_status_chip`).

### 6.3 Keyboard & Focus Gate (`PySide6.QtTest.QTest`)
- `Tab` / `Shift+Tab` traverses visible controls in top-to-bottom, left-to-right visual order.
- Every focusable control has an explicit `:focus` border or `hasFocus()` painted ring (valid PySide6 QSS/QPainter — no CSS `outline-offset`).
- `HairlineDivider`: `Arrow` moves split by `16px`, `Shift+Arrow` moves by `40px`, `Home` and double-click reset to `default_splits`, `wheelEvent` is ignored.
- `SegmentedControl`: `ArrowLeft`/`ArrowRight`/`Home`/`End` switches active option; `SideTabRail`: `ArrowUp`/`ArrowDown` switches page.
- `CardWorkspace`: dragging + `Esc` cancels cleanly and restores `revealed_side`; `CardHeader` `Enter`/`Space`/`Shift+F10` opens the keyboard Move menu without adding a 3rd header button; `Ctrl+Shift+R` (`Reset Layout`) restores defaults and clears `"layout"` while preserving sibling config keys.
- `ask_close_unverified`: default button and `Esc` both resolve to `"cancel"`.

### 6.4 High-DPI Scaling Gate (`100%`, `125%`, `150%`)
Run offscreen layout assertions with `QT_SCALE_FACTOR=1.0`, `1.25`, and `1.5`:
- Zero `setFixedHeight(< 28)` calls on text-bearing buttons or inputs.
- Zero elided/truncated button labels or clipped channel names (`AOUT0`, `Pin 24`) at 150% scale.
- Painted grips, `Chevron` polylines, and `HairlineDivider` hairlines render with `Antialiasing`.
- Window bounds stay strictly within `screen.availableGeometry()` (`restore_window_geometry` + `clamp_window_to_screen`).

### 6.5 Performance & Shadow-Ban Gate (≥ 30 fps Dense Plots)
- **Zero-shadow assertion (every plot-bearing app in Batches 1–4):** Assert zero `QGraphicsDropShadowEffect` instances on any `pg.PlotWidget`, `pg.GraphicsLayoutWidget`, `StageScene`, `VerticalProfileWidget`, `WebcamWidget`, or any ancestor up to `QMainWindow`.
- **Shared `DensePlot` benchmark (Phase 0):** Load a 200,000-sample synthetic waveform into `DensePlot` at `1680×940`, drive 60 consecutive pan/zoom `setXRange` ticks via `QApplication.processEvents()`, and verify p95 frame time **< 33.3 ms (≥ 30 fps)** (60 fps / < 16.7 ms median target).
- **Console cap assertion:** Every migrated console enforces `maximumBlockCount() <= 5000` (default `2000`).

### 6.6 Layout Persistence & Hardware Safety Regression Gate
- Round-trip `snapshot() -> save_layout() -> load_layout() -> restore()` verifies identical slots, splits, collapsed flags, and tabs while preserving sibling JSON config keys (`board_num`, `legacy_relay_settings`); corrupt/outdated v1 JSON and off-screen geometry safely fall back or clamp without raising.
- `restore_window_geometry()` is preserved across `showEvent()` (never overwritten by `_WindowBoundsGuard` or startup resize timers).
- Zero hardware calls execute synchronously on the Qt GUI thread during connection/probe/closeout flows.

---

## Review Log

- Replaced stale `wt/tester-layout`, `wt-tabs/...`, and `wt-ui/...` branch assumptions with the actual built-and-tested `adwin_comms/app.py` and `adwin_comms/workspace.py` reference implementation.
- Mapped every class, constant, and behavior from `adwin_comms/workspace.py` (`Workspace`->`CardWorkspace`, `Card`->`GlassCard`, `Divider`->`HairlineDivider`, `DEFAULT_SPLITS["columns"]=0.41`, `min_width=344`/`440`, small-screen `sum+48` fallback, `revealed_side` drag reveal, `(14,0,9,0)` header margins, `(15,20)` grip dots) and explicitly documented every intentional enhancement (`StrongFocus` keyboard Move menu, `Shift+Arrow`/double-click divider reset, rotated `SideRail` label, `layoutChanged` signal).
- Preserved `test_adwin_dock_layout.py`'s `[side, toggle]` header-button contract by triggering the keyboard Move menu from `CardHeader` (`Enter`/`Space`/`Shift+F10`/right-click) instead of adding a third header button.
- Fixed `layout_store.py` to merge/clear only `"layout"` and `legacy_keys` via `QSaveFile` while preserving sibling JSON keys (`board_num`, `legacy_relay_settings`), aligned split validation to `0 < split < 1`, documented the `"tabs"` migration delta from `adwin_comms`, and integrated `clamp_window_to_screen` with `_WindowBoundsGuard`.
- Added missing API specifications, types, attributes, and import DAG (`StatusStyle`, `CardSpec.draggable`, `CardSpec.collapse_target_name`, `CardWorkspace.set_split`, `SideTabRail` 4-tuple tooltips, `PlotReadoutRow`, `GlassHeader`/`install_glass_shell` backward-compatible kwargs, 2/3/4-card slot invariants, and 250ms debounced + `closeEvent` save ownership).
- Replaced invalid CSS-in-QSS rules (`outline` on solid buttons -> `border: 2px solid #FDB515`; `opacity: 0.45` -> explicit `rgba(...)` disabled colours) and tightened `text_faint` usage to non-text affordances/placeholders only.
- Strengthened safety rules: explicitly forbade hiding/disguising `:disabled` or `[refused="true"]` states (adopting dashed borders for `#safetyStop`/`#safetyRecover:disabled` and red border+tint for refused inputs), banned both `glass.apply_glass_shadow` and `ui.apply_card_shadow` on live plots/ancestors (and removed `apply_glass_shadow` from `GlassHeader`), required `rapid_main`'s `InstrumentMonitorPanel` compact mode to keep all safety chips/interlocks/`Stop`/`Recover` visible, and mandated high-contrast energized channel styling in `usb234_output_test`.
- Eliminated GrainAtlas blue drift: replaced electric blue `#2563EB` in `plot_pens` with RAPID's muted `#3B5BA9` (`glass.py:38`), added Deep Teal `status_info` for info banners (forbidding blue), and added an explicit anti-drift ban against GrainAtlas blue/cool-slate tokens.
- Cut Round-1 over-scope and gold-plating: removed Dark Theme (`DARK_TOKENS`, `theme="dark"`, `vrm_logger` dark toggle), removed `FloatingToolPanel`, removed redundant `apply_rapid_theme` / `IconButton` / `EmptyStateWidget` / `BusyBanner` / `PlotCard` wrappers, simplified `af_tuner` and `vrm_logger` History views to fixed splitters, removed `settings_editor` Undo/Redo and `webcam_viewer` scaler rewrite, and switched test gates from `pytest-qt` / nonexistent `rapidpy_common/tests/` to repo-native `QTest` in `RapidPy/rapid_main/tests/`.
- Added missing 18th app (`sample_prep_queue_builder`), fixed `updown_control`'s "4 cards" vs 3-card contradiction, cited existing `rapidpy_common.flow_layout.FlowLayout` for `system_shell`, and rebalanced Batches 1–4 (with Round-1-scoped `rapid_main`) so one agent can complete each batch after Phase 0.
- Fixed two Phase 0 safety-visibility regressions verified in offscreen `after2_*` renders across `adwin_comms`, `af_tuner`, `updown_control`, `changer_xy_control`, and `rapid_main`:
  1. Added explicit disabled tokens (`disabled_text` ~45% contrast, `disabled_bg`, `disabled_border`, plus accent/danger variants) and complete `:disabled` QSS coverage in `glass.py` and `ui.py` for every `QPushButton` variant, `QToolButton` (fixing unstyled black-box rendering), `QLineEdit`/`QSpinBox`/`QDoubleSpinBox`/`QComboBox` (including subcontrols and `#card`-scoped inputs), `QCheckBox`/`QRadioButton` (label + indicator), `SegmentedControl`, `QTabBar::tab`, and `QLabel`; also ensured `adwin_comms` calls `_update_hw_enabled()` at the end of `_build_ui()` so hardware-gated controls (e.g. `Run Self-Test`) start disabled while disconnected.
  2. Restored high-salience warning/danger banners (`banner_warning` amber `rgba(253, 181, 21, 0.32)` / `#B7790A` border / bold `#5C3B00` text, `banner_danger` maroon-tinted `rgba(122, 2, 25, 0.20)` / `#8F1D2C` border / bold `#5C0012` text, plus high-contrast banner action buttons), replaced non-100 Qt QSS `font-weight` values (`550`/`620`/`650` -> `600`/`700`, which Qt previously ignored as `400`), and added offscreen rendered-pixel regression tests for disabled-control fade and amber/maroon banner fills while preserving WCAG AA contrast.
