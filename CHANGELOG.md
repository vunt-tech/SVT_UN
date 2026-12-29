# Changelog

## v1.2.2 — 2026-12-29 (20-Year Principal QA/PM Review & Multi-File UX Hardening)
### Fixed & Improved
- **Cross-Folder Multi-File Inputs (`SvtDockPaneViewModel.cs`, `SvtDockPaneView.xaml`, `excel_viewer.py`, `cli.py`):** Enabled `Multiselect = true` and added **`+ Thêm`** / **`✕`** buttons on Tabs `SQL`, `Excel`, and `Profiler` (`; `-delimited paths), full multi-file pass-through to `sql-inspect`, `sql-export-xlsx`, `excel-inspect`, `excel-export-xlsx`, `pmis-profile`, and `un-load`.
- **Self-Ingestion Guard & Generic Sheet-Name Isolation (`excel_viewer.py`, `pmis_profiler.py`, `un_loader.py`):** Folder scans in `pmis_profiler` and `un_loader` skip `SVT_UN`'s own generated workbooks (`Rejected_Rows*`, `PMIS_to_UN_Contract*`, `SVT_UN_Report*`, etc.); `routes_by_sname` fallback skips duplicate or generic `"Sheet1"/"Sheet2"/"Sheet3"` names across multiple files.
- **Data-Loss Prevention on Multi-Column `NOTES` & Attributes (`un_loader.py`):** Mapping multiple PMIS columns (e.g. `Thiết bị/Công trình` + `Ghi chú`) to `NOTES`/`GIS_NOTES` now concatenates non-empty values (`" | "`) instead of overwriting with blank/`None`; non-NOTES attributes never overwrite populated values with `None`; orphan `Trụ điện` merge emits `WARN-JOIN-01`.
- **`DRY-RUN` == `COMMIT` Parity (`un_loader.py`, `un_verifier.py`):** Fixed `UpdateAttributesOnly` `DRY-RUN` counts and added read-only `DELETE_RETIRED` preview counts; HTML & Excel Verifier reports now show both logical PMIS rows and extra UN split elements in the printed equation.
- **Friendly Excel File-Lock Error (`cli.py`):** Catches `PermissionError` and emits `ERR-FILE-LOCK` in Vietnamese when an output `.xlsx` is open in Microsoft Excel.
- **Gate Invalidation & UX Polish (`SvtDockPaneViewModel.cs`, `SvtDockPaneView.xaml`, `SvtModels.cs`, `DataViewerWindow.xaml/.cs`, `PreviewLayerService.cs`):**
  - Changing `TargetWorkspacePath`, `ProfilerInputPath`, or `ContractPath` immediately invalidates stale approval gates and clears cached `schema_audit` / `ServiceTerritory` bounds.
  - Wired `schema_audit_cache` reuse on `DRY-RUN` (local `SpatialReference(wkid)` + skipping empty SDE cursors for instant `<10s` preview runs), added `NAME_NOTE` across all `SVT_Preview.gdb` layers (`Preview_Poles`, `Preview_Devices`, `Preview_Lines`), live per-row target-field validation (`TargetFieldBorder` + `ValidationHint` tooltip), `↺ Bỏ duyệt`, 1-click `DataGridTemplateColumn` checkboxes, `IsSynchronizedWithCurrentItem="False"`, and `🔎` search labels.
  - Replaced silent no-ops on `Zoom ServiceTerritory`, `Mở Rejected_Rows.xlsx`, `Mở Báo cáo HTML/Excel/Thư mục`, and `Đẩy sang Profiler →` with clear Vietnamese warnings/feedback.
  - `DataViewerWindow`: disables toolbar buttons while busy, clears search on dataset switch, notes 5,000-row preview cap when filtering truncated tables, exports all multi-file Excel inputs, and shows status confirmation on `Đẩy sang Profiler →`.
  - `PreviewLayerService`: frames the union extent of ALL added preview layers instead of only the first layer.

## v1.2.1 — 2026-12-29 (Live SDE Fast-Audit, Locale-Safe & Audit Fix Edition)
### Fixed & Improved
- **Live Enterprise SDE Fast-Audit (`schema_audit.py`, `un_loader.py`, `cli.py`):** Replaced slow 49s recursive `arcpy.da.Describe(ds_path)` with `arcpy.Describe(ds_path).children` (reusing `ds_sr` and child FeatureClass list), replaced slow ~17s/class `arcpy.ListFields` with `da.Describe["fields"]` and ~2.7s `GetCount` with `SearchCursor(["OID@"])` fast count (~5x–8x faster live SDE audit), extracted `un_numeric_id` (e.g. `406`) in O(1) from system domain `<UnName>_<id>_AssociationStatus`, handled `ExportRules` `ERROR 002144` gracefully as `INFO` with O(1) read-only `UN_<id>_Rules` count fallback, and added optional `schema_audit_cache` reuse strictly for `DRY_RUN` (`COMMIT` always re-audits live).
- **O(1) UN Associations Lookup (`un_loader.py`):** `_find_un_associations_table` now resolves `UN_<id>_Associations` directly from domain metadata in O(1) before falling back to `ListTables` (restricting numeric fallback strictly to local GDBs, never remote `.sde`).
- **Multi-Batch Pole Fallback & Split-Child Equation Fix (`un_loader.py`):** Seeds `MultiHopSpatialIndex` and polyline builder from existing `StructureJunction` poles already committed in UN for equipment-only follow-up batches; prevents double-rejection of synthetic `is_split_child` (`_BUS`) rows when their parent `SPLIT_ASSEMBLY_JUNCTION` is rejected so `equation_ok` stays `True`; emits explicit `WARN-DOM-03` when a mapped `target_un_field` does not exist in its target UN class.
- **Strict Verifier Gate (`un_verifier.py`):** `passed` now requires topology and trace status not to start with `WARN`/`ERROR`, preventing false-green `PASS-LOAD-01`.
- **Large Pole Sheet Indexing (`pmis_profiler.py`):** Always indexes `is_pole` rows into `MultiHopSpatialIndex` even on sheets > 20,000 rows.
- **SQL & Excel Viewers (`sql_viewer.py`, `excel_viewer.py`):** Recursive `rglob("*.sql")` subfolder scanning + UI checkbox to exclude merged files (`*_all_*.sql`, persisted in `SessionStore`); `export_clean_excel` now supports folder input with automatic 31-char sheet-name deduplication.
- **C# Native ArcGIS Pro UX & Safety (`SvtDockPaneViewModel.cs`, `SvtDockPaneView.xaml`, `DataViewerWindow.xaml.cs`, `PythonBridge.cs`):**
  - Locale-safe `CultureInfo.InvariantCulture` parsing (with `,` → `.`) for `SnapToleranceText` and `OffsetRadiusText` (fixes `vi-VN` Windows `"0.50"` → `50.0m` bug).
  - Preserves `_Domain_Mapping` rows on Contract re-sign (`_loadedDomainMappings`).
  - Atomic busy lock (`Interlocked.CompareExchange`) + `IsEnabled="{Binding IsNotRunning}"` on Python action buttons + safe `currentProc` guard in `PythonBridge.cs`.
  - Native ArcGIS Pro `OpenItemDialog` (`ItemFilters.Geodatabases`) replacing `MessageBox Yes/No/Cancel` in `BrowseWorkspace()`.
  - `DataViewerWindow`: hides `Zoom →` button when `!HasZoom`, single-pass safe `RowFilter` escaping with 180ms `DispatcherTimer` debounce, and `Escape` key closes popup/window.
- **Live SDE Reachability Test (`test_phase1_viewers_and_audit.py`) & Phase 7 Suite (`test_phase7_v121_audit_fixes.py`):** Switched `EUNDemo_uno.sde` probe from hardcoded TCP `1433` (misses named instance `GISUAT` dynamic port) to `arcpy.Describe`, and added 6 regression tests covering all `v1.2.1` fixes.

## v1.2.0 — 2026-12-29 (Deep UN & Commercial UX Edition)
### Added & Upgraded
- **Anti-Stacking Radial Offset (`geometry_builder.py`):** Eliminates stacked-point UN errors by keeping 1 inline anchor (`CBD` / `_BUS` / `StructureJunction`) at `(X, Y)` and shifting co-located devices onto a deterministic circle (`R = 0.85m`) + emitting `JUNCTION_JUNCTION_CONNECTIVITY` Associations CSV & spider-leg links.
- **Auto Terminal Assignment (`geometry_builder.py` + `un_loader.py`):** Reads live `terminalConfigurations` from UN and writes integer `FROMDEVICETERMINAL` / `TODEVICETERMINAL` (`2wXFR`: `High=1`/`Low=2` by MV vs LV; `CBD`: `Source=1`/`Load=2`) onto `ElectricLine`.
- **1 → 2 Split (`SPLIT_ASSEMBLY_JUNCTION`) & Non-Spatial Object Tables (`un_loader.py` + `schema_audit.py`):** Splits a single TBA/RMU PMIS row into `ElectricAssembly` + internal `ElectricJunction` `_BUS` with `CONTAINMENT` association and exact `split_extra_points` ledger conservation; audits & loads `StructureJunctionObject`, `ElectricJunctionObject`, `StructureEdgeObject`, `ElectricEdgeObject`.
- **Network Rules Pre-Check & Auto-Disable Topology:** Exports UN rules read-only (`arcpy.un.ExportRules`) to flag uncovered `(Class, AG, AT)` pairs during `DRY-RUN`; auto-calls `DisableNetworkTopology` before bulk `COMMIT`.
- **Safe Retire Sync (`retire_mode`):** Supports `LOAD_WITH_STATUS`, `QUARANTINE_SKIP`, and `DELETE_RETIRED` (reverse dependency deletion inside `arcpy.da.Editor`).
- **Persistent Map Preview (`SVT_Preview.gdb` + `PreviewLayerService.cs`):** `DRY-RUN` generates `Preview_Poles`, `Preview_Devices`, `Preview_Lines`, and `Preview_Offset_Links`; C# renders them straight into `MapView.Active` under group layer `SVT_UN · Xem nháp DRY-RUN`.
- **Commercial WPF UX Upgrades:** Editable `ComboBox` dropdowns + Sheet filter + search + `✓ Duyệt Sheet đang chọn` on Tab `Mapping`; 6-step visual stepper + UN technical controls on Tab `Loader`; Zero-Leak 2-level Ledger Banner on Tab `Profiler`; automatic session persistence (`Services/SessionStore.cs` → `%LOCALAPPDATA%\SVT_UN\session.json`).

## v1.1.0 — 2026-12-29 (Zero-Leak Row-Level Edition)
### Added & Fixed
- **Stale XML Dimension Fix (`ws.reset_dimensions()`):** Reads 100% of rows/columns in `NPT\PMIS hieu chinh\*.xlsx` (previously truncated to cell `A1` in `openpyxl read_only=True`).
- **Streaming Zero-Leak Reader + Level-1 Physical Ledger (`excel_viewer.py`):** Streams large workbooks (`Vị trí- Dây.xlsx`, 206,626 rows) with low RAM, normalizes Unicode NFC & single-space pseudo-nulls, converts unformatted serial date floats (`44131.342...`), cleans ISO `.0` timestamps, strips EVN-ICT footer watermarks + Base64 signatures + `Tổng cộng` total rows, and asserts `physical_rows == preheader_rows + header_rows + blank_rows + footer_rows + data_rows` on EVERY sheet.
- **Multi-Hop Parent Spatial Index (`geometry_builder.py`):** Resolves 1–6 hop parent chains (`MBA → TBA → Vị trí`, `LBS → RMU → Vị trí`, `Mã tìm kiếm cha/thiết bị` aliases, and CPC backslash hierarchy paths `Vị trí lắp đặt`), detects scrap warehouse paths (`Kho thu hồi` / `nhập sai (xoá)`), merges `Trụ điện 22kV` attributes (`HEIGHT`, `POLE_USE`, `POLE_CATEGORY`, foundation notes) into parent `Vị trí 22kV` without duplicate points, adds `JUMP_LINE` length check & `PHASESNORMAL` bitmask coercion (`A=4, B=2, C=1, ABC=7`).
- **5-Sheet Actionable Quarantine Workbook (`Rejected_Rows.xlsx`):** `00_TONG_HOP_DOI_SOAT`, `01_THIEU_TOA_DO_ListNonLatLong`, `02_THIEU_TRUNG_MA_PMIS`, `03_NGOAI_VUNG_ServiceTerritory`, `04_LOI_DOMAIN_KHO_THU_HOI`.
- **23-Sheet SPC Raw Mapping & Exact Split Accounting:** Routes `Trụ điện 22kV` → `MERGE_INTO:StructureJunction`, accessory sheets → `NON_SPATIAL_SKIP`, exports both `STRUCTURAL_ATTACHMENT` and `CONTAINMENT` Associations CSVs, and tracks `split_extra_segments` explicitly so Level-2 equation always matches 100%.
- Verified against ALL **21 Excel files (`429,433` physical rows)** in `c:\GIS\Data` and real 23-sheet Đà Lạt `SPC\Raw` E2E load into isolated Staging Mobile GDB Utility Network.

## v1.0.0 — 2026-12-28
### Added
- Native ArcGIS Pro 3.8 Add-in `SVT_UN.esriAddinX` (Zero-Install embedded Python engine under `Install/python/`).
- Ribbon tab **`SVT_UN`** (4 groups / 7 large buttons, no numeric prefixes) + 7-tab Dockpane + native virtualized `ProWindow` Data Viewer (`FrozenColumnCount` pinning, `Ctrl+B` collapsible sidebar, `Ctrl+F` search, column picker, live `Zoom →`, Excel export).
- **SQL Viewer (`sql_viewer.py`):** Read-only T-SQL parser, WKT bounds extraction, 3-layer verified Excel exporter.
- **Excel Viewer (`excel_viewer.py`):** `.xls`/`.xlsx` reader, auto-header detector, 17 PMIS Common Core detector, Vietnam Lat/Lon swap detector, clean `.xlsx` exporter.
- **Schema Inspector (`schema_audit.py`):** Read-only UN audit (`CRS`, `Z/M`, `ServiceTerritory`, Subtypes, Domains, `ASSETTYPE <= 1023`, `SplitPolicy`, Tiers, `ERR-SCHEMA-01` lock, multi-sheet Excel report).
- **PMIS Profiler (`pmis_profiler.py`):** Read-only profiling (`ERR-KEY-04`, `ERR-GEO-01`, `WARN-GEO-03`, `WARN-JOIN-01`, `Rejected_Rows.xlsx`).
- **Mapping Studio (`mapping_studio.py`):** Vietnamese fuzzy matcher (handles typos like `Mã đườn dây`), Excel Contract with `DataValidation` dropdowns, canonical SHA-256 tamper-evident Approval Hash.
- **UN Loader (`un_loader.py` + `geometry_builder.py`):** 3-Gate COMMIT lock, `O(1)` Auto-Join X/Y, `STTPMIS`/tree-ordered `Polyline Z`, dynamic SR + automatic Datum transformation, controlled snapping (`<= 0.50m`) & inline line splitting, fast `SHAPE@XYZ`, `update_attributes_only` mode, idempotent `UPSERT` preserving `GlobalID` inside `arcpy.da.Editor`, `ImportAssociations`, optional `ImportSubnetworkControllers`, graceful cancel rollback.
- **Topology Verifier (`un_verifier.py`):** `EnableNetworkTopology` (`ONLY_ERRORS` / `ENABLE_TOPO`), `ValidateNetworkTopology`, Dirty Areas/Errors with WGS84 Zoom, `Connected Trace`, 1-1 equation verification, HTML & Excel reconciliation reports.
- 10 standardized message codes + collapsible Console + micro-controls (`↻`, `?`, `■ Hủy an toàn`, `⧉ Copy Log`, `📂 Log`).
