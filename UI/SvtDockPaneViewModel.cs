using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using ArcGIS.Desktop.Catalog;
using ArcGIS.Desktop.Core;
using ArcGIS.Desktop.Framework;
using ArcGIS.Desktop.Framework.Contracts;
using Microsoft.Win32;
using SVT_UN.Models;
using SVT_UN.Services;
using RelayCommand = SVT_UN.Models.RelayCommand;

namespace SVT_UN.UI
{
    public class SvtDockPaneViewModel : DockPane
    {
        private const string DockPaneId = "SVT_UN_MainDockPane";
        private const string AllSheetsToken = "-- Tất cả Sheet --";

        private int _selectedTabIndex;
        private int _consoleTabIndex;
        private bool _isConsoleExpanded = true;
        private bool _isRunning;
        private int _pythonBusy;
        private double _progressPct;
        private string _progressText = "";
        private string _logFilter = "ALL";
        private string _logSearchText = "";

        private string _sqlInputPath = @"c:\GIS\TrungThe\insert_tuyen_471.sql";
        private bool _sqlExcludeMerged = true;
        private string _excelInputPath = @"c:\GIS\Data\SPC\Raw\5_6111466534943598770.xlsx";
        private string _targetWorkspacePath = @"c:\GIS\un_pilot\EUNDemo_uno.sde";
        private string _profilerInputPath = @"c:\GIS\Data\SPC\Raw\5_6111466534943598770.xlsx";
        private string _contractPath = "";
        private string _snapToleranceText = "0.50";
        private string _offsetRadiusText = "0.85";
        private string _antiStackingMode = "RADIAL_OFFSET";
        private string _retireMode = "LOAD_WITH_STATUS";
        private bool _autoDisableTopology = true;
        private bool _updateAttributesOnly;
        private bool _runTopologyCheck = true;
        private bool _onlyGenerateErrors;
        private bool _runTraceCheck = true;

        private string _selectedMappingSheetFilter = AllSheetsToken;
        private string _mappingSearchText = "";

        private string _sqlSummaryText = "";
        private string _excelSummaryText = "";
        private string _schemaBannerText = "Nhấn 'Kiểm tra Schema (Read-Only)' để kiểm định thực tế UN đích.";
        private string _schemaBannerBg = "#EFF6FF";
        private string _schemaBannerBorder = "#93C5FD";
        private string _schemaBannerFg = "#1E3A8A";
        private string _physicalLedgerSummaryText = "Chưa quét — Sổ cái 2 tầng sẽ chứng minh 0 dòng bị lọt sau khi chạy Profiler.";
        private string _rejectedXlsxPath = "";
        private string _lastAuditJsonPath = "";
        private string _lastBatchId = "";
        private string _lastPreviewGdbPath = "";
        private string _lastReportHtmlPath = "";
        private string _lastReportXlsxPath = "";
        private string _lastDryRunReceipt = "";
        private string _loaderSummaryText = "Sẵn sàng chạy DRY-RUN (100% chỉ-đọc, chưa ghi dữ liệu).";
        private string _verifierSummaryText = "Chưa chạy kiểm định Topology & Đối soát.";
        private int _activeLoaderStep;

        private ViewerDataset _sqlDataset;
        private ViewerDataset _excelDataset;
        private DataViewerWindow _sqlWindow;
        private DataViewerWindow _excelWindow;
        private JsonElement? _lastSchemaAuditJson;
        private JsonElement? _lastSchemaCatalog;
        private JsonElement? _lastServiceTerritoryBounds;
        private JsonElement? _lastProfileJson;
        private double[] _serviceTerritoryBoundsArr;
        private List<object> _loadedDomainMappings = new List<object>();

        private bool _gate1SchemaReady;
        private bool _gate2ContractSigned;
        private bool _gate3DryRunPassed;
        private string _contractHash = "";

        private string _kpiTotalRows = "0";
        private string _kpiCoordSplit = "0 / 0";
        private string _kpiWarnCount = "0";
        private string _kpiErrorCount = "0";
        private string _verReadTotal = "0";
        private string _verLoadedTotal = "0";
        private string _verSkippedTotal = "0";
        private string _verRejectedTotal = "0";

        public SvtDockPaneViewModel()
        {
            LoadSession();
            InitLookupLists();
            InitMessageSpecs();
            InitCommands();
            AddLog("INFO", "INF-INIT-00", "Init", "SVT_UN v1.2.5 đã khởi tạo (Single Add-In Button, Active/Hover Tabs, Smart Map Plot & Zero-Leak Engine).");
        }

        public static void ShowCurrent()
        {
            var pane = FrameworkApplication.DockPaneManager.Find(DockPaneId) as SvtDockPaneViewModel;
            pane?.Activate();
        }

        public static void Show(int tabIndex)
        {
            var pane = FrameworkApplication.DockPaneManager.Find(DockPaneId) as SvtDockPaneViewModel;
            if (pane == null) return;
            pane.SelectedTabIndex = tabIndex;
            pane.Activate();
        }

        #region Collections
        public ObservableCollection<ViewerTableSummary> SqlTables { get; } = new ObservableCollection<ViewerTableSummary>();
        public ObservableCollection<ViewerTableSummary> ExcelSheets { get; } = new ObservableCollection<ViewerTableSummary>();
        public ObservableCollection<SchemaCheckRow> SchemaChecks { get; } = new ObservableCollection<SchemaCheckRow>();
        public ObservableCollection<PmisSheetRow> ProfilerSheets { get; } = new ObservableCollection<PmisSheetRow>();
        public ObservableCollection<IssueRow> ProfilerIssues { get; } = new ObservableCollection<IssueRow>();
        public ObservableCollection<SheetRoutingRow> SheetRoutings { get; } = new ObservableCollection<SheetRoutingRow>();
        public ObservableCollection<FieldMapRow> FieldMappings { get; } = new ObservableCollection<FieldMapRow>();
        public ObservableCollection<FieldMapRow> FilteredFieldMappings { get; } = new ObservableCollection<FieldMapRow>();
        public ObservableCollection<string> MappingSheetFilterOptions { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> AvailableTargetClasses { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> AvailableTerminals { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> AvailableTargetFields { get; } = new ObservableCollection<string>();
        public ObservableCollection<string> AntiStackingOptions { get; } = new ObservableCollection<string> { "RADIAL_OFFSET", "NONE" };
        public ObservableCollection<string> RetireModeOptions { get; } = new ObservableCollection<string> { "LOAD_WITH_STATUS", "QUARANTINE_SKIP", "DELETE_RETIRED" };
        public ObservableCollection<DirtyAreaRow> DirtyAreas { get; } = new ObservableCollection<DirtyAreaRow>();
        public ObservableCollection<LogEntry> AllLogs { get; } = new ObservableCollection<LogEntry>();
        public ObservableCollection<LogEntry> FilteredLogs { get; } = new ObservableCollection<LogEntry>();
        public ObservableCollection<MessageSpecRow> MessageSpecs { get; } = new ObservableCollection<MessageSpecRow>();
        #endregion

        #region Properties
        public int SelectedTabIndex
        {
            get => _selectedTabIndex;
            set
            {
                if (_selectedTabIndex != value)
                {
                    _selectedTabIndex = value;
                    NotifyPropertyChanged();
                    NotifyPropertyChanged(nameof(ActiveTabTitle));
                }
            }
        }
        public string ActiveTabTitle => _selectedTabIndex switch
        {
            0 => "SQL Viewer",
            1 => "Excel Viewer",
            2 => "Schema Inspector",
            3 => "PMIS Profiler",
            4 => "Mapping Studio",
            5 => "UN Loader",
            6 => "Topology Verifier",
            _ => "SVT_UN",
        };
        public int ConsoleTabIndex { get => _consoleTabIndex; set { if (_consoleTabIndex != value) { _consoleTabIndex = value; NotifyPropertyChanged(); } } }
        public bool IsConsoleExpanded
        {
            get => _isConsoleExpanded;
            set { if (_isConsoleExpanded != value) { _isConsoleExpanded = value; NotifyPropertyChanged(); NotifyPropertyChanged(nameof(ConsoleToggleGlyph)); } }
        }
        public string ConsoleToggleGlyph => _isConsoleExpanded ? "▾ Thu gọn" : "▴ Mở Console";
        public string ConsoleHeaderTitle => $"Nhật ký & Quy chuẩn ({AllLogs.Count})";

        public bool IsRunning
        {
            get => _isRunning;
            set
            {
                if (_isRunning != value)
                {
                    _isRunning = value;
                    NotifyPropertyChanged();
                    NotifyPropertyChanged(nameof(IsNotRunning));
                    NotifyPropertyChanged(nameof(CanCommit));
                }
            }
        }
        public bool IsNotRunning => !_isRunning;
        public double ProgressPct { get => _progressPct; set { if (Math.Abs(_progressPct - value) > 0.01) { _progressPct = value; NotifyPropertyChanged(); } } }
        public string ProgressText { get => _progressText; set { _progressText = value; NotifyPropertyChanged(); } }

        public string HeaderSubtitle => $"Project: {Project.Current?.Name ?? "(chưa mở)"} · Đích: {Path.GetFileName(_targetWorkspacePath)}";
        public string ModeBadgeText => CanCommit ? "COMMIT SẴN SÀNG" : "DRY-RUN (CHỈ-ĐỌC)";
        public string ModeBadgeBg => CanCommit ? "#DCFCE7" : "#FEF3C7";
        public string ModeBadgeFg => CanCommit ? "#166534" : "#92400E";

        public string SqlInputPath { get => _sqlInputPath; set { _sqlInputPath = value; NotifyPropertyChanged(); SaveSession(); } }
        public bool SqlExcludeMerged { get => _sqlExcludeMerged; set { if (_sqlExcludeMerged != value) { _sqlExcludeMerged = value; NotifyPropertyChanged(); SaveSession(); } } }
        public string ExcelInputPath { get => _excelInputPath; set { _excelInputPath = value; NotifyPropertyChanged(); SaveSession(); } }
        public string TargetWorkspacePath
        {
            get => _targetWorkspacePath;
            set
            {
                if (!string.Equals(_targetWorkspacePath, value, StringComparison.OrdinalIgnoreCase))
                {
                    _targetWorkspacePath = value;
                    _gate1SchemaReady = false;
                    _gate3DryRunPassed = false;
                    _lastSchemaAuditJson = null;
                    _lastSchemaCatalog = null;
                    _lastServiceTerritoryBounds = null;
                    _serviceTerritoryBoundsArr = null;
                    _lastDryRunReceipt = "";
                    ValidateFieldMappingsAgainstSchema();
                    NotifyPropertyChanged();
                    NotifyPropertyChanged(nameof(HeaderSubtitle));
                    NotifyGates();
                    SaveSession();
                }
            }
        }
        public string ProfilerInputPath
        {
            get => _profilerInputPath;
            set
            {
                if (!string.Equals(_profilerInputPath, value, StringComparison.Ordinal))
                {
                    _profilerInputPath = value;
                    _lastProfileJson = null;
                    _gate3DryRunPassed = false;
                    _lastDryRunReceipt = "";
                    NotifyPropertyChanged();
                    NotifyGates();
                    SaveSession();
                }
            }
        }
        public string ContractPath
        {
            get => _contractPath;
            set
            {
                if (!string.Equals(_contractPath, value, StringComparison.Ordinal))
                {
                    _contractPath = value;
                    _gate2ContractSigned = false;
                    _gate3DryRunPassed = false;
                    _lastDryRunReceipt = "";
                    NotifyPropertyChanged();
                    NotifyGates();
                    SaveSession();
                }
            }
        }
        public string SnapToleranceText { get => _snapToleranceText; set { _snapToleranceText = value; NotifyPropertyChanged(); SaveSession(); } }
        public string OffsetRadiusText { get => _offsetRadiusText; set { _offsetRadiusText = value; NotifyPropertyChanged(); SaveSession(); } }
        public string AntiStackingMode { get => _antiStackingMode; set { _antiStackingMode = value; NotifyPropertyChanged(); SaveSession(); } }
        public string RetireMode { get => _retireMode; set { _retireMode = value; NotifyPropertyChanged(); SaveSession(); } }
        public bool AutoDisableTopology { get => _autoDisableTopology; set { _autoDisableTopology = value; NotifyPropertyChanged(); SaveSession(); } }
        public bool UpdateAttributesOnly { get => _updateAttributesOnly; set { _updateAttributesOnly = value; NotifyPropertyChanged(); SaveSession(); } }
        public bool RunTopologyCheck { get => _runTopologyCheck; set { _runTopologyCheck = value; NotifyPropertyChanged(); } }
        public bool OnlyGenerateErrors { get => _onlyGenerateErrors; set { _onlyGenerateErrors = value; NotifyPropertyChanged(); } }
        public bool RunTraceCheck { get => _runTraceCheck; set { _runTraceCheck = value; NotifyPropertyChanged(); } }

        public string SelectedMappingSheetFilter
        {
            get => _selectedMappingSheetFilter;
            set { _selectedMappingSheetFilter = value ?? AllSheetsToken; NotifyPropertyChanged(); RefreshFilteredMappings(); }
        }
        public string MappingSearchText
        {
            get => _mappingSearchText;
            set { _mappingSearchText = value ?? ""; NotifyPropertyChanged(); RefreshFilteredMappings(); }
        }

        public string SqlSummaryText { get => _sqlSummaryText; set { _sqlSummaryText = value; NotifyPropertyChanged(); NotifyPropertyChanged(nameof(HasSqlSummary)); } }
        public bool HasSqlSummary => !string.IsNullOrEmpty(_sqlSummaryText);
        public string ExcelSummaryText { get => _excelSummaryText; set { _excelSummaryText = value; NotifyPropertyChanged(); NotifyPropertyChanged(nameof(HasExcelSummary)); } }
        public bool HasExcelSummary => !string.IsNullOrEmpty(_excelSummaryText);

        public string SchemaBannerText { get => _schemaBannerText; set { _schemaBannerText = value; NotifyPropertyChanged(); } }
        public string SchemaBannerBg { get => _schemaBannerBg; set { _schemaBannerBg = value; NotifyPropertyChanged(); } }
        public string SchemaBannerBorder { get => _schemaBannerBorder; set { _schemaBannerBorder = value; NotifyPropertyChanged(); } }
        public string SchemaBannerFg { get => _schemaBannerFg; set { _schemaBannerFg = value; NotifyPropertyChanged(); } }
        public string PhysicalLedgerSummaryText { get => _physicalLedgerSummaryText; set { _physicalLedgerSummaryText = value; NotifyPropertyChanged(); } }

        public string KpiTotalRows { get => _kpiTotalRows; set { _kpiTotalRows = value; NotifyPropertyChanged(); } }
        public string KpiCoordSplit { get => _kpiCoordSplit; set { _kpiCoordSplit = value; NotifyPropertyChanged(); } }
        public string KpiWarnCount { get => _kpiWarnCount; set { _kpiWarnCount = value; NotifyPropertyChanged(); } }
        public string KpiErrorCount { get => _kpiErrorCount; set { _kpiErrorCount = value; NotifyPropertyChanged(); } }

        public string VerReadTotal { get => _verReadTotal; set { _verReadTotal = value; NotifyPropertyChanged(); } }
        public string VerLoadedTotal { get => _verLoadedTotal; set { _verLoadedTotal = value; NotifyPropertyChanged(); } }
        public string VerSkippedTotal { get => _verSkippedTotal; set { _verSkippedTotal = value; NotifyPropertyChanged(); } }
        public string VerRejectedTotal { get => _verRejectedTotal; set { _verRejectedTotal = value; NotifyPropertyChanged(); } }

        public string LoaderSummaryText { get => _loaderSummaryText; set { _loaderSummaryText = value; NotifyPropertyChanged(); } }
        public string VerifierSummaryText { get => _verifierSummaryText; set { _verifierSummaryText = value; NotifyPropertyChanged(); } }
        public bool HasPreviewGdb => !string.IsNullOrEmpty(_lastPreviewGdbPath) && Directory.Exists(_lastPreviewGdbPath);

        public string Step1Bg => StepBg(1);
        public string Step2Bg => StepBg(2);
        public string Step3Bg => StepBg(3);
        public string Step4Bg => StepBg(4);
        public string Step5Bg => StepBg(5);
        public string Step6Bg => StepBg(6);
        private string StepBg(int n) => _activeLoaderStep > n ? "#DCFCE7" : (_activeLoaderStep == n ? "#DBEAFE" : "#F1F5F9");

        public string MappingApprovalSummary
        {
            get
            {
                int total = FieldMappings.Count;
                int app = FieldMappings.Count(f => f.IsApproved);
                return total == 0 ? "Chưa có bảng ánh xạ — nhấn 'Gợi ý Mapping tự động'." : $"Đã duyệt: {app}/{total} dòng ánh xạ cột (Hiển thị: {FilteredFieldMappings.Count})";
            }
        }
        public string ContractHashDisplay => string.IsNullOrEmpty(_contractHash) ? "Contract Hash: (chưa ký duyệt)" : $"Contract Hash: #{_contractHash}";
        public string ContractBadgeText => _gate2ContractSigned ? "ĐÃ KÝ DUYỆT" : "CHƯA KÝ";
        public string ContractBadgeBg => _gate2ContractSigned ? "#DCFCE7" : "#FEF3C7";
        public string ContractBadgeFg => _gate2ContractSigned ? "#166534" : "#92400E";

        public bool CanCommit => !_isRunning && _gate1SchemaReady && _gate2ContractSigned && _gate3DryRunPassed;
        public string Gate1Text => _gate1SchemaReady ? "☑ Chốt 1 · Schema UN sẵn sàng (Subtype/Domain/Tiers PASS)" : "☐ Chốt 1 · Schema UN chưa đạt (ERR-SCHEMA-01 đang khóa COMMIT)";
        public string Gate1Color => _gate1SchemaReady ? "#166534" : "#991B1B";
        public string Gate2Text => _gate2ContractSigned ? $"☑ Chốt 2 · Contract đã ký duyệt (#{_contractHash})" : "☐ Chốt 2 · Contract chưa ký duyệt hoặc đã bị sửa đổi";
        public string Gate2Color => _gate2ContractSigned ? "#166534" : "#92400E";
        public string Gate3Text => _gate3DryRunPassed ? $"☑ Chốt 3 · DRY-RUN đã hoàn tất (Batch {_lastBatchId})" : "☐ Chốt 3 · Chưa chạy DRY-RUN cho phiên dữ liệu hiện tại";
        public string Gate3Color => _gate3DryRunPassed ? "#166534" : "#92400E";

        public string LogSearchText
        {
            get => _logSearchText;
            set { _logSearchText = value; NotifyPropertyChanged(); RefreshFilteredLogs(); }
        }
        #endregion

        #region Commands
        public ICommand GotoTabCommand { get; private set; }
        public ICommand ToggleConsoleCommand { get; private set; }
        public ICommand ShowHelpCommand { get; private set; }
        public ICommand CancelActiveCommand { get; private set; }
        public ICommand SetLogFilterCommand { get; private set; }
        public ICommand CopyLogCommand { get; private set; }
        public ICommand OpenLogFileCommand { get; private set; }
        public ICommand ClearLogCommand { get; private set; }
        public ICommand ZoomBoundsCommand { get; private set; }

        public ICommand BrowseSqlFileCommand { get; private set; }
        public ICommand AddSqlFileCommand { get; private set; }
        public ICommand ClearSqlPathCommand { get; private set; }
        public ICommand BrowseSqlFolderCommand { get; private set; }
        public ICommand InspectSqlCommand { get; private set; }
        public ICommand OpenSqlProWindowCommand { get; private set; }
        public ICommand ExportSqlExcelCommand { get; private set; }

        public ICommand BrowseExcelFileCommand { get; private set; }
        public ICommand AddExcelFileCommand { get; private set; }
        public ICommand ClearExcelPathCommand { get; private set; }
        public ICommand BrowseExcelFolderCommand { get; private set; }
        public ICommand InspectExcelCommand { get; private set; }
        public ICommand OpenExcelProWindowCommand { get; private set; }
        public ICommand ExportCleanExcelCommand { get; private set; }
        public ICommand PushExcelToProfilerCommand { get; private set; }

        public ICommand BrowseWorkspaceCommand { get; private set; }
        public ICommand RunSchemaAuditCommand { get; private set; }
        public ICommand ExportSchemaReportCommand { get; private set; }
        public ICommand ZoomServiceTerritoryCommand { get; private set; }

        public ICommand BrowseProfilerFileCommand { get; private set; }
        public ICommand AddProfilerFileCommand { get; private set; }
        public ICommand ClearProfilerPathCommand { get; private set; }
        public ICommand BrowseProfilerFolderCommand { get; private set; }
        public ICommand RunProfilerCommand { get; private set; }
        public ICommand ViewRejectedProWindowCommand { get; private set; }
        public ICommand OpenRejectedXlsxCommand { get; private set; }

        public ICommand ProposeMappingCommand { get; private set; }
        public ICommand QuickApproveCommand { get; private set; }
        public ICommand ApproveCurrentSheetCommand { get; private set; }
        public ICommand UnapproveFilteredCommand { get; private set; }
        public ICommand SignExportContractCommand { get; private set; }
        public ICommand LoadVerifyContractCommand { get; private set; }

        public ICommand RunDryRunCommand { get; private set; }
        public ICommand RunCommitCommand { get; private set; }
        public ICommand PreviewOnMapCommand { get; private set; }
        public ICommand RemovePreviewCommand { get; private set; }

        public ICommand RunVerifierCommand { get; private set; }
        public ICommand OpenReportHtmlCommand { get; private set; }
        public ICommand OpenReportXlsxCommand { get; private set; }
        public ICommand OpenReportFolderCommand { get; private set; }

        private void InitCommands()
        {
            GotoTabCommand = new RelayCommand(p => { if (int.TryParse(p?.ToString(), out int idx)) SelectedTabIndex = idx; });
            ToggleConsoleCommand = new RelayCommand(_ => IsConsoleExpanded = !IsConsoleExpanded);
            ShowHelpCommand = new RelayCommand(_ => { IsConsoleExpanded = true; ConsoleTabIndex = 1; });
            CancelActiveCommand = new RelayCommand(_ => { PythonBridge.RequestCancelActive(); AddLog("WARN", "WARN-DOM-03", "Cancel", "Đã gửi tín hiệu hủy an toàn..."); });
            SetLogFilterCommand = new RelayCommand(p => { _logFilter = p?.ToString() ?? "ALL"; RefreshFilteredLogs(); });
            CopyLogCommand = new RelayCommand(_ => CopyLogs());
            OpenLogFileCommand = new RelayCommand(_ => OpenPathSafe(PythonBridge.LogFilePath));
            ClearLogCommand = new RelayCommand(_ => { AllLogs.Clear(); RefreshFilteredLogs(); NotifyPropertyChanged(nameof(ConsoleHeaderTitle)); });
            ZoomBoundsCommand = new RelayCommand(async p => { if (p is double[] arr) await MapZoomService.ZoomToWgs84BoundsAsync(arr); });

            BrowseSqlFileCommand = new RelayCommand(_ => { var fs = PickFiles("SQL Scripts (*.sql)|*.sql"); if (fs.Length > 0) SqlInputPath = string.Join("; ", fs); });
            AddSqlFileCommand = new RelayCommand(_ => { var fs = PickFiles("SQL Scripts (*.sql)|*.sql"); if (fs.Length > 0) { SqlInputPath = AppendPaths(SqlInputPath, fs); AddLog("INFO", "INF-INIT-00", "SQL", $"Đã thêm {fs.Length} file (tổng {SplitInputPaths(SqlInputPath).Length} nguồn)."); } });
            ClearSqlPathCommand = new RelayCommand(_ => SqlInputPath = "");
            BrowseSqlFolderCommand = new RelayCommand(_ => { var p = PickFolder("Chọn thư mục chứa file .sql"); if (p != null) SqlInputPath = p; });
            InspectSqlCommand = new RelayCommand(async _ => await RunInspectSqlAsync(true));
            OpenSqlProWindowCommand = new RelayCommand(_ => ShowProWindow(true));
            ExportSqlExcelCommand = new RelayCommand(async _ => await RunExportSqlExcelAsync());

            BrowseExcelFileCommand = new RelayCommand(_ => { var fs = PickFiles("Excel (*.xlsx;*.xls)|*.xlsx;*.xls"); if (fs.Length > 0) ExcelInputPath = string.Join("; ", fs); });
            AddExcelFileCommand = new RelayCommand(_ => { var fs = PickFiles("Excel (*.xlsx;*.xls)|*.xlsx;*.xls"); if (fs.Length > 0) { ExcelInputPath = AppendPaths(ExcelInputPath, fs); AddLog("INFO", "INF-INIT-00", "Excel", $"Đã thêm {fs.Length} file (tổng {SplitInputPaths(ExcelInputPath).Length} nguồn)."); } });
            ClearExcelPathCommand = new RelayCommand(_ => ExcelInputPath = "");
            BrowseExcelFolderCommand = new RelayCommand(_ => { var p = PickFolder("Chọn thư mục Excel PMIS"); if (p != null) ExcelInputPath = p; });
            InspectExcelCommand = new RelayCommand(async _ => await RunInspectExcelAsync(true));
            OpenExcelProWindowCommand = new RelayCommand(_ => ShowProWindow(false));
            ExportCleanExcelCommand = new RelayCommand(async _ => await RunExportCleanExcelAsync());
            PushExcelToProfilerCommand = new RelayCommand(_ =>
            {
                if (string.IsNullOrWhiteSpace(ExcelInputPath)) { AddLog("WARN", "WARN-DOM-03", "Excel", "Chưa chọn nguồn Excel để đẩy sang Profiler."); return; }
                ProfilerInputPath = ExcelInputPath;
                SelectedTabIndex = 3;
                AddLog("INFO", "INF-INIT-00", "Excel", "Đã chuyển nguồn Excel sang Tab Profiler — nhấn 'Quét kiểm định PMIS' để bắt đầu.");
            });

            BrowseWorkspaceCommand = new RelayCommand(_ => BrowseWorkspace());
            RunSchemaAuditCommand = new RelayCommand(async _ => await RunSchemaAuditAsync());
            ExportSchemaReportCommand = new RelayCommand(async _ => await RunSchemaAuditAsync(true));
            ZoomServiceTerritoryCommand = new RelayCommand(async _ =>
            {
                if (_serviceTerritoryBoundsArr == null) { AddLog("WARN", "WARN-DOM-03", "Schema", "Chưa có biên ServiceTerritory — hãy chạy 'Kiểm tra Schema (Read-Only)' trước."); return; }
                await MapZoomService.ZoomToWgs84BoundsAsync(_serviceTerritoryBoundsArr);
            });

            BrowseProfilerFileCommand = new RelayCommand(_ => { var fs = PickFiles("Excel (*.xlsx;*.xls)|*.xlsx;*.xls"); if (fs.Length > 0) ProfilerInputPath = string.Join("; ", fs); });
            AddProfilerFileCommand = new RelayCommand(_ => { var fs = PickFiles("Excel (*.xlsx;*.xls)|*.xlsx;*.xls"); if (fs.Length > 0) { ProfilerInputPath = AppendPaths(ProfilerInputPath, fs); AddLog("INFO", "INF-INIT-00", "Profiler", $"Đã thêm {fs.Length} file (tổng {SplitInputPaths(ProfilerInputPath).Length} nguồn)."); } });
            ClearProfilerPathCommand = new RelayCommand(_ => ProfilerInputPath = "");
            BrowseProfilerFolderCommand = new RelayCommand(_ => { var p = PickFolder("Chọn thư mục Excel PMIS"); if (p != null) ProfilerInputPath = p; });
            RunProfilerCommand = new RelayCommand(async _ => await RunProfilerAsync());
            ViewRejectedProWindowCommand = new RelayCommand(async _ => await RunInspectRejectedInProWindowAsync());
            OpenRejectedXlsxCommand = new RelayCommand(_ => OpenPathOrWarn(_rejectedXlsxPath, "Profiler", "Chưa có Rejected_Rows.xlsx — hãy chạy 'Quét kiểm định PMIS' hoặc 'DRY-RUN' trước."));

            ProposeMappingCommand = new RelayCommand(async _ => await RunProposeMappingAsync());
            QuickApproveCommand = new RelayCommand(_ => RunQuickApprove(false));
            ApproveCurrentSheetCommand = new RelayCommand(_ => RunQuickApprove(true));
            UnapproveFilteredCommand = new RelayCommand(_ => RunUnapproveFiltered());
            SignExportContractCommand = new RelayCommand(async _ => await RunSignAndExportContractAsync());
            LoadVerifyContractCommand = new RelayCommand(async _ => await RunLoadVerifyContractAsync());

            RunDryRunCommand = new RelayCommand(async _ => await RunUnLoadAsync("DRY_RUN"));
            RunCommitCommand = new RelayCommand(async _ => await RunUnLoadAsync("COMMIT"));
            PreviewOnMapCommand = new RelayCommand(async _ => await LoadPreviewOnMapAsync());
            RemovePreviewCommand = new RelayCommand(async _ => { var ok = await PreviewLayerService.RemovePreviewGroupAsync(); AddLog("INFO", "INF-INIT-00", "Preview", ok ? "Đã xóa nhóm lớp xem nháp trên bản đồ." : "Không có nhóm lớp xem nháp nào."); });

            RunVerifierCommand = new RelayCommand(async _ => await RunVerifierAsync());
            OpenReportHtmlCommand = new RelayCommand(_ => OpenPathOrWarn(_lastReportHtmlPath, "Verifier", "Chưa có báo cáo HTML — hãy chạy 'Chạy Validate & Trace' trước."));
            OpenReportXlsxCommand = new RelayCommand(_ => OpenPathOrWarn(_lastReportXlsxPath, "Verifier", "Chưa có báo cáo Excel — hãy chạy 'Chạy Validate & Trace' trước."));
            OpenReportFolderCommand = new RelayCommand(_ =>
            {
                var p = !string.IsNullOrEmpty(_lastReportHtmlPath) ? Path.GetDirectoryName(_lastReportHtmlPath) : "";
                OpenPathOrWarn(p, "Verifier", "Chưa có thư mục báo cáo — hãy chạy 'Chạy Validate & Trace' trước.");
            });
        }
        #endregion

        #region Session & Lookups
        private void LoadSession()
        {
            var s = SessionStore.Load();
            if (!string.IsNullOrEmpty(s.SqlInputPath)) _sqlInputPath = s.SqlInputPath;
            _sqlExcludeMerged = s.SqlExcludeMerged;
            if (!string.IsNullOrEmpty(s.ExcelInputPath)) _excelInputPath = s.ExcelInputPath;
            if (!string.IsNullOrEmpty(s.TargetWorkspacePath)) _targetWorkspacePath = s.TargetWorkspacePath;
            if (!string.IsNullOrEmpty(s.ProfilerInputPath)) _profilerInputPath = s.ProfilerInputPath;
            if (!string.IsNullOrEmpty(s.ContractPath)) _contractPath = s.ContractPath;
            if (!string.IsNullOrEmpty(s.SnapToleranceText)) _snapToleranceText = s.SnapToleranceText;
            if (!string.IsNullOrEmpty(s.OffsetRadiusText)) _offsetRadiusText = s.OffsetRadiusText;
            if (!string.IsNullOrEmpty(s.AntiStackingMode)) _antiStackingMode = s.AntiStackingMode;
            if (!string.IsNullOrEmpty(s.RetireMode)) _retireMode = s.RetireMode;
            _autoDisableTopology = s.AutoDisableTopology;
            _updateAttributesOnly = s.UpdateAttributesOnly;
        }

        private void SaveSession()
        {
            SessionStore.Save(new SvtSessionState
            {
                SqlInputPath = _sqlInputPath,
                SqlExcludeMerged = _sqlExcludeMerged,
                ExcelInputPath = _excelInputPath,
                TargetWorkspacePath = _targetWorkspacePath,
                ProfilerInputPath = _profilerInputPath,
                ContractPath = _contractPath,
                SnapToleranceText = _snapToleranceText,
                OffsetRadiusText = _offsetRadiusText,
                AntiStackingMode = _antiStackingMode,
                RetireMode = _retireMode,
                AutoDisableTopology = _autoDisableTopology,
                UpdateAttributesOnly = _updateAttributesOnly,
            });
        }

        private void InitLookupLists()
        {
            AvailableTargetClasses.Clear();
            foreach (var c in new[] {
                "StructureJunction", "MERGE_INTO:StructureJunction", "StructureLine", "StructureBoundary",
                "ElectricAssembly", "SPLIT_ASSEMBLY_JUNCTION", "ElectricLine", "ElectricDevice", "ElectricJunction",
                "StructureJunctionObject", "StructureEdgeObject", "ElectricJunctionObject", "ElectricEdgeObject",
                "NON_SPATIAL_SKIP", "IGNORE"
            }) AvailableTargetClasses.Add(c);

            AvailableTerminals.Clear();
            foreach (var t in new[] { "", "2wXFR", "CBD", "DT", "Single terminal" }) AvailableTerminals.Add(t);

            RebuildTargetFieldLookups();
            MappingSheetFilterOptions.Clear();
            MappingSheetFilterOptions.Add(AllSheetsToken);
        }

        private void RebuildTargetFieldLookups()
        {
            var set = new SortedSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "IGNORE", "PMIS_ID", "ASSETID", "POLE_NUMBER", "HEIGHT", "CIRCUITS", "POLE_USE", "POLE_CATEGORY",
                "CMIS_ID", "FMIS_ID", "SCADA_ID", "SERIAL_NUMBER", "RATED_POWER_KVA", "VECTOR_GROUP", "PHASESNORMAL",
                "RATED_CURRENT", "SHORT_CIRCUIT_I", "NOMINALVOLTAGE", "LINE_LENGTH_M", "MANUFACTURER", "OWNERSHIP",
                "LIFECYCLESTATUS", "INSTALLDATE", "NOTES", "GIS_NOTES", "SHAPE@X", "SHAPE@Y", "SHAPE@XY_STR",
                "JOIN_KEY:MA_VITRI", "SEARCH_ID", "PARENT_SEARCH_ID", "SORT_KEY:STTPMIS", "LINE_FROM", "LINE_TO",
            };
            if (_lastSchemaCatalog.HasValue && _lastSchemaCatalog.Value.TryGetProperty("classes", out var classes))
            {
                foreach (var clsProp in classes.EnumerateObject())
                {
                    if (clsProp.Value.TryGetProperty("fields", out var flds) && flds.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var f in flds.EnumerateArray())
                        {
                            var fn = GetStr(f, "name");
                            if (!string.IsNullOrEmpty(fn)) set.Add(fn);
                        }
                    }
                }
            }
            AvailableTargetFields.Clear();
            foreach (var f in set) AvailableTargetFields.Add(f);
        }
        #endregion

        #region Helpers
        private static void OnUi(Action action)
        {
            var disp = Application.Current?.Dispatcher;
            if (disp == null || disp.CheckAccess()) action();
            else disp.Invoke(action);
        }

        private void NotifySteps()
        {
            for (int i = 1; i <= 6; i++) NotifyPropertyChanged($"Step{i}Bg");
        }

        private void NotifyGates()
        {
            NotifyPropertyChanged(nameof(CanCommit));
            NotifyPropertyChanged(nameof(ModeBadgeText));
            NotifyPropertyChanged(nameof(ModeBadgeBg));
            NotifyPropertyChanged(nameof(ModeBadgeFg));
            NotifyPropertyChanged(nameof(Gate1Text));
            NotifyPropertyChanged(nameof(Gate1Color));
            NotifyPropertyChanged(nameof(Gate2Text));
            NotifyPropertyChanged(nameof(Gate2Color));
            NotifyPropertyChanged(nameof(Gate3Text));
            NotifyPropertyChanged(nameof(Gate3Color));
            NotifyPropertyChanged(nameof(MappingApprovalSummary));
            NotifyPropertyChanged(nameof(ContractHashDisplay));
            NotifyPropertyChanged(nameof(ContractBadgeText));
            NotifyPropertyChanged(nameof(ContractBadgeBg));
            NotifyPropertyChanged(nameof(ContractBadgeFg));
            NotifyPropertyChanged(nameof(HasPreviewGdb));
        }

        private void AddLog(string level, string code, string stage, string message, double[] zoom = null)
        {
            var (bg, fg) = LogEntry.ColorsFor(level);
            AddLogEntry(new LogEntry
            {
                Timestamp = DateTime.Now.ToString("HH:mm:ss"),
                Level = level,
                Code = code,
                Stage = stage,
                Message = message,
                BadgeBg = bg,
                BadgeFg = fg,
                ZoomBounds = zoom,
            });
        }

        private void AddLogEntry(LogEntry entry)
        {
            OnUi(() =>
            {
                AllLogs.Insert(0, entry);
                RefreshFilteredLogs();
                NotifyPropertyChanged(nameof(ConsoleHeaderTitle));
            });
        }

        private void RefreshFilteredLogs()
        {
            FilteredLogs.Clear();
            var q = (_logSearchText ?? "").Trim();
            foreach (var l in AllLogs)
            {
                if (_logFilter != "ALL" && !string.Equals(l.Level, _logFilter, StringComparison.OrdinalIgnoreCase)) continue;
                if (!string.IsNullOrEmpty(q) &&
                    !(l.Message ?? "").Contains(q, StringComparison.OrdinalIgnoreCase) &&
                    !(l.Code ?? "").Contains(q, StringComparison.OrdinalIgnoreCase)) continue;
                FilteredLogs.Add(l);
            }
        }

        private void RefreshFilteredMappings()
        {
            FilteredFieldMappings.Clear();
            var sf = _selectedMappingSheetFilter;
            var q = (_mappingSearchText ?? "").Trim();
            foreach (var f in FieldMappings)
            {
                if (!string.IsNullOrEmpty(sf) && sf != AllSheetsToken && !string.Equals(f.SourceSheet, sf, StringComparison.OrdinalIgnoreCase)) continue;
                if (!string.IsNullOrEmpty(q) &&
                    !(f.SourceCol ?? "").Contains(q, StringComparison.OrdinalIgnoreCase) &&
                    !(f.TargetCol ?? "").Contains(q, StringComparison.OrdinalIgnoreCase)) continue;
                FilteredFieldMappings.Add(f);
            }
            NotifyPropertyChanged(nameof(MappingApprovalSummary));
        }

        private void CopyLogs()
        {
            var sb = new StringBuilder();
            foreach (var l in FilteredLogs)
                sb.AppendLine($"[{l.Timestamp}] [{l.Code}] [{l.Stage}] {l.Message}");
            if (sb.Length > 0) Clipboard.SetText(sb.ToString());
            else AddLog("WARN", "WARN-DOM-03", "Console", "Không có dòng nhật ký nào khớp bộ lọc để copy.");
        }

        private static void OpenPathSafe(string path)
        {
            if (string.IsNullOrEmpty(path) || (!File.Exists(path) && !Directory.Exists(path))) return;
            Process.Start(new ProcessStartInfo { FileName = path, UseShellExecute = true });
        }

        private void OpenPathOrWarn(string path, string stage, string hint)
        {
            if (string.IsNullOrEmpty(path) || (!File.Exists(path) && !Directory.Exists(path)))
            {
                AddLog("WARN", "WARN-DOM-03", stage, hint);
                return;
            }
            OpenPathSafe(path);
        }

        public static string[] SplitInputPaths(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return Array.Empty<string>();
            var list = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var part in raw.Split(new[] { ';', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var cleaned = part.Trim().Trim('"');
                if (cleaned.Length > 0 && seen.Add(cleaned))
                    list.Add(cleaned);
            }
            return list.ToArray();
        }

        private static string AppendPaths(string current, IEnumerable<string> added)
        {
            var list = SplitInputPaths(current).ToList();
            var seen = new HashSet<string>(list, StringComparer.OrdinalIgnoreCase);
            foreach (var p in added ?? Array.Empty<string>())
            {
                var c = (p ?? "").Trim().Trim('"');
                if (c.Length > 0 && seen.Add(c)) list.Add(c);
            }
            return string.Join("; ", list);
        }

        private string[] ValidateExistingInputs(string rawPath, string stage)
        {
            var parts = SplitInputPaths(rawPath);
            if (parts.Length == 0)
            {
                AddLog("WARN", "WARN-DOM-03", stage, "Chưa chọn file hoặc thư mục nguồn.");
                return Array.Empty<string>();
            }
            var valid = parts.Where(p => File.Exists(p) || Directory.Exists(p)).ToArray();
            var missing = parts.Length - valid.Length;
            if (valid.Length == 0)
            {
                AddLog("ERROR", "ERR-SCHEMA-01", stage, $"Không tìm thấy đường dẫn nguồn hợp lệ: {parts[0]}");
                return Array.Empty<string>();
            }
            if (missing > 0)
                AddLog("WARN", "WARN-DOM-03", stage, $"Bỏ qua {missing} đường dẫn không tồn tại — tiếp tục với {valid.Length} nguồn hợp lệ.");
            return valid;
        }

        private static string PickFile(string filter)
        {
            var dlg = new OpenFileDialog { Filter = filter, CheckFileExists = true };
            return dlg.ShowDialog() == true ? dlg.FileName : null;
        }

        private static string[] PickFiles(string filter, bool multiselect = true)
        {
            var dlg = new OpenFileDialog { Filter = filter, CheckFileExists = true, Multiselect = multiselect };
            return dlg.ShowDialog() == true ? dlg.FileNames : Array.Empty<string>();
        }

        private static string PickFolder(string title)
        {
            var dlg = new OpenFolderDialog { Title = title };
            return dlg.ShowDialog() == true ? dlg.FolderName : null;
        }

        private void BrowseWorkspace()
        {
            var dlg = new OpenItemDialog
            {
                Title = "Chọn Workspace Utility Network (.sde / .geodatabase / .gdb)",
                MultiSelect = false,
                Filter = ItemFilters.Geodatabases,
            };
            if (dlg.ShowDialog() == true && dlg.Items?.FirstOrDefault() is Item item && !string.IsNullOrEmpty(item.Path))
                TargetWorkspacePath = item.Path;
        }

        private async Task<PythonResultEnvelope> CallPythonAsync(string command, object argsObj)
        {
            if (Interlocked.CompareExchange(ref _pythonBusy, 1, 0) != 0)
            {
                AddLog("WARN", "WARN-DOM-03", command, "Đang có tác vụ Python chạy — vui lòng chờ hoặc nhấn 'Hủy an toàn'.");
                return new PythonResultEnvelope { Success = false, ErrorCode = "BUSY", ErrorMessage = "Đang có tác vụ khác chạy." };
            }
            OnUi(() => { IsRunning = true; ProgressPct = 5; ProgressText = $"Đang gọi {command}..."; });
            try
            {
                var env = await PythonBridge.RunAsync(
                    command,
                    argsObj,
                    onProgress: (pct, stg, det) => OnUi(() =>
                    {
                        ProgressPct = pct;
                        ProgressText = $"{stg}: {det}";
                        if (command == "un-load")
                        {
                            for (int i = 1; i <= 6; i++)
                                if (stg.Contains($"Step {i}/6")) { _activeLoaderStep = i; NotifySteps(); }
                        }
                    }),
                    onLog: AddLogEntry);
                if (!env.Success)
                    AddLog(env.Cancelled ? "WARN" : "ERROR", env.ErrorCode ?? "ERR-RUNTIME", command, env.ErrorMessage);
                return env;
            }
            finally
            {
                Interlocked.Exchange(ref _pythonBusy, 0);
                OnUi(() => { IsRunning = false; ProgressPct = 0; ProgressText = ""; });
            }
        }

        private static string GetStr(JsonElement el, string prop, string def = "")
        {
            if (el.ValueKind != JsonValueKind.Object || !el.TryGetProperty(prop, out var p)) return def;
            return p.ValueKind == JsonValueKind.String ? p.GetString() : (p.ValueKind == JsonValueKind.Null ? def : p.ToString());
        }

        private static int GetInt(JsonElement el, string prop, int def = 0)
        {
            if (el.ValueKind != JsonValueKind.Object || !el.TryGetProperty(prop, out var p)) return def;
            return p.ValueKind == JsonValueKind.Number ? p.GetInt32() : def;
        }

        private static double[] GetDoubleArray(JsonElement el, string prop)
        {
            if (el.ValueKind != JsonValueKind.Object || !el.TryGetProperty(prop, out var p) || p.ValueKind != JsonValueKind.Array)
                return null;
            var arr = new double[p.GetArrayLength()];
            for (int i = 0; i < arr.Length; i++) arr[i] = p[i].GetDouble();
            return arr;
        }

        private string GetOutDir()
        {
            var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SVT_UN", "output");
            Directory.CreateDirectory(dir);
            return dir;
        }
        #endregion

        #region Viewers
        private ViewerDataset ParseViewerDataset(JsonElement data, string sourceType, string inputPath)
        {
            var paths = SplitInputPaths(inputPath);
            var sumName = paths.Length == 0
                ? ""
                : (paths.Length > 1 ? $"{paths.Length} nguồn ({Path.GetFileName(paths[0])}...)" : Path.GetFileName(paths[0]));
            var ds = new ViewerDataset { SourceType = sourceType, SourceSummary = sumName, InputPaths = paths.ToList() };
            if (data.TryGetProperty("tables", out var tables) && tables.ValueKind == JsonValueKind.Array)
            {
                foreach (var t in tables.EnumerateArray())
                {
                    var ts = new ViewerTableSummary
                    {
                        Key = GetStr(t, "key"), DisplayTitle = GetStr(t, "key"),
                        KindOrStrategy = sourceType == "SQL" ? GetStr(t, "kind") : GetStr(t, "coord_strategy"),
                        RowCount = GetInt(t, "row_count"),
                        ColCount = sourceType == "SQL" ? (t.TryGetProperty("columns", out var cc) ? cc.GetArrayLength() : 0) : GetInt(t, "col_count"),
                        HeaderRow = GetInt(t, "header_row", 1), SkippedRows = GetInt(t, "skipped_rows", 0),
                        CommonCoreMatched = GetInt(t, "common_core_matched", 0),
                        BoundsCount = sourceType == "SQL" ? GetInt(t, "bounds_count") : GetInt(t, "coord_ok_count"),
                        SwappedCount = GetInt(t, "swapped_latlon_count"), DuplicateCount = GetInt(t, "duplicate_id_count"),
                        FileName = GetStr(t, "file_name"), FilePath = GetStr(t, "file_path", inputPath),
                    };
                    if (t.TryGetProperty("columns", out var cols) && cols.ValueKind == JsonValueKind.Array)
                        foreach (var c in cols.EnumerateArray()) ts.Columns.Add(c.GetString());
                    if (t.TryGetProperty("rows", out var rows) && rows.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var r in rows.EnumerateArray())
                        {
                            var vr = new ViewerRowData
                            {
                                RowNo = GetInt(r, "_row_no"), RecordId = GetStr(r, "_id"), SourceFile = GetStr(r, "_source_file"),
                                LineNo = GetInt(r, "_line_no"), GeomStatus = GetStr(r, "_geom_status"), Bounds = GetDoubleArray(r, "_bounds"),
                            };
                            if (r.TryGetProperty("values", out var vals) && vals.ValueKind == JsonValueKind.Object)
                                foreach (var kv in vals.EnumerateObject())
                                    vr.Values[kv.Name] = kv.Value.ValueKind == JsonValueKind.String ? kv.Value.GetString() : kv.Value.ToString();
                            ts.Rows.Add(vr);
                        }
                    }
                    ds.Tables.Add(ts);
                }
            }
            return ds;
        }

        private string[] GetSqlExcludePatterns() =>
            SqlExcludeMerged ? new[] { "*_all_*.sql" } : Array.Empty<string>();

        private async Task RunInspectSqlAsync(bool openWindow)
        {
            var inputs = ValidateExistingInputs(SqlInputPath, "SQL");
            if (inputs.Length == 0) return;
            var excl = GetSqlExcludePatterns();
            var res = await CallPythonAsync("sql-inspect", new { inputs, max_preview_rows = 5000, exclude_patterns = excl });
            if (!res.Success) return;
            _sqlDataset = ParseViewerDataset(res.Data, "SQL", string.Join("; ", inputs));
            _sqlDataset.ExcludePatterns = excl.ToList();
            SqlTables.Clear();
            foreach (var t in _sqlDataset.Tables) SqlTables.Add(t);
            var sum = res.Data.GetProperty("summary");
            SqlSummaryText = $"Đã đọc {GetInt(sum, "file_count")} file → {GetInt(sum, "table_count")} bảng, {GetInt(sum, "row_count"):N0} dòng (lỗi cú pháp: {GetInt(sum, "parse_error_count")}).";
            if (openWindow) ShowProWindow(true);
        }

        private async Task RunInspectExcelAsync(bool openWindow)
        {
            var inputs = ValidateExistingInputs(ExcelInputPath, "Excel");
            if (inputs.Length == 0) return;
            var res = await CallPythonAsync("excel-inspect", new { inputs, max_preview_rows = 5000 });
            if (!res.Success) return;
            _excelDataset = ParseViewerDataset(res.Data, "EXCEL", string.Join("; ", inputs));
            ExcelSheets.Clear();
            foreach (var t in _excelDataset.Tables) ExcelSheets.Add(t);
            var sum = res.Data.GetProperty("summary");
            ExcelSummaryText = $"Đã đọc {GetInt(sum, "file_count")} file → {GetInt(sum, "sheet_count")} sheet, {GetInt(sum, "row_count"):N0} dòng dữ liệu (loại sạch {GetInt(sum, "footer_rows")} watermark/tổng cộng).";
            if (openWindow) ShowProWindow(false);
        }

        private void ShowProWindow(bool isSql)
        {
            var ds = isSql ? _sqlDataset : _excelDataset;
            if (ds == null) { AddLog("WARN", "WARN-DOM-03", isSql ? "SQL" : "Excel", "Chưa có dữ liệu — hãy nhấn nút 'Đọc' trước."); return; }
            OnUi(() =>
            {
                if (isSql)
                {
                    if (_sqlWindow != null && _sqlWindow.IsLoaded)
                    {
                        if (_sqlWindow.WindowState == WindowState.Minimized) _sqlWindow.WindowState = WindowState.Normal;
                        _sqlWindow.ApplyDataset(ds);
                        _sqlWindow.Activate();
                        return;
                    }
                    _sqlWindow = new DataViewerWindow(ds, null, async () => { await RunInspectSqlAsync(false); return _sqlDataset; }, AddLogEntry);
                    _sqlWindow.Closed += (_, _) => _sqlWindow = null;
                    _sqlWindow.Show();
                }
                else
                {
                    if (_excelWindow != null && _excelWindow.IsLoaded)
                    {
                        if (_excelWindow.WindowState == WindowState.Minimized) _excelWindow.WindowState = WindowState.Normal;
                        _excelWindow.ApplyDataset(ds);
                        _excelWindow.Activate();
                        return;
                    }
                    _excelWindow = new DataViewerWindow(ds, paths =>
                    {
                        ProfilerInputPath = paths != null && paths.Count > 0 ? string.Join("; ", paths) : ExcelInputPath;
                        SelectedTabIndex = 3;
                        AddLog("INFO", "INF-INIT-00", "Excel", "Đã đẩy danh sách nguồn Excel sang Tab Profiler — nhấn 'Quét kiểm định PMIS'.");
                    }, async () => { await RunInspectExcelAsync(false); return _excelDataset; }, AddLogEntry);
                    _excelWindow.Closed += (_, _) => _excelWindow = null;
                    _excelWindow.Show();
                }
            });
        }

        private async Task RunExportSqlExcelAsync()
        {
            var inputs = ValidateExistingInputs(SqlInputPath, "SQL");
            if (inputs.Length == 0) return;
            var dlg = new SaveFileDialog { Filter = "Excel (*.xlsx)|*.xlsx", FileName = "SVT_SQL_Export.xlsx" };
            if (dlg.ShowDialog() != true) return;
            var res = await CallPythonAsync("sql-export-xlsx", new { inputs, output_xlsx = dlg.FileName, exclude_patterns = GetSqlExcludePatterns() });
            if (res.Success) OpenPathSafe(dlg.FileName);
        }

        private async Task RunExportCleanExcelAsync()
        {
            var inputs = ValidateExistingInputs(ExcelInputPath, "Excel");
            if (inputs.Length == 0) return;
            var dlg = new SaveFileDialog { Filter = "Excel (*.xlsx)|*.xlsx", FileName = "SVT_PMIS_Clean.xlsx" };
            if (dlg.ShowDialog() != true) return;
            var res = await CallPythonAsync("excel-export-xlsx", new { inputs, output_xlsx = dlg.FileName });
            if (res.Success) OpenPathSafe(dlg.FileName);
        }
        #endregion

        #region Schema Audit & Profiler
        private bool ValidateWorkspacePath(string stage)
        {
            var ws = (TargetWorkspacePath ?? "").Trim();
            if (string.IsNullOrEmpty(ws))
            {
                AddLog("WARN", "WARN-DOM-03", stage, "Chưa chọn Workspace / Utility Network (.sde / .geodatabase / .gdb).");
                return false;
            }
            if (!File.Exists(ws) && !Directory.Exists(ws))
            {
                AddLog("ERROR", "ERR-SCHEMA-01", stage, $"Không tìm thấy file/thư mục DB: {ws}");
                return false;
            }
            return true;
        }

        private async Task RunSchemaAuditAsync(bool exportExcel = false)
        {
            if (!ValidateWorkspacePath("Schema")) return;
            string outXlsx = null;
            if (exportExcel)
            {
                var dlg = new SaveFileDialog { Filter = "Excel (*.xlsx)|*.xlsx", FileName = "SVT_Schema_Audit.xlsx" };
                if (dlg.ShowDialog() != true) return;
                outXlsx = dlg.FileName;
            }
            var res = await CallPythonAsync("schema-audit", new { workspace = TargetWorkspacePath, output_xlsx = outXlsx });
            if (!res.Success) return;

            _gate1SchemaReady = res.Data.TryGetProperty("schema_ready", out var sr) && sr.GetBoolean();
            _gate3DryRunPassed = false;
            _lastSchemaAuditJson = res.Data.Clone();
            if (res.Data.TryGetProperty("catalog", out var cat))
            {
                _lastSchemaCatalog = cat.Clone();
                RebuildTargetFieldLookups();
                ValidateFieldMappingsAgainstSchema();
                if (cat.TryGetProperty("terminal_configs", out var tcs) && tcs.ValueKind == JsonValueKind.Array)
                {
                    foreach (var tc in tcs.EnumerateArray())
                    {
                        var tn = GetStr(tc, "name");
                        if (!string.IsNullOrEmpty(tn) && !AvailableTerminals.Contains(tn)) AvailableTerminals.Add(tn);
                    }
                }
            }
            if (res.Data.TryGetProperty("service_territory_bounds", out var stb) && stb.ValueKind == JsonValueKind.Object)
            {
                _lastServiceTerritoryBounds = stb.Clone();
                _serviceTerritoryBoundsArr = new[] { stb.GetProperty("min_lon").GetDouble(), stb.GetProperty("min_lat").GetDouble(), stb.GetProperty("max_lon").GetDouble(), stb.GetProperty("max_lat").GetDouble() };
            }
            SchemaChecks.Clear();
            if (res.Data.TryGetProperty("checks", out var checks) && checks.ValueKind == JsonValueKind.Array)
                foreach (var c in checks.EnumerateArray())
                    SchemaChecks.Add(new SchemaCheckRow { Item = GetStr(c, "item"), Actual = GetStr(c, "actual"), Status = GetStr(c, "status"), BadgeBg = GetStr(c, "badge_bg", "#DBEAFE"), BadgeFg = GetStr(c, "badge_fg", "#1E40AF") });

            if (_gate1SchemaReady) { SchemaBannerText = "Schema UN đã sẵn sàng (Subtype, Domain, ASSETTYPE ≤ 1023 và Tiers đều PASS)."; SchemaBannerBg = "#F0FDF4"; SchemaBannerBorder = "#86EFAC"; SchemaBannerFg = "#166534"; }
            else { SchemaBannerText = "Phát hiện Schema UN chưa đủ Subtype/Domain/Tiers (ERR-SCHEMA-01) — Đã tự động khóa COMMIT."; SchemaBannerBg = "#FFFBEB"; SchemaBannerBorder = "#F59E0B"; SchemaBannerFg = "#92400E"; }
            NotifyGates();
            if (!string.IsNullOrEmpty(outXlsx) && File.Exists(outXlsx)) OpenPathSafe(outXlsx);
        }

        private async Task RunProfilerAsync()
        {
            var inputs = ValidateExistingInputs(ProfilerInputPath, "Profiler");
            if (inputs.Length == 0) return;
            _rejectedXlsxPath = Path.Combine(GetOutDir(), "Rejected_Rows.xlsx");
            object boundsObj = _lastServiceTerritoryBounds.HasValue ? JsonSerializer.Deserialize<object>(_lastServiceTerritoryBounds.Value.GetRawText()) : null;
            var res = await CallPythonAsync("pmis-profile", new { inputs, service_territory_bounds = boundsObj, rejected_xlsx_path = _rejectedXlsxPath });
            if (!res.Success) return;

            _lastProfileJson = res.Data.Clone();
            _rejectedXlsxPath = GetStr(res.Data, "rejected_xlsx", _rejectedXlsxPath);
            _gate3DryRunPassed = false;
            var sum = res.Data.GetProperty("summary");
            KpiTotalRows = $"{GetInt(sum, "total_rows"):N0}";
            KpiCoordSplit = $"{GetInt(sum, "direct_xy_rows"):N0} / {GetInt(sum, "auto_join_rows"):N0}";
            KpiWarnCount = $"{GetInt(sum, "warn_count"):N0}";
            KpiErrorCount = $"{GetInt(sum, "error_count"):N0}";

            bool ledOk = sum.TryGetProperty("all_ledgers_ok", out var lo) && lo.GetBoolean();
            string hopsTxt = res.Data.TryGetProperty("hop_stats", out var hs) ? hs.GetRawText() : "{}";
            PhysicalLedgerSummaryText =
                $"Sổ cái Zero-Leak 2 tầng: Vật lý={GetInt(sum, "physical_rows"):N0} | Dữ liệu={GetInt(sum, "total_rows"):N0} | Footer/WM={GetInt(sum, "footer_rows"):N0} | Trống={GetInt(sum, "blank_rows"):N0} | Multi-Hop={hopsTxt} | Kho thu hồi={GetInt(sum, "scrap_count")} · Khớp={(ledOk ? "✅ 100%" : "⚠ LỆCH")}";

            ProfilerSheets.Clear();
            if (res.Data.TryGetProperty("sheets", out var sheets) && sheets.ValueKind == JsonValueKind.Array)
                foreach (var s in sheets.EnumerateArray())
                    ProfilerSheets.Add(new PmisSheetRow { Key = GetStr(s, "key"), FileName = GetStr(s, "file_name"), SheetName = GetStr(s, "sheet_name"), HeaderRow = GetInt(s, "header_row", 1), CoordStrategy = GetStr(s, "coord_strategy"), RowCount = GetInt(s, "row_count"), MissingPkCount = GetInt(s, "missing_pk_count"), OobCount = GetInt(s, "oob_count"), JoinedOkCount = GetInt(s, "joined_ok_count"), JoinedMissCount = GetInt(s, "joined_miss_count") });

            ProfilerIssues.Clear();
            if (res.Data.TryGetProperty("issues", out var issues) && issues.ValueKind == JsonValueKind.Array)
                foreach (var i in issues.EnumerateArray())
                    ProfilerIssues.Add(new IssueRow { Code = GetStr(i, "code"), Severity = GetStr(i, "severity"), Title = GetStr(i, "title"), Detail = GetStr(i, "detail"), BadgeBg = GetStr(i, "badge_bg", "#FEE2E2"), BadgeFg = GetStr(i, "badge_fg", "#991B1B"), ZoomBounds = GetDoubleArray(i, "zoom") });
            NotifyGates();
        }

        private async Task RunInspectRejectedInProWindowAsync()
        {
            if (string.IsNullOrEmpty(_rejectedXlsxPath) || !File.Exists(_rejectedXlsxPath))
            {
                AddLog("WARN", "WARN-DOM-03", "Profiler", "Chưa có Rejected_Rows.xlsx — hãy chạy 'Quét kiểm định PMIS' hoặc 'DRY-RUN' trước.");
                return;
            }
            var res = await CallPythonAsync("excel-inspect", new { inputs = new[] { _rejectedXlsxPath }, max_preview_rows = 5000 });
            if (!res.Success) return;
            _excelDataset = ParseViewerDataset(res.Data, "EXCEL", _rejectedXlsxPath);
            _excelDataset.VerificationBadge = "Bảng lỗi cách ly Rejected_Rows.xlsx (100% chỉ-đọc trong ArcGIS Pro).";
            ShowProWindow(false);
        }
        #endregion

        #region Mapping Studio & Contract Hash
        private void InvalidateContractSignature() { _gate2ContractSigned = false; _gate3DryRunPassed = false; NotifyGates(); }

        private async Task RunProposeMappingAsync()
        {
            if (!_lastProfileJson.HasValue) { await RunProfilerAsync(); if (!_lastProfileJson.HasValue) return; }
            var res = await CallPythonAsync("mapping-propose", new
            {
                profile_result = JsonSerializer.Deserialize<object>(_lastProfileJson.Value.GetRawText()),
                schema_catalog = _lastSchemaCatalog.HasValue ? JsonSerializer.Deserialize<object>(_lastSchemaCatalog.Value.GetRawText()) : null,
            });
            if (!res.Success) return;
            ApplyContractJson(res.Data);
            SelectedTabIndex = 4;
        }

        private void ApplyContractJson(JsonElement c)
        {
            SheetRoutings.Clear();
            FieldMappings.Clear();
            MappingSheetFilterOptions.Clear();
            MappingSheetFilterOptions.Add(AllSheetsToken);

            if (c.TryGetProperty("sheet_routing", out var routes) && routes.ValueKind == JsonValueKind.Array)
            {
                foreach (var r in routes.EnumerateArray())
                {
                    var sname = GetStr(r, "source_sheet");
                    var row = new SheetRoutingRow
                    {
                        SourceSheet = sname, CoordStrategy = GetStr(r, "coord_strategy"),
                        TargetClass = GetStr(r, "target_un_class"), AssetGroup = GetStr(r, "asset_group"),
                        AssetType = GetStr(r, "asset_type"), TerminalConfig = GetStr(r, "terminal_config"),
                        Enabled = r.TryGetProperty("enabled", out var en) && en.GetBoolean(),
                    };
                    row.PropertyChanged += (_, _) => { InvalidateContractSignature(); ValidateFieldMappingsAgainstSchema(); };
                    SheetRoutings.Add(row);
                    if (!MappingSheetFilterOptions.Contains(sname)) MappingSheetFilterOptions.Add(sname);
                }
            }
            if (c.TryGetProperty("field_mappings", out var flds) && flds.ValueKind == JsonValueKind.Array)
            {
                foreach (var f in flds.EnumerateArray())
                {
                    var fm = new FieldMapRow
                    {
                        SourceSheet = GetStr(f, "source_sheet"), SourceCol = GetStr(f, "source_column"),
                        TargetCol = GetStr(f, "target_un_field"), RuleOrDomain = GetStr(f, "transform_or_domain"),
                        ConfidencePct = GetInt(f, "confidence_pct"), IsApproved = f.TryGetProperty("approved", out var ap) && ap.GetBoolean(),
                    };
                    fm.MappingEdited += () => { InvalidateContractSignature(); ValidateFieldMappingsAgainstSchema(); };
                    FieldMappings.Add(fm);
                }
            }
            _selectedMappingSheetFilter = AllSheetsToken;
            NotifyPropertyChanged(nameof(SelectedMappingSheetFilter));
            RefreshFilteredMappings();
            _loadedDomainMappings = new List<object>();
            if (c.TryGetProperty("domain_mappings", out var dms) && dms.ValueKind == JsonValueKind.Array)
            {
                foreach (var dm in dms.EnumerateArray())
                    _loadedDomainMappings.Add(JsonSerializer.Deserialize<object>(dm.GetRawText()));
            }
            _contractHash = GetStr(c, "contract_hash", "");
            _gate2ContractSigned = c.TryGetProperty("contract_signed", out var cs) && cs.GetBoolean();
            ValidateFieldMappingsAgainstSchema();
            NotifyGates();
        }

        private static readonly HashSet<string> SpecialMappingTokens = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "", "IGNORE", "PMIS_ID", "SHAPE@X", "SHAPE@Y", "SHAPE@XY_STR",
            "JOIN_KEY:MA_VITRI", "SEARCH_ID", "PARENT_SEARCH_ID", "SORT_KEY:STTPMIS", "LINE_FROM", "LINE_TO",
        };

        private void ValidateFieldMappingsAgainstSchema()
        {
            if (!_lastSchemaCatalog.HasValue || !_lastSchemaCatalog.Value.TryGetProperty("classes", out var classes))
            {
                foreach (var fm in FieldMappings) { fm.IsTargetFieldValid = true; fm.ValidationHint = ""; }
                return;
            }
            var routeBySheet = SheetRoutings.GroupBy(r => r.SourceSheet ?? "", StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);

            var fieldSets = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (var clsProp in classes.EnumerateObject())
            {
                var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if (clsProp.Value.TryGetProperty("fields", out var flds) && flds.ValueKind == JsonValueKind.Array)
                {
                    foreach (var fl in flds.EnumerateArray())
                    {
                        var fn = GetStr(fl, "name");
                        if (!string.IsNullOrEmpty(fn)) set.Add(fn);
                    }
                }
                fieldSets[clsProp.Name] = set;
            }

            foreach (var fm in FieldMappings)
            {
                var tcol = (fm.TargetCol ?? "").Trim();
                if (SpecialMappingTokens.Contains(tcol)) { fm.IsTargetFieldValid = true; fm.ValidationHint = ""; continue; }
                if (!routeBySheet.TryGetValue(fm.SourceSheet ?? "", out var rt) || !rt.Enabled)
                { fm.IsTargetFieldValid = true; fm.ValidationHint = ""; continue; }
                var rawCls = (rt.TargetClass ?? "").Trim();
                if (rawCls.Equals("IGNORE", StringComparison.OrdinalIgnoreCase) || rawCls.Equals("NON_SPATIAL_SKIP", StringComparison.OrdinalIgnoreCase))
                { fm.IsTargetFieldValid = true; fm.ValidationHint = ""; continue; }
                var effCls = rawCls == "SPLIT_ASSEMBLY_JUNCTION"
                    ? "ElectricAssembly"
                    : (rawCls.StartsWith("MERGE_INTO:", StringComparison.OrdinalIgnoreCase) ? rawCls.Substring(11) : rawCls);
                if (!fieldSets.TryGetValue(effCls, out var validSet) || validSet.Contains(tcol))
                {
                    fm.IsTargetFieldValid = true;
                    fm.ValidationHint = $"Hợp lệ trên lớp {effCls}";
                }
                else
                {
                    fm.IsTargetFieldValid = false;
                    fm.ValidationHint = $"⚠ Cột '{tcol}' chưa tồn tại trong lớp {effCls} — sẽ bị bỏ qua khi nạp.";
                }
            }
        }

        private void RunUnapproveFiltered()
        {
            int count = 0;
            foreach (var f in FilteredFieldMappings)
            {
                if (f.IsApproved) { f.IsApproved = false; count++; }
            }
            AddLog("INFO", "INF-INIT-00", "Mapping", $"Đã bỏ duyệt {count} dòng đang lọc.");
            NotifyGates();
        }

        private void RunQuickApprove(bool currentSheetOnly)
        {
            var src = currentSheetOnly ? FilteredFieldMappings : FieldMappings;
            int count = 0;
            foreach (var f in src)
            {
                if ((currentSheetOnly || f.ConfidencePct >= 95) && !f.IsApproved) { f.IsApproved = true; count++; }
            }
            AddLog("INFO", "INF-INIT-00", "Mapping", $"Đã duyệt nhanh {count} dòng ánh xạ.");
            NotifyGates();
        }

        private object BuildContractPayload() => new
        {
            target_workspace = TargetWorkspacePath,
            sheet_routing = SheetRoutings.Select(r => new { source_sheet = r.SourceSheet, target_un_class = r.TargetClass, coord_strategy = r.CoordStrategy, asset_group = r.AssetGroup, asset_type = r.AssetType, terminal_config = r.TerminalConfig, enabled = r.Enabled }).ToList(),
            field_mappings = FieldMappings.Select(f => new { source_sheet = f.SourceSheet, source_column = f.SourceCol, target_un_field = f.TargetCol, transform_or_domain = f.RuleOrDomain, confidence_pct = f.ConfidencePct, approved = f.IsApproved }).ToList(),
            domain_mappings = _loadedDomainMappings ?? new List<object>(),
        };

        private async Task RunSignAndExportContractAsync()
        {
            if (SheetRoutings.Count == 0)
            {
                AddLog("WARN", "WARN-DOM-03", "Mapping", "Chưa có bảng ánh xạ nào — hãy nhấn 'Gợi ý Mapping tự động' trước khi ký duyệt.");
                return;
            }
            var dlg = new SaveFileDialog { Title = "Ký duyệt & Xuất PMIS_to_UN_Contract.xlsx", Filter = "Excel Workbook (*.xlsx)|*.xlsx", FileName = "PMIS_to_UN_Contract.xlsx" };
            if (dlg.ShowDialog() != true) return;
            var res = await CallPythonAsync("mapping-export-contract", new
            {
                contract = BuildContractPayload(), sign = true, signer = Environment.UserName, output_xlsx = dlg.FileName,
                schema_catalog = _lastSchemaCatalog.HasValue ? JsonSerializer.Deserialize<object>(_lastSchemaCatalog.Value.GetRawText()) : null,
            });
            if (!res.Success) return;
            ContractPath = dlg.FileName;
            if (res.Data.TryGetProperty("contract", out var c)) ApplyContractJson(c);
            AddLog("PASS", "PASS-LOAD-01", "Mapping", $"Đã ký duyệt Contract Hash #{_contractHash} → {dlg.FileName}");
        }

        private async Task RunLoadVerifyContractAsync()
        {
            var p = PickFile("Contract Excel (*.xlsx)|*.xlsx");
            if (p == null) return;
            var res = await CallPythonAsync("mapping-verify-contract", new { contract_xlsx = p });
            if (!res.Success) return;
            ContractPath = p;
            ApplyContractJson(res.Data);
            bool hv = res.Data.TryGetProperty("hash_valid", out var hve) && hve.GetBoolean();
            AddLog(hv ? "PASS" : "ERROR", hv ? "PASS-CRS-01" : "ERR-SCHEMA-01", "Mapping", hv ? $"Contract hợp lệ (#{_contractHash})." : "CẢNH BÁO: Contract Excel đã bị sửa đổi sau khi ký — đã khóa COMMIT!");
        }
        #endregion

        #region Loader, Preview & Verifier
        private static double ParseDoubleInvariant(string text, double fallback)
        {
            var norm = (text ?? "").Trim().Replace(',', '.');
            if (double.TryParse(norm, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) && v > 0)
                return v;
            return fallback;
        }

        private async Task RunUnLoadAsync(string mode)
        {
            if (string.IsNullOrWhiteSpace(ContractPath) || !File.Exists(ContractPath))
            { AddLog("ERROR", "ERR-SCHEMA-01", "Loader", "Chưa chọn file PMIS_to_UN_Contract.xlsx."); return; }

            if (mode == "COMMIT")
            {
                var confirm = MessageBox.Show(
                    $"Xác nhận GHI DỮ LIỆU THẬT (COMMIT) vào:\n{TargetWorkspacePath}\nContract Hash: #{_contractHash}\nAnti-Stacking: {AntiStackingMode} ({OffsetRadiusText}m)\nRetire Mode: {RetireMode}\nBatch DRY-RUN: {_lastBatchId}\n\nBạn chắc chắn muốn tiếp tục?",
                    "Xác nhận COMMIT — SVT_UN", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (confirm != MessageBoxResult.Yes) return;
            }

            var inputs = ValidateExistingInputs(ProfilerInputPath, "Loader");
            if (inputs.Length == 0) return;

            double snapTol = ParseDoubleInvariant(SnapToleranceText, 0.50);
            double offsetRad = ParseDoubleInvariant(OffsetRadiusText, 0.85);
            _activeLoaderStep = 1; NotifySteps();

            var res = await CallPythonAsync("un-load", new
            {
                workspace = TargetWorkspacePath, excel_inputs = inputs, contract_path = ContractPath, mode,
                snap_tolerance_m = snapTol, update_attributes_only = UpdateAttributesOnly,
                anti_stacking_mode = AntiStackingMode, offset_radius_m = offsetRad,
                auto_disable_topology = AutoDisableTopology, retire_mode = RetireMode,
                export_preview_gdb = mode == "DRY_RUN",
                out_dir = GetOutDir(), dry_run_receipt = mode == "COMMIT" ? _lastDryRunReceipt : null,
                schema_audit = (mode == "DRY_RUN" && _lastSchemaAuditJson.HasValue)
                    ? JsonSerializer.Deserialize<object>(_lastSchemaAuditJson.Value.GetRawText())
                    : null,
            });
            if (!res.Success) return;

            _activeLoaderStep = 7; NotifySteps();
            _lastBatchId = GetStr(res.Data, "batch_id");
            _lastAuditJsonPath = GetStr(res.Data, "audit_json");
            _rejectedXlsxPath = GetStr(res.Data, "rejected_xlsx", _rejectedXlsxPath);
            if (mode == "DRY_RUN")
            {
                _lastDryRunReceipt = GetStr(res.Data, "dry_run_receipt");
                _lastPreviewGdbPath = GetStr(res.Data, "preview_gdb", "");
                _gate3DryRunPassed = !string.IsNullOrEmpty(_lastDryRunReceipt);
            }
            var eq = res.Data.GetProperty("equation");
            LoaderSummaryText =
                $"[{mode}] Batch {_lastBatchId} · Đọc: {GetInt(eq, "read_total"):N0} · Thêm: {GetInt(eq, "inserted"):N0} · Sửa: {GetInt(eq, "updated"):N0} · Offset: {GetInt(res.Data, "offset_count")} · Terminals: {GetInt(res.Data, "assigned_terminals")} · Cách ly: {GetInt(eq, "rejected"):N0} · Xóa thanh lý: {GetInt(res.Data, "deleted_retired_count")}";
            NotifyGates();
        }

        private async Task LoadPreviewOnMapAsync()
        {
            if (!HasPreviewGdb) { AddLog("WARN", "WARN-DOM-03", "Preview", "Chưa có SVT_Preview.gdb — hãy chạy DRY-RUN trước."); return; }
            var cnt = await PreviewLayerService.LoadPreviewGdbToActiveMapAsync(_lastPreviewGdbPath);
            AddLog(cnt > 0 ? "PASS" : "WARN", cnt > 0 ? "PASS-CRS-01" : "WARN-DOM-03", "Preview",
                cnt > 0 ? $"Đã vẽ {cnt} lớp xem nháp (Đường dây, Offset Links, Thiết bị, Cột) lên MapView.Active." : "Hãy mở một Bản đồ trong ArcGIS Pro trước khi xem nháp.");
        }

        private async Task RunVerifierAsync()
        {
            if (!ValidateWorkspacePath("Verifier")) return;
            var res = await CallPythonAsync("un-verify", new
            {
                workspace = TargetWorkspacePath,
                audit_json_path = string.IsNullOrEmpty(_lastAuditJsonPath) ? null : _lastAuditJsonPath,
                batch_id = string.IsNullOrEmpty(_lastBatchId) ? null : _lastBatchId,
                run_topology = RunTopologyCheck, only_generate_errors = OnlyGenerateErrors, run_trace = RunTraceCheck, out_dir = GetOutDir(),
            });
            if (!res.Success) return;
            var eq = res.Data.GetProperty("equation");
            int splitExtra = GetInt(eq, "split_extra_segments") + GetInt(eq, "split_extra_points");
            int physLoaded = GetInt(eq, "inserted") + GetInt(eq, "updated");
            VerReadTotal = $"{GetInt(eq, "read_total"):N0}";
            VerLoadedTotal = splitExtra > 0 ? $"{physLoaded - splitExtra:N0} (+{splitExtra})" : $"{physLoaded:N0}";
            VerSkippedTotal = $"{GetInt(eq, "skipped"):N0}";
            VerRejectedTotal = $"{GetInt(eq, "rejected"):N0}";
            _lastReportHtmlPath = GetStr(res.Data, "report_html");
            _lastReportXlsxPath = GetStr(res.Data, "report_xlsx");
            VerifierSummaryText = GetStr(res.Data, "summary_text");
            DirtyAreas.Clear();
            if (res.Data.TryGetProperty("dirty_areas", out var das) && das.ValueKind == JsonValueKind.Array)
                foreach (var d in das.EnumerateArray())
                    DirtyAreas.Add(new DirtyAreaRow { Layer = GetStr(d, "layer"), ObjectId = GetStr(d, "object_id"), Status = GetStr(d, "status"), Detail = GetStr(d, "detail"), ZoomBounds = GetDoubleArray(d, "zoom") });
        }
        #endregion

        private void InitMessageSpecs()
        {
            (string code, string sev, string trig, string beh, string fix)[] rows =
            {
                ("ERR-SCHEMA-01", "ERROR", "UN đích thiếu Subtype/Domain/Tiers hoặc ASSETTYPE > 1023", "Khóa COMMIT, chỉ cho DRY-RUN", "Đồng bộ schema UN trước khi nạp."),
                ("ERR-KEY-04", "ERROR", "Trống hoặc trùng PMIS_ID / ASSETID", "Cách ly sang 02_THIEU_TRUNG_MA_PMIS", "Bổ sung hoặc khử trùng khóa gốc."),
                ("ERR-GEO-01", "ERROR", "Ngoài biên ServiceTerritory hoặc thiếu X/Y", "Cách ly sang 01_ / 03_ kèm Zoom", "Kiểm tra tỉnh/vùng hoặc mã cha."),
                ("ERR-DOM-02", "ERROR", "Giá trị không khớp Domain Mapping", "Cách ly sang 04_LOI_DOMAIN_KHO_THU_HOI", "Cập nhật _Domain_Mapping trong Contract."),
                ("ERR-TOPO-01", "ERROR", "ValidateNetworkTopology báo Dirty/Rule", "Liệt kê Dirty Areas kèm Zoom", "Sửa hình học/Terminal rồi Validate lại."),
                ("WARN-GEO-03", "WARN", "Cặp số đảo Lat/Lon theo miền VN", "Tự hoán đổi + ghi log", "Kiểm chứng lại trên bản đồ."),
                ("WARN-JOIN-01", "WARN", "Thiết bị thiếu X/Y gốc", "Multi-Hop Join 1–6 cấp từ cây Vị trí", "Rà soát thiết bị mồ côi."),
                ("WARN-SNAP-02", "WARN", "Lệch 0.01m–0.50m so với đầu dây / JUMP_LINE", "Tự snap trong ngưỡng + ghi log", "Xem nháp Preview GDB trước khi COMMIT."),
                ("WARN-DOM-03", "WARN", "Kho thu hồi / thiếu Rules / cột tùy chọn NULL", "Cách ly hoặc cảnh báo an toàn", "Rà soát Rule / thanh lý nếu cần."),
                ("PASS-LOAD-01", "PASS", "Phương trình đối soát Zero-Leak khớp 100%", "Xuất báo cáo HTML/Excel", "Hoàn tất."),
            };
            foreach (var r in rows)
            {
                var (bg, fg) = LogEntry.ColorsFor(r.sev);
                MessageSpecs.Add(new MessageSpecRow { Code = r.code, Severity = r.sev, BadgeBg = bg, BadgeFg = fg, Trigger = r.trig, Behavior = r.beh, SuggestedFix = r.fix });
            }
        }
    }
}
