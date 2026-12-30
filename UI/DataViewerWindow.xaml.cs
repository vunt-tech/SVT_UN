using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ArcGIS.Desktop.Framework;
using ArcGIS.Desktop.Framework.Controls;
using Microsoft.Win32;
using SVT_UN.Models;
using SVT_UN.Services;

namespace SVT_UN.UI
{
    public partial class DataViewerWindow : ProWindow
    {
        private const string AutoGroupToken = "(Tự động nối tuyến)";
        private const string PointsOnlyToken = "(Chỉ vẽ điểm)";

        private ViewerDataset _dataset;
        private ViewerTableSummary _currentTable;
        private DataTable _dataTable;
        private bool _sidebarOpen = true;
        private bool _isBusy;
        private double _lastSidebarWidth = 248;
        private readonly Dictionary<string, DataGridColumn> _columnMap = new Dictionary<string, DataGridColumn>();
        private readonly ObservableCollection<ColumnToggleItem> _colToggles = new ObservableCollection<ColumnToggleItem>();
        private readonly Action<List<string>> _pushToProfilerAction;
        private readonly Func<Task<ViewerDataset>> _refreshAction;
        private readonly Action<LogEntry> _logCallback;
        private readonly DispatcherTimer _searchTimer;

        public DataViewerWindow(
            ViewerDataset dataset,
            Action<List<string>> pushToProfilerAction = null,
            Func<Task<ViewerDataset>> refreshAction = null,
            Action<LogEntry> logCallback = null)
        {
            InitializeComponent();
            _pushToProfilerAction = pushToProfilerAction;
            _refreshAction = refreshAction;
            _logCallback = logCallback;
            _searchTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
            _searchTimer.Tick += (_, _) => { _searchTimer.Stop(); ApplySearchFilter(); };
            ColPickerList.ItemsSource = _colToggles;

            var mainWin = FrameworkApplication.Current?.MainWindow;
            if (mainWin != null)
            {
                EventHandler onMainClosed = (_, _) => { try { Close(); } catch { } };
                mainWin.Closed += onMainClosed;
                Closed += (_, _) => mainWin.Closed -= onMainClosed;
            }

            ApplyDataset(dataset);
        }

        private void SetBusy(bool busy)
        {
            _isBusy = busy;
            BtnRefresh.IsEnabled = !busy;
            BtnExportExcel.IsEnabled = !busy;
            BtnPlotMap.IsEnabled = !busy;
        }

        public void ApplyDataset(ViewerDataset dataset)
        {
            _dataset = dataset ?? new ViewerDataset();
            _searchTimer.Stop();
            TxtSearch.Text = "";
            Title = $"SVT_UN · Trình xem {_dataset.SourceType} ({_dataset.SourceSummary})";
            TxtSourceBadge.Text = _dataset.SourceType ?? "DATA";
            TxtVerifyBadge.Text = string.IsNullOrEmpty(_dataset.VerificationBadge)
                ? "100% chỉ-đọc · Bấm 'Tải về Excel (.xlsx)' để xuất file."
                : _dataset.VerificationBadge;
            BtnPushProfiler.Visibility = _dataset.SourceType == "EXCEL" ? Visibility.Visible : Visibility.Collapsed;

            TableList.ItemsSource = _dataset.Tables;
            if (_dataset.Tables.Count > 0)
            {
                TableList.SelectedIndex = 0;
            }
            else
            {
                GridData.ItemsSource = null;
                TxtEmpty.Visibility = Visibility.Visible;
                TxtStatusLeft.Text = "Không có dữ liệu hiển thị.";
            }
        }

        private void OnTableSelected(object sender, SelectionChangedEventArgs e)
        {
            _currentTable = TableList.SelectedItem as ViewerTableSummary;
            BindCurrentTable();
        }

        private void BindCurrentTable()
        {
            GridData.Columns.Clear();
            _columnMap.Clear();
            _colToggles.Clear();
            CmbGroupBy.Items.Clear();

            if (_currentTable == null)
            {
                GridData.ItemsSource = null;
                TxtEmpty.Visibility = Visibility.Visible;
                return;
            }
            TxtEmpty.Visibility = Visibility.Collapsed;

            CmbGroupBy.Items.Add(AutoGroupToken);
            CmbGroupBy.Items.Add(PointsOnlyToken);
            foreach (var c in _currentTable.Columns) CmbGroupBy.Items.Add(c);
            CmbGroupBy.SelectedIndex = 0;

            // Build DataTable for instant virtualized display & search filtering
            var dt = new DataTable();
            dt.Columns.Add("_RowNo", typeof(int));
            dt.Columns.Add("_RecordId", typeof(string));
            dt.Columns.Add("_RowIdx", typeof(int));
            dt.Columns.Add("_HasZoom", typeof(bool));

            var safeNames = new Dictionary<string, string>();
            int colIdx = 0;
            foreach (var col in _currentTable.Columns)
            {
                var colKey = $"C{colIdx++}";
                safeNames[col] = colKey;
                dt.Columns.Add(colKey, typeof(string));
            }

            dt.BeginLoadData();
            for (int i = 0; i < _currentTable.Rows.Count; i++)
            {
                var r = _currentTable.Rows[i];
                var dr = dt.NewRow();
                dr["_RowNo"] = r.RowNo;
                dr["_RecordId"] = r.RecordId ?? "";
                dr["_RowIdx"] = i;
                dr["_HasZoom"] = r.HasZoom;
                foreach (var kv in safeNames)
                {
                    dr[kv.Value] = r.Values.TryGetValue(kv.Key, out var val) ? (val ?? "") : "";
                }
                dt.Rows.Add(dr);
            }
            dt.EndLoadData();
            _dataTable = dt;

            // Fixed pinned columns (# + ID / PMIS_ID)
            var cNum = new DataGridTextColumn
            {
                Header = "#",
                Binding = new Binding("[_RowNo]"),
                Width = new DataGridLength(54),
            };
            var cId = new DataGridTextColumn
            {
                Header = "ID / PMIS_ID",
                Binding = new Binding("[_RecordId]"),
                Width = new DataGridLength(138),
            };
            GridData.Columns.Add(cNum);
            GridData.Columns.Add(cId);

            // Zoom button column
            var zoomCol = new DataGridTemplateColumn { Header = "Bản đồ", Width = new DataGridLength(72) };
            var factory = new FrameworkElementFactory(typeof(Button));
            factory.SetValue(Button.ContentProperty, "Zoom →");
            factory.SetValue(Button.PaddingProperty, new Thickness(6, 1, 6, 1));
            factory.SetValue(Button.FontSizeProperty, 10.5);
            factory.SetValue(Button.ForegroundProperty, new SolidColorBrush(Color.FromRgb(0, 82, 204)));
            factory.SetValue(Button.BackgroundProperty, new SolidColorBrush(Color.FromRgb(230, 240, 255)));
            factory.SetValue(Button.BorderThicknessProperty, new Thickness(0));
            factory.SetValue(Button.CursorProperty, Cursors.Hand);
            factory.SetBinding(Button.VisibilityProperty, new Binding("[_HasZoom]") { Converter = new BooleanToVisibilityConverter() });
            factory.AddHandler(Button.ClickEvent, new RoutedEventHandler(OnRowZoomClick));
            zoomCol.CellTemplate = new DataTemplate { VisualTree = factory };
            GridData.Columns.Add(zoomCol);

            // Dynamic original columns
            foreach (var col in _currentTable.Columns)
            {
                var safeKey = safeNames[col];
                var dgc = new DataGridTextColumn
                {
                    Header = col,
                    Binding = new Binding($"[{safeKey}]"),
                    MinWidth = 90,
                    MaxWidth = 320,
                };
                GridData.Columns.Add(dgc);
                _columnMap[col] = dgc;
                _colToggles.Add(new ColumnToggleItem
                {
                    ColumnName = col,
                    IsVisible = true,
                    OnToggle = (name, vis) =>
                    {
                        if (_columnMap.TryGetValue(name, out var dc))
                            dc.Visibility = vis ? Visibility.Visible : Visibility.Collapsed;
                    },
                });
            }

            GridData.ItemsSource = _dataTable.DefaultView;
            ApplyFreezeCount();
            ApplySearchFilter();
        }

        private async void OnRowZoomClick(object sender, RoutedEventArgs e)
        {
            if (_currentTable == null) return;
            if ((sender as FrameworkElement)?.DataContext is not DataRowView drv) return;
            int idx = Convert.ToInt32(drv["_RowIdx"]);
            if (idx < 0 || idx >= _currentTable.Rows.Count) return;
            var r = _currentTable.Rows[idx];
            if (!r.HasZoom)
            {
                TxtStatusLeft.Text = $"Dòng {r.RowNo} không có tọa độ để Zoom.";
                return;
            }
            var zres = await MapZoomService.ZoomAndPinWgs84BoundsAsync(r.Bounds);
            if (!zres.Ok)
            {
                TxtStatusLeft.Text = "Chưa có bản đồ đang mở (MapView.Active == null).";
                return;
            }
            var bmHint = zres.HasBasemap ? "" : " · Chú ý: Map chưa bật Basemap nên nền trắng (vào Map → Basemap để bật nền).";
            TxtStatusLeft.Text = $"Đã Zoom & cắm ghim đỏ tại dòng {r.RowNo} ({r.RecordId}) [{zres.CenterLon:F6}°E, {zres.CenterLat:F6}°N].{bmHint}";
        }

        private static string NormCol(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            var n = s.Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(n.Length);
            foreach (var ch in n)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(ch) == UnicodeCategory.NonSpacingMark) continue;
                sb.Append(ch == 'đ' || ch == 'Đ' ? 'd' : char.ToLowerInvariant(ch));
            }
            return Regex.Replace(sb.ToString(), @"[^a-z0-9]+", "");
        }

        private static string DetectAutoGroupColumn(ViewerTableSummary tbl)
        {
            if (tbl?.Columns == null || tbl.Columns.Count == 0) return null;
            string[] tier1 = { "mathietbicha", "maduongday", "idduongday", "maxuattuyen", "idpmischa", "parentid", "parentsearchid", "matimkiemcha", "mahethongcha", "feederid" };
            string[] tier2 = { "thietbicongtrinhcha", "duongdaytba", "tenduongday", "duongday", "tuyenday", "tuyen", "xuattuyen" };
            string[] tier3 = { "vitrilapdat", "duongdan", "donvi" };

            foreach (var keys in new[] { tier1, tier2, tier3 })
            {
                foreach (var c in tbl.Columns)
                {
                    var nc = NormCol(c);
                    if (keys.Any(k => nc == k || (k.Length >= 6 && nc.Contains(k))))
                    {
                        bool hasRepeats = HasGroupedCoordinateValues(tbl, c);
                        if (hasRepeats) return c;
                    }
                }
            }

            // Fallback for headerless sheets (e.g. Col_1): pick first column with repeated shared values among coordinate rows
            foreach (var c in tbl.Columns.Take(6))
            {
                if (NormCol(c) is "x" or "y" or "lat" or "lon" or "kinhdo" or "vido" or "toadox" or "toadoy" or "stt" or "sttpmis")
                    continue;
                if (HasGroupedCoordinateValues(tbl, c)) return c;
            }
            return null;
        }

        private static bool HasGroupedCoordinateValues(ViewerTableSummary tbl, string col)
        {
            var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var r in tbl.Rows)
            {
                if (!r.HasZoom) continue;
                var raw = r.Values.TryGetValue(col, out var v) ? NormalizeGroupValue(col, v) : "";
                if (string.IsNullOrWhiteSpace(raw)) continue;
                counts[raw] = counts.TryGetValue(raw, out int cur) ? cur + 1 : 1;
                if (counts[raw] >= 2) return true;
            }
            return false;
        }

        private static string NormalizeGroupValue(string colName, string rawVal)
        {
            var s = (rawVal ?? "").Trim();
            if (string.IsNullOrEmpty(s)) return "";
            var nc = NormCol(colName);
            if (nc.Contains("vitrilapdat") || s.Contains('\\') || s.Contains('/'))
            {
                var sep = s.Contains('\\') ? '\\' : '/';
                var parts = s.Split(new[] { sep }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length >= 3)
                    return string.Join(sep.ToString(), parts.Take(parts.Length - 1));
            }
            return s;
        }

        private static string DetectSortColumn(ViewerTableSummary tbl, string groupCol)
        {
            if (tbl?.Columns == null) return null;
            string[] preferred = { "sttpmis", "sttcot", "thutucot", "thutu", "stt" };
            foreach (var k in preferred)
            {
                var hit = tbl.Columns.FirstOrDefault(c => NormCol(c) == k);
                if (hit != null) return hit;
            }
            string[] nameCols = { "tenthietbi", "thietbicongtrinh", "vitricot", "tenvitri" };
            foreach (var k in nameCols)
            {
                var hit = tbl.Columns.FirstOrDefault(c => NormCol(c).Contains(k));
                if (hit != null && hit != groupCol) return hit;
            }
            return null;
        }

        private async void OnPlotTableOnMapClick(object sender, RoutedEventArgs e)
        {
            if (_currentTable == null || _dataTable == null)
            {
                TxtStatusLeft.Text = "Chưa có bảng dữ liệu nào để vẽ lên bản đồ.";
                return;
            }

            var selMode = CmbGroupBy.SelectedItem?.ToString() ?? AutoGroupToken;
            bool connectLines = selMode != PointsOnlyToken;
            string groupCol = null;
            if (connectLines)
            {
                groupCol = selMode == AutoGroupToken ? DetectAutoGroupColumn(_currentTable) : selMode;
                if (string.IsNullOrEmpty(groupCol)) connectLines = false;
            }
            string sortCol = connectLines ? DetectSortColumn(_currentTable, groupCol) : null;

            var plotItems = new List<PlotItem>();
            int seq = 0;
            foreach (DataRowView drv in _dataTable.DefaultView)
            {
                int idx = Convert.ToInt32(drv["_RowIdx"]);
                if (idx < 0 || idx >= _currentTable.Rows.Count) continue;
                var r = _currentTable.Rows[idx];
                if (!r.HasZoom) continue;
                string gVal = "";
                if (connectLines && groupCol != null && r.Values.TryGetValue(groupCol, out var gv))
                    gVal = NormalizeGroupValue(groupCol, gv);
                string sVal = "";
                if (connectLines && sortCol != null && r.Values.TryGetValue(sortCol, out var sv))
                    sVal = sv ?? "";
                plotItems.Add(new PlotItem
                {
                    Bounds = r.Bounds,
                    GroupKey = gVal,
                    SortKey = sVal,
                    RowOrder = seq++,
                });
            }

            if (plotItems.Count == 0)
            {
                TxtStatusLeft.Text = $"Bảng '{_currentTable.DisplayTitle}' (theo bộ lọc hiện tại) không có dòng nào chứa tọa độ.";
                return;
            }

            var res = await MapZoomService.PlotTableFeaturesAsync(plotItems, connectLines);
            if (res.PointCount == 0)
            {
                TxtStatusLeft.Text = "Chưa có bản đồ đang mở (MapView.Active == null).";
                return;
            }
            var bmHint = res.HasBasemap ? "" : " · Chú ý: Map chưa bật Basemap nên nền trắng (vào Map → Basemap để bật nền).";
            if (connectLines && res.LineCount > 0)
                TxtStatusLeft.Text = $"✅ Đã vẽ {res.PointCount:N0} điểm & nối {res.GroupCount} tuyến ({res.LineCount} đoạn) theo [{groupCol}] lên bản đồ (không ghi DB).{bmHint}";
            else
                TxtStatusLeft.Text = $"✅ Đã vẽ tạm {res.PointCount:N0} điểm từ '{_currentTable.DisplayTitle}' lên bản đồ (không ghi DB).{bmHint}";
        }

        private async void OnClearMapOverlaysClick(object sender, RoutedEventArgs e)
        {
            await MapZoomService.ClearAllOverlaysAsync();
            TxtStatusLeft.Text = "Đã xóa toàn bộ ghim đỏ / điểm xem nháp trên bản đồ.";
        }

        private void ApplyFreezeCount()
        {
            if (CmbFreeze.SelectedItem is ComboBoxItem item && int.TryParse(item.Tag?.ToString(), out int cnt))
                GridData.FrozenColumnCount = Math.Max(0, Math.Min(cnt, GridData.Columns.Count));
        }

        private void OnFreezeChanged(object sender, SelectionChangedEventArgs e)
        {
            if (GridData != null) ApplyFreezeCount();
        }

        private void ApplySearchFilter()
        {
            if (_dataTable == null || _currentTable == null) return;
            var q = (TxtSearch.Text ?? "").Trim();
            if (string.IsNullOrEmpty(q))
            {
                _dataTable.DefaultView.RowFilter = "";
            }
            else
            {
                var esc = Regex.Replace(q, @"[\[\]%*]", m => $"[{m.Value}]").Replace("'", "''");
                var clauses = new List<string> { $"[_RecordId] LIKE '%{esc}%'" };
                foreach (DataColumn c in _dataTable.Columns)
                {
                    if (c.ColumnName.StartsWith("C"))
                        clauses.Add($"[{c.ColumnName}] LIKE '%{esc}%'");
                }
                try
                {
                    _dataTable.DefaultView.RowFilter = string.Join(" OR ", clauses);
                }
                catch
                {
                    _dataTable.DefaultView.RowFilter = "";
                }
            }

            var shown = _dataTable.DefaultView.Count;
            var skipTxt = _currentTable.SkippedRows > 0 ? $" · Bỏ {_currentTable.SkippedRows} dòng tiêu đề (hdr={_currentTable.HeaderRow})" : "";
            var truncTxt = (!string.IsNullOrEmpty(q) && _currentTable.Rows.Count < _currentTable.RowCount)
                ? $" · (Đang lọc trên {_currentTable.Rows.Count:N0} dòng xem trước — Tải về Excel để xem toàn bộ)"
                : "";
            TxtStatusLeft.Text =
                $"{_currentTable.DisplayTitle} · Hiển thị {shown:N0}/{_currentTable.RowCount:N0} dòng · {_currentTable.ColCount} cột · {_currentTable.KindOrStrategy}{skipTxt} · Có tọa độ: {_currentTable.BoundsCount:N0}{truncTxt}";
        }

        private void OnSearchChanged(object sender, TextChangedEventArgs e)
        {
            _searchTimer.Stop();
            _searchTimer.Start();
        }

        private void OnToggleSidebar(object sender, RoutedEventArgs e)
        {
            if (_sidebarOpen)
            {
                _lastSidebarWidth = Math.Max(180, SidebarCol.ActualWidth);
                SidebarCol.Width = new GridLength(0);
                SplitterCol.Width = new GridLength(0);
                SidebarBorder.Visibility = Visibility.Collapsed;
                _sidebarOpen = false;
            }
            else
            {
                SidebarCol.Width = new GridLength(_lastSidebarWidth);
                SplitterCol.Width = new GridLength(5);
                SidebarBorder.Visibility = Visibility.Visible;
                _sidebarOpen = true;
            }
        }

        private void OnWindowKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.B && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                OnToggleSidebar(sender, null);
                e.Handled = true;
            }
            else if (e.Key == Key.F && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                TxtSearch.Focus();
                TxtSearch.SelectAll();
                e.Handled = true;
            }
            else if (e.Key == Key.Escape)
            {
                if (BtnColumns.IsChecked == true)
                    BtnColumns.IsChecked = false;
                else
                    Close();
                e.Handled = true;
            }
        }

        private async void OnRefreshClick(object sender, RoutedEventArgs e)
        {
            if (_refreshAction == null || _isBusy) return;
            SetBusy(true);
            try
            {
                TxtStatusLeft.Text = "Đang tải lại dữ liệu...";
                var ds = await _refreshAction();
                if (ds != null) ApplyDataset(ds);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void OnCopyRowClick(object sender, RoutedEventArgs e)
        {
            if (GridData.SelectedItem is not DataRowView drv || _currentTable == null)
            {
                TxtStatusLeft.Text = "Chọn 1 dòng để Copy.";
                return;
            }
            int idx = Convert.ToInt32(drv["_RowIdx"]);
            var r = _currentTable.Rows[idx];
            var sb = new StringBuilder();
            sb.AppendLine($"#={r.RowNo}\tID={r.RecordId}");
            foreach (var c in _currentTable.Columns)
                sb.AppendLine($"{c}: {(r.Values.TryGetValue(c, out var v) ? v : "")}");
            Clipboard.SetText(sb.ToString());
            TxtStatusLeft.Text = $"Đã copy dòng {r.RowNo} ({r.RecordId}) vào Clipboard.";
        }

        private void OnOpenFolderClick(object sender, RoutedEventArgs e)
        {
            string target = _currentTable?.FilePath ?? _dataset?.InputPaths?.FirstOrDefault();
            if (string.IsNullOrEmpty(target)) return;
            var dir = Directory.Exists(target) ? target : Path.GetDirectoryName(target);
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                Process.Start(new ProcessStartInfo { FileName = dir, UseShellExecute = true });
        }

        private async void OnExportExcelClick(object sender, RoutedEventArgs e)
        {
            if (_isBusy || _dataset == null || _dataset.InputPaths.Count == 0) return;
            var dlg = new SaveFileDialog
            {
                Title = "Xuất dữ liệu sang Excel (.xlsx)",
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = _dataset.SourceType == "SQL" ? "SVT_SQL_Export.xlsx" : "SVT_PMIS_Clean.xlsx",
            };
            if (dlg.ShowDialog() != true) return;

            SetBusy(true);
            TxtStatusLeft.Text = "Đang xuất Excel & kiểm chứng...";
            try
            {
                PythonResultEnvelope res;
                if (_dataset.SourceType == "SQL")
                {
                    res = await PythonBridge.RunAsync(
                        "sql-export-xlsx",
                        new { inputs = _dataset.InputPaths, output_xlsx = dlg.FileName, exclude_patterns = _dataset.ExcludePatterns },
                        onLog: _logCallback);
                }
                else
                {
                    res = await PythonBridge.RunAsync(
                        "excel-export-xlsx",
                        new { inputs = _dataset.InputPaths, output_xlsx = dlg.FileName },
                        onLog: _logCallback);
                }

                if (res.Success)
                {
                    var verifiedTxt = "Đã xuất Excel sạch thành công.";
                    if (_dataset.SourceType == "SQL" && res.Data.TryGetProperty("verification", out var v))
                    {
                        bool ok = v.TryGetProperty("verified", out var okEl) && okEl.GetBoolean();
                        verifiedTxt = ok ? "✅ Kiểm chứng 3 lớp SQL ↔ Excel: PASS 100%" : "⚠ Kiểm chứng 3 lớp có sai lệch!";
                    }
                    TxtVerifyBadge.Text = verifiedTxt;
                    TxtStatusLeft.Text = $"{verifiedTxt} → {dlg.FileName}";
                    try { Process.Start(new ProcessStartInfo { FileName = dlg.FileName, UseShellExecute = true }); } catch { }
                }
                else
                {
                    TxtStatusLeft.Text = $"Lỗi xuất Excel: {res.ErrorMessage}";
                }
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void OnPushProfilerClick(object sender, RoutedEventArgs e)
        {
            if (_dataset?.InputPaths == null || _dataset.InputPaths.Count == 0)
            {
                TxtStatusLeft.Text = "Không có file nguồn nào để đẩy sang Profiler.";
                return;
            }
            _pushToProfilerAction?.Invoke(_dataset.InputPaths);
            TxtStatusLeft.Text = $"✅ Đã đẩy {_dataset.InputPaths.Count} nguồn sang Tab Profiler trên Dockpane SVT_UN.";
        }
    }
}
