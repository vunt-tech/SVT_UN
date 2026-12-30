using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Data;
using System.Diagnostics;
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

            if (_currentTable == null)
            {
                GridData.ItemsSource = null;
                TxtEmpty.Visibility = Visibility.Visible;
                return;
            }
            TxtEmpty.Visibility = Visibility.Collapsed;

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

        private async void OnPlotTableOnMapClick(object sender, RoutedEventArgs e)
        {
            if (_currentTable == null || _dataTable == null)
            {
                TxtStatusLeft.Text = "Chưa có bảng dữ liệu nào để vẽ lên bản đồ.";
                return;
            }
            var boundsList = new List<double[]>();
            foreach (DataRowView drv in _dataTable.DefaultView)
            {
                int idx = Convert.ToInt32(drv["_RowIdx"]);
                if (idx >= 0 && idx < _currentTable.Rows.Count)
                {
                    var r = _currentTable.Rows[idx];
                    if (r.HasZoom) boundsList.Add(r.Bounds);
                }
            }
            if (boundsList.Count == 0)
            {
                TxtStatusLeft.Text = $"Bảng '{_currentTable.DisplayTitle}' (theo bộ lọc hiện tại) không có dòng nào chứa tọa độ.";
                return;
            }
            var (plotted, hasBasemap) = await MapZoomService.PlotTableBoundsAsync(boundsList);
            if (plotted == 0)
            {
                TxtStatusLeft.Text = "Chưa có bản đồ đang mở (MapView.Active == null).";
                return;
            }
            var bmHint = hasBasemap ? "" : " · Chú ý: Map chưa bật Basemap nên nền trắng (vào Map → Basemap để bật nền).";
            TxtStatusLeft.Text = $"✅ Đã vẽ tạm {plotted:N0} điểm xanh từ '{_currentTable.DisplayTitle}' lên bản đồ (không ghi DB).{bmHint}";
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
