using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Windows.Input;

namespace SVT_UN.Models
{
    public class NotifyBase : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;

        protected void OnPropertyChanged([CallerMemberName] string name = null) =>
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));

        protected bool SetField<T>(ref T field, T value, [CallerMemberName] string name = null)
        {
            if (EqualityComparer<T>.Default.Equals(field, value)) return false;
            field = value;
            OnPropertyChanged(name);
            return true;
        }
    }

    public class RelayCommand : ICommand
    {
        private readonly Action<object> _execute;
        private readonly Func<object, bool> _canExecute;

        public RelayCommand(Action<object> execute, Func<object, bool> canExecute = null)
        {
            _execute = execute ?? throw new ArgumentNullException(nameof(execute));
            _canExecute = canExecute;
        }

        public bool CanExecute(object parameter) => _canExecute == null || _canExecute(parameter);
        public void Execute(object parameter) => _execute(parameter);

        public event EventHandler CanExecuteChanged
        {
            add => CommandManager.RequerySuggested += value;
            remove => CommandManager.RequerySuggested -= value;
        }

        public void RaiseCanExecuteChanged() => CommandManager.InvalidateRequerySuggested();
    }

    public class SchemaCheckRow
    {
        public string Item { get; set; }
        public string Actual { get; set; }
        public string Status { get; set; }
        public string BadgeBg { get; set; }
        public string BadgeFg { get; set; }
    }

    public class ViewerTableSummary
    {
        public string Key { get; set; }
        public string DisplayTitle { get; set; }
        public string KindOrStrategy { get; set; }
        public int RowCount { get; set; }
        public int ColCount { get; set; }
        public int HeaderRow { get; set; } = 1;
        public int SkippedRows { get; set; }
        public int CommonCoreMatched { get; set; }
        public int BoundsCount { get; set; }
        public int SwappedCount { get; set; }
        public int DuplicateCount { get; set; }
        public string FileName { get; set; }
        public string FilePath { get; set; }
        public List<string> Columns { get; set; } = new List<string>();
        public List<ViewerRowData> Rows { get; set; } = new List<ViewerRowData>();
        public string Subtitle => $"{RowCount:N0} dòng · {ColCount} cột · {KindOrStrategy}";
    }

    public class ViewerRowData
    {
        public int RowNo { get; set; }
        public string RecordId { get; set; }
        public string SourceFile { get; set; }
        public int LineNo { get; set; }
        public string GeomStatus { get; set; }
        public double[] Bounds { get; set; }
        public bool HasZoom => Bounds != null && (Bounds.Length == 2 || Bounds.Length == 4);
        public Dictionary<string, string> Values { get; set; } = new Dictionary<string, string>();
    }

    public class ViewerDataset
    {
        public string SourceType { get; set; } // "SQL" or "EXCEL"
        public string SourceSummary { get; set; }
        public List<string> InputPaths { get; set; } = new List<string>();
        public List<string> ExcludePatterns { get; set; } = new List<string>();
        public string VerificationBadge { get; set; }
        public List<ViewerTableSummary> Tables { get; set; } = new List<ViewerTableSummary>();
    }

    public class PmisSheetRow
    {
        public string Key { get; set; }
        public string FileName { get; set; }
        public string SheetName { get; set; }
        public int HeaderRow { get; set; }
        public string SkippedInfo => HeaderRow > 1 ? $"Bỏ {HeaderRow - 1} dòng (hdr={HeaderRow})" : "Dòng 1";
        public string CoordStrategy { get; set; }
        public int RowCount { get; set; }
        public int MissingPkCount { get; set; }
        public int OobCount { get; set; }
        public int JoinedOkCount { get; set; }
        public int JoinedMissCount { get; set; }
    }

    public class IssueRow
    {
        public string Code { get; set; }
        public string Severity { get; set; }
        public string Title { get; set; }
        public string Detail { get; set; }
        public string BadgeBg { get; set; }
        public string BadgeFg { get; set; }
        public double[] ZoomBounds { get; set; }
        public bool HasZoom => ZoomBounds != null && (ZoomBounds.Length == 2 || ZoomBounds.Length == 4);
    }

    public class SheetRoutingRow : NotifyBase
    {
        private bool _enabled = true;
        private string _targetClass;
        private string _assetGroup;
        private string _assetType;
        private string _terminalConfig;

        public string SourceSheet { get; set; }
        public string CoordStrategy { get; set; }

        public bool Enabled { get => _enabled; set => SetField(ref _enabled, value); }
        public string TargetClass { get => _targetClass; set => SetField(ref _targetClass, value); }
        public string AssetGroup { get => _assetGroup; set => SetField(ref _assetGroup, value); }
        public string AssetType { get => _assetType; set => SetField(ref _assetType, value); }
        public string TerminalConfig { get => _terminalConfig; set => SetField(ref _terminalConfig, value); }
    }

    public class FieldMapRow : NotifyBase
    {
        private string _targetCol;
        private bool _isApproved;
        private bool _isTargetFieldValid = true;
        private string _validationHint = "";

        public event Action MappingEdited;

        public string SourceSheet { get; set; }
        public string SourceCol { get; set; }
        public string RuleOrDomain { get; set; }
        public int ConfidencePct { get; set; }
        public string ConfidenceLabel => $"{ConfidencePct}%";
        public string BadgeBg => ConfidencePct >= 95 ? "#DCFCE7" : (ConfidencePct >= 70 ? "#FEF3C7" : "#FEE2E2");
        public string BadgeFg => ConfidencePct >= 95 ? "#166534" : (ConfidencePct >= 70 ? "#92400E" : "#991B1B");

        public bool IsTargetFieldValid
        {
            get => _isTargetFieldValid;
            set
            {
                if (SetField(ref _isTargetFieldValid, value))
                    OnPropertyChanged(nameof(TargetFieldBorder));
            }
        }

        public string ValidationHint
        {
            get => _validationHint;
            set => SetField(ref _validationHint, value);
        }

        public string TargetFieldBorder => _isTargetFieldValid ? "#CBD5E1" : "#F59E0B";

        public string TargetCol
        {
            get => _targetCol;
            set
            {
                if (SetField(ref _targetCol, value))
                    MappingEdited?.Invoke();
            }
        }

        public bool IsApproved
        {
            get => _isApproved;
            set
            {
                if (SetField(ref _isApproved, value))
                    MappingEdited?.Invoke();
            }
        }
    }

    public class DirtyAreaRow
    {
        public string Layer { get; set; }
        public string ObjectId { get; set; }
        public string Status { get; set; }
        public string Detail { get; set; }
        public double[] ZoomBounds { get; set; }
        public bool HasZoom => ZoomBounds != null && (ZoomBounds.Length == 2 || ZoomBounds.Length == 4);
    }

    public class LogEntry
    {
        public string Timestamp { get; set; }
        public string Level { get; set; }
        public string Code { get; set; }
        public string Stage { get; set; }
        public string Message { get; set; }
        public string BadgeBg { get; set; }
        public string BadgeFg { get; set; }
        public double[] ZoomBounds { get; set; }
        public bool HasZoom => ZoomBounds != null && (ZoomBounds.Length == 2 || ZoomBounds.Length == 4);

        public static (string bg, string fg) ColorsFor(string level)
        {
            return (level ?? "").ToUpperInvariant() switch
            {
                "PASS" => ("#DCFCE7", "#166534"),
                "WARN" => ("#FEF3C7", "#92400E"),
                "ERROR" => ("#FEE2E2", "#991B1B"),
                _ => ("#DBEAFE", "#1E40AF"),
            };
        }
    }

    public class MessageSpecRow
    {
        public string Code { get; set; }
        public string Severity { get; set; }
        public string BadgeBg { get; set; }
        public string BadgeFg { get; set; }
        public string Trigger { get; set; }
        public string Behavior { get; set; }
        public string SuggestedFix { get; set; }
    }

    public class ColumnToggleItem : NotifyBase
    {
        private bool _isVisible = true;
        public string ColumnName { get; set; }
        public Action<string, bool> OnToggle { get; set; }

        public bool IsVisible
        {
            get => _isVisible;
            set
            {
                if (SetField(ref _isVisible, value))
                    OnToggle?.Invoke(ColumnName, value);
            }
        }
    }

    public class PythonResultEnvelope
    {
        public bool Success { get; set; }
        public bool Cancelled { get; set; }
        public string ErrorCode { get; set; }
        public string ErrorMessage { get; set; }
        public JsonElement Data { get; set; }
    }
}
