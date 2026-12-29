using System;
using System.IO;
using System.Text;
using System.Text.Json;

namespace SVT_UN.Services
{
    public class SvtSessionState
    {
        public string SqlInputPath { get; set; } = @"c:\GIS\TrungThe\insert_tuyen_471.sql";
        public bool SqlExcludeMerged { get; set; } = true;
        public string ExcelInputPath { get; set; } = @"c:\GIS\Data\SPC\Raw\5_6111466534943598770.xlsx";
        public string TargetWorkspacePath { get; set; } = @"c:\GIS\un_pilot\EUNDemo_uno.sde";
        public string ProfilerInputPath { get; set; } = @"c:\GIS\Data\SPC\Raw\5_6111466534943598770.xlsx";
        public string ContractPath { get; set; } = "";
        public string SnapToleranceText { get; set; } = "0.50";
        public string OffsetRadiusText { get; set; } = "0.85";
        public string AntiStackingMode { get; set; } = "RADIAL_OFFSET";
        public string RetireMode { get; set; } = "LOAD_WITH_STATUS";
        public bool AutoDisableTopology { get; set; } = true;
        public bool UpdateAttributesOnly { get; set; }
    }

    public static class SessionStore
    {
        private static readonly string SessionPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "SVT_UN",
            "session.json");

        public static SvtSessionState Load()
        {
            try
            {
                if (!File.Exists(SessionPath)) return new SvtSessionState();
                var json = File.ReadAllText(SessionPath, Encoding.UTF8);
                return JsonSerializer.Deserialize<SvtSessionState>(json) ?? new SvtSessionState();
            }
            catch
            {
                return new SvtSessionState();
            }
        }

        public static void Save(SvtSessionState state)
        {
            try
            {
                var dir = Path.GetDirectoryName(SessionPath);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                var json = JsonSerializer.Serialize(state, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(SessionPath, json, new UTF8Encoding(false));
            }
            catch { }
        }
    }
}
