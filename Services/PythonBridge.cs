using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using SVT_UN.Models;

namespace SVT_UN.Services
{
    public static class PythonBridge
    {
        private static readonly object _lock = new object();
        private static string _activeCancelFile;
        private static Process _activeProcess;

        public static string LogFilePath { get; } = InitLogFile();

        private static string InitLogFile()
        {
            var dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "SVT_UN",
                "logs");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, $"svt_un_{DateTime.Now:yyyyMMdd}.log");
        }

        public static string FindPythonExe()
        {
            string[] candidates =
            {
                @"C:\Program Files\ArcGIS\Pro\bin\Python\envs\arcgispro-py3\python.exe",
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    @"Programs\ArcGIS\Pro\bin\Python\envs\arcgispro-py3\python.exe"),
            };
            foreach (var c in candidates)
            {
                if (File.Exists(c)) return c;
            }
            return "python.exe";
        }

        public static string FindCliPy()
        {
            var dllDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? AppContext.BaseDirectory;
            string[] candidates =
            {
                Path.Combine(dllDir, "python", "cli.py"),
                Path.Combine(dllDir, "..", "..", "python", "cli.py"),
                @"c:\GIS\addin\SVT_UN\python\cli.py",
            };
            foreach (var c in candidates)
            {
                var full = Path.GetFullPath(c);
                if (File.Exists(full)) return full;
            }
            throw new FileNotFoundException("Không tìm thấy Install\\python\\cli.py cạnh SVT_UN.dll.");
        }

        public static void RequestCancelActive()
        {
            lock (_lock)
            {
                try
                {
                    if (!string.IsNullOrEmpty(_activeCancelFile))
                        File.WriteAllText(_activeCancelFile, "CANCEL", Encoding.UTF8);
                }
                catch { }
            }
        }

        private static void AppendLogFile(string line)
        {
            try
            {
                File.AppendAllText(LogFilePath, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {line}{Environment.NewLine}", Encoding.UTF8);
            }
            catch { }
        }

        public static Task<PythonResultEnvelope> RunAsync(
            string command,
            object argsObj,
            Action<double, string, string> onProgress = null,
            Action<LogEntry> onLog = null)
        {
            return Task.Run(() =>
            {
                var pythonExe = FindPythonExe();
                var cliPy = FindCliPy();
                var tmpDir = Path.Combine(Path.GetTempPath(), "SVT_UN_rpc");
                Directory.CreateDirectory(tmpDir);
                var stamp = $"{DateTime.Now:yyyyMMdd_HHmmss_fff}_{Guid.NewGuid().ToString("N").Substring(0, 6)}";
                var argsFile = Path.Combine(tmpDir, $"args_{stamp}.json");
                var cancelFile = Path.Combine(tmpDir, $"cancel_{stamp}.flag");

                var jsonArgs = JsonSerializer.Serialize(argsObj ?? new { });
                File.WriteAllText(argsFile, jsonArgs, new UTF8Encoding(false));

                var psi = new ProcessStartInfo
                {
                    FileName = pythonExe,
                    Arguments = $"\"{cliPy}\" {command} --args-file \"{argsFile}\" --cancel-file \"{cancelFile}\"",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8,
                };
                psi.Environment["PYTHONIOENCODING"] = "utf-8";
                psi.Environment["PYTHONUTF8"] = "1";

                var envelope = new PythonResultEnvelope();
                var stderrBuf = new StringBuilder();
                Process currentProc = null;

                try
                {
                    using (var proc = new Process { StartInfo = psi })
                    {
                        currentProc = proc;
                        lock (_lock)
                        {
                            _activeCancelFile = cancelFile;
                            _activeProcess = proc;
                        }

                        proc.Start();
                        var stderrTask = Task.Run(() => stderrBuf.Append(proc.StandardError.ReadToEnd()));

                        string line;
                        while ((line = proc.StandardOutput.ReadLine()) != null)
                        {
                            line = line.Trim();
                            if (string.IsNullOrEmpty(line)) continue;
                            if (!line.StartsWith("{"))
                            {
                                AppendLogFile($"[RAW] {line}");
                                continue;
                            }
                            try
                            {
                                using (var doc = JsonDocument.Parse(line))
                                {
                                    var root = doc.RootElement;
                                    var msgType = root.TryGetProperty("type", out var tp) ? tp.GetString() : "";
                                    var ts = root.TryGetProperty("ts", out var tse) ? tse.GetString() : DateTime.Now.ToString("HH:mm:ss");

                                    if (msgType == "progress")
                                    {
                                        var pct = root.TryGetProperty("pct", out var p) ? p.GetDouble() : 0;
                                        var stg = root.TryGetProperty("stage", out var s) ? s.GetString() : "";
                                        var det = root.TryGetProperty("detail", out var d) ? d.GetString() : "";
                                        onProgress?.Invoke(pct, stg, det);
                                    }
                                    else if (msgType == "log")
                                    {
                                        var lvl = root.TryGetProperty("level", out var le) ? le.GetString() : "INFO";
                                        var code = root.TryGetProperty("code", out var ce) ? ce.GetString() : "INF-INIT-00";
                                        var stg = root.TryGetProperty("stage", out var s) ? s.GetString() : "";
                                        var msg = root.TryGetProperty("message", out var m) ? m.GetString() : "";
                                        double[] zoom = null;
                                        if (root.TryGetProperty("zoom", out var z) && z.ValueKind == JsonValueKind.Array)
                                        {
                                            zoom = new double[z.GetArrayLength()];
                                            for (int i = 0; i < zoom.Length; i++) zoom[i] = z[i].GetDouble();
                                        }
                                        var (bg, fg) = LogEntry.ColorsFor(lvl);
                                        var entry = new LogEntry
                                        {
                                            Timestamp = ts,
                                            Level = lvl,
                                            Code = code,
                                            Stage = stg,
                                            Message = msg,
                                            BadgeBg = bg,
                                            BadgeFg = fg,
                                            ZoomBounds = zoom,
                                        };
                                        AppendLogFile($"[{lvl}] [{code}] [{stg}] {msg}");
                                        onLog?.Invoke(entry);
                                    }
                                    else if (msgType == "result")
                                    {
                                        envelope.Success = true;
                                        envelope.Data = root.GetProperty("data").Clone();
                                    }
                                    else if (msgType == "error")
                                    {
                                        envelope.Success = false;
                                        envelope.ErrorCode = root.TryGetProperty("code", out var ce) ? ce.GetString() : "ERR-RUNTIME";
                                        envelope.ErrorMessage = root.TryGetProperty("message", out var me) ? me.GetString() : "Lỗi không xác định";
                                        envelope.Cancelled = envelope.ErrorCode == "CANCELLED";
                                        var det = root.TryGetProperty("detail", out var de) ? de.GetString() : "";
                                        AppendLogFile($"[ERROR] {envelope.ErrorCode}: {envelope.ErrorMessage}\n{det}");
                                    }
                                }
                            }
                            catch (JsonException)
                            {
                                AppendLogFile($"[NONJSON] {line}");
                            }
                        }

                        stderrTask.Wait(5000);
                        proc.WaitForExit();

                        if (!envelope.Success && string.IsNullOrEmpty(envelope.ErrorMessage))
                        {
                            var errTxt = stderrBuf.ToString().Trim();
                            envelope.ErrorCode = proc.ExitCode == 2 ? "CANCELLED" : "ERR-RUNTIME";
                            envelope.Cancelled = proc.ExitCode == 2;
                            envelope.ErrorMessage = string.IsNullOrEmpty(errTxt)
                                ? $"Tiến trình Python kết thúc với mã {proc.ExitCode}."
                                : errTxt.Substring(0, Math.Min(500, errTxt.Length));
                        }
                    }
                }
                catch (Exception ex)
                {
                    envelope.Success = false;
                    envelope.ErrorCode = "ERR-BRIDGE";
                    envelope.ErrorMessage = ex.Message;
                    AppendLogFile($"[BRIDGE-EX] {ex}");
                }
                finally
                {
                    lock (_lock)
                    {
                        if (currentProc != null && ReferenceEquals(_activeProcess, currentProc))
                        {
                            _activeCancelFile = null;
                            _activeProcess = null;
                        }
                    }
                    try { if (File.Exists(argsFile)) File.Delete(argsFile); } catch { }
                    try { if (File.Exists(cancelFile)) File.Delete(cancelFile); } catch { }
                }
                return envelope;
            });
        }
    }
}
