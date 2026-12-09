// VBA Git 管理ツール 最終完成版 (srcフォルダ自動隠し属性対応・ローカル管理特化版) 2026年12月9日 更新
// 追加: コミットメモ確認＋日時付与 / 記録者(user.name・email)の初回登録 / Save時のブック世代バックアップ(backupフォルダ)
// 変更: ブックのバックアップは backup 直下に「ブック名_月.日_時分.拡張子」で保存（Saveの日時＝コミットメモ末尾の日時）
// 第1段: Save前のExcel保存確認 / 履歴に変更モジュールを表示
// 第2段: タグの強化（日本語の文で付与・一覧に★表示・タグだけ表示・空欄でOKして削除） / 古いコードの一部を取り出す手順をヘルプに追記
// 第3段: ローカルのリポジトリをGitHubへ初回登録する機能 / GitHub接続先変更 / 「GitHub送信のみ」を廃止 /
//        「初期設定」を「監視除外設定」へ改名 / グループ3を2段6ボタンに整理（バックアップを開くを移動）
// 第4段: 履歴一覧のダブルクリックで左右並列（Split）HTML差分をブラウザ表示（Shift-JIS対応・オフライン完結）
// ビルド例 (C# 5 互換 / .NET Framework 4.x):
//   csc /target:winexe /out:VbaGitTool.exe VbaGitTool.cs /r:System.Windows.Forms.dll /r:System.Drawing.dll

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using ComTypes = System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace VbaGitTool
{
    static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        static void Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += (s, e) =>
            {
                MessageBox.Show("予期しないエラーが発生しました:\n" + e.Exception.Message,
                    "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            };

            string targetDir = Environment.CurrentDirectory;
            if (args != null && args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                string rawArg = args[0].Trim().Trim('"');
                if (Directory.Exists(rawArg)) targetDir = rawArg;
            }

            Application.Run(new MainForm(targetDir));
        }
    }

    // =========================================================================
    // プロセス実行 / 引数エスケープ
    // =========================================================================
    public class CmdResult
    {
        public int ExitCode;
        public string Output;   // stdout のみ
        public string Error;    // stderr のみ
        public bool TimedOut;   // 時間切れで打ち切った
        public bool Success { get { return ExitCode == 0; } }
    }

    public class CommandRunner
    {
        private readonly Action<string> _log;

        public CommandRunner(Action<string> log)
        {
            _log = log;
        }

        public static string Quote(string arg)
        {
            if (arg == null) arg = "";
            if (arg.Length > 0 && arg.IndexOfAny(new[] { ' ', '\t', '\n', '\v', '"' }) < 0) return arg;

            var sb = new StringBuilder();
            sb.Append('"');
            int backslashes = 0;
            foreach (char c in arg)
            {
                if (c == '\\')
                {
                    backslashes++;
                }
                else if (c == '"')
                {
                    sb.Append('\\', backslashes * 2 + 1);
                    sb.Append('"');
                    backslashes = 0;
                }
                else
                {
                    if (backslashes > 0) { sb.Append('\\', backslashes); backslashes = 0; }
                    sb.Append(c);
                }
            }
            if (backslashes > 0) sb.Append('\\', backslashes * 2);
            sb.Append('"');
            return sb.ToString();
        }

        public static string JoinArgs(IEnumerable<string> args)
        {
            return string.Join(" ", args.Select(a => Quote(a)).ToArray());
        }

        public Task<CmdResult> GitAsync(string workDir, bool silent, params string[] args)
        {
            var all = new List<string> { "-c", "core.quotepath=false" };
            all.AddRange(args);
            return RunAsync("git", JoinArgs(all), workDir, silent);
        }

        /// <summary>文字コードを指定して git を実行する（Shift-JISのVBA差分取得用）。</summary>
        public Task<CmdResult> GitWithEncodingAsync(string workDir, bool silent, Encoding outputEncoding, params string[] args)
        {
            var all = new List<string> { "-c", "core.quotepath=false" };
            all.AddRange(args);
            return RunAsync("git", JoinArgs(all), workDir, silent, 0, outputEncoding);
        }

        /// <summary>標準出力を生のバイト配列で取得する（UTF-8のパスとShift-JISの本文が混在するdiff用）。</summary>
        public Task<byte[]> GitBytesAsync(string workDir, params string[] args)
        {
            var all = new List<string> { "-c", "core.quotepath=false" };
            all.AddRange(args);
            string arguments = JoinArgs(all);

            return Task.Run(() =>
            {
                var psi = new ProcessStartInfo
                {
                    FileName = "git",
                    Arguments = arguments,
                    WorkingDirectory = workDir,
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    CreateNoWindow = true
                };
                psi.EnvironmentVariables["GIT_TERMINAL_PROMPT"] = "0";

                try
                {
                    using (var proc = new Process { StartInfo = psi })
                    {
                        proc.ErrorDataReceived += (s, e) => { };
                        proc.Start();
                        proc.BeginErrorReadLine();
                        using (var ms = new MemoryStream())
                        {
                            proc.StandardOutput.BaseStream.CopyTo(ms);
                            proc.WaitForExit();
                            return proc.ExitCode == 0 ? ms.ToArray() : null;
                        }
                    }
                }
                catch
                {
                    return null;
                }
            });
        }

        /// <summary>時間切れつきで git を実行する（認証ウィンドウの放置などで止まらないようにする）。</summary>
        public Task<CmdResult> GitWithTimeoutAsync(string workDir, bool silent, int timeoutMs, params string[] args)
        {
            var all = new List<string> { "-c", "core.quotepath=false" };
            all.AddRange(args);
            return RunAsync("git", JoinArgs(all), workDir, silent, timeoutMs, null);
        }

        public Task<CmdResult> RunAsync(string fileName, string arguments, string workDir, bool silent)
        {
            return RunAsync(fileName, arguments, workDir, silent, 0, null);
        }

        public Task<CmdResult> RunAsync(string fileName, string arguments, string workDir, bool silent, int timeoutMs)
        {
            return RunAsync(fileName, arguments, workDir, silent, timeoutMs, null);
        }

        /// <summary>timeoutMs が 0 より大きいとき、その時間を過ぎたら、子プロセスごと終了する。</summary>
        public Task<CmdResult> RunAsync(string fileName, string arguments, string workDir, bool silent, int timeoutMs, Encoding outputEncoding)
        {
            return Task.Run(() =>
            {
                bool isGit = fileName.Equals("git", StringComparison.OrdinalIgnoreCase);
                Encoding enc = outputEncoding ?? (isGit ? Encoding.UTF8 : Encoding.Default);

                var psi = new ProcessStartInfo
                {
                    FileName = fileName,
                    Arguments = arguments,
                    WorkingDirectory = workDir,
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    CreateNoWindow = true,
                    StandardOutputEncoding = enc,
                    StandardErrorEncoding = isGit ? Encoding.UTF8 : Encoding.Default
                };
                psi.EnvironmentVariables["GIT_TERMINAL_PROMPT"] = "0";

                var sbOut = new StringBuilder();
                var sbErr = new StringBuilder();
                object gate = new object();

                try
                {
                    using (var proc = new Process { StartInfo = psi })
                    {
                        proc.OutputDataReceived += (s, e) =>
                        {
                            if (e.Data == null) return;
                            lock (gate) { sbOut.AppendLine(e.Data); }
                            if (!silent) _log("  " + e.Data);
                        };
                        proc.ErrorDataReceived += (s, e) =>
                        {
                            if (e.Data == null) return;
                            lock (gate) { sbErr.AppendLine(e.Data); }
                            if (!silent) _log("  " + e.Data);
                        };

                        proc.Start();
                        proc.BeginOutputReadLine();
                        proc.BeginErrorReadLine();

                        if (timeoutMs > 0 && !proc.WaitForExit(timeoutMs))
                        {
                            // 時間切れ: 認証ウィンドウの放置などで止まっているので、子プロセスごと終了する
                            KillTree(proc);
                            try { proc.WaitForExit(3000); } catch { }
                            lock (gate)
                            {
                                return new CmdResult { ExitCode = -2, TimedOut = true, Output = sbOut.ToString(), Error = sbErr.ToString() };
                            }
                        }
                        proc.WaitForExit();

                        lock (gate)
                        {
                            return new CmdResult { ExitCode = proc.ExitCode, Output = sbOut.ToString(), Error = sbErr.ToString() };
                        }
                    }
                }
                catch (Exception ex)
                {
                    if (!silent) _log("[エラー] コマンドを実行できませんでした: " + fileName + " (" + ex.Message + ")");
                    return new CmdResult { ExitCode = -1, Output = "", Error = ex.Message };
                }
            });
        }

        private static void KillTree(Process proc)
        {
            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = "taskkill",
                    Arguments = "/PID " + proc.Id + " /T /F",
                    UseShellExecute = false,
                    CreateNoWindow = true
                };
                using (Process k = Process.Start(psi))
                {
                    if (k != null) k.WaitForExit(5000);
                }
            }
            catch { }
            try { if (!proc.HasExited) proc.Kill(); } catch { }
        }
    }

    // =========================================================================
    // 入力検証
    // =========================================================================
    public static class Validation
    {
        private static readonly Regex HashRegex = new Regex("^[0-9a-fA-F]{4,40}$", RegexOptions.Compiled);

        public static bool IsValidCommitHash(string s)
        {
            return !string.IsNullOrEmpty(s) && HashRegex.IsMatch(s);
        }

        public static bool IsValidFolderName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            name = name.Trim();
            if (name == "." || name == "..") return false;
            if (name.EndsWith(".") || name.EndsWith(" ")) return false;
            return name.IndexOfAny(Path.GetInvalidFileNameChars()) < 0;
        }

        public static bool IsSafeCloneUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url)) return false;
            url = url.Trim();
            if (url.StartsWith("-")) return false;
            if (url.Any(c => char.IsWhiteSpace(c) || char.IsControl(c))) return false;
            return true;
        }

        public static string SanitizeMessage(string msg)
        {
            if (msg == null) return "";
            return msg.Replace("\r", " ").Replace("\n", " ").Trim();
        }
    }

    // =========================================================================
    // 右クリックメニュー登録 (HKCU / 管理者権限不要)
    // =========================================================================
    public static class ContextMenuRegistrar
    {
        private const string RegKeyBg = @"Software\Classes\Directory\Background\shell\VbaGitTool";
        private const string RegKeyDir = @"Software\Classes\Directory\shell\VbaGitTool";

        public static bool IsRegistered()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(RegKeyBg))
            {
                return key != null;
            }
        }

        public static void Unregister()
        {
            Registry.CurrentUser.DeleteSubKeyTree(RegKeyBg, false);
            Registry.CurrentUser.DeleteSubKeyTree(RegKeyDir, false);
        }

        public static void Register(string exePath)
        {
            Write(RegKeyBg, exePath, "\"" + exePath + "\" \"%V\"");
            Write(RegKeyDir, exePath, "\"" + exePath + "\" \"%1\"");
        }

        private static void Write(string keyPath, string exePath, string command)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(keyPath))
            {
                key.SetValue("", "VBA Git 管理ツールを開く");
                key.SetValue("Icon", exePath);
                using (var cmd = key.CreateSubKey("command"))
                {
                    cmd.SetValue("", command);
                }
            }
        }
    }

    // =========================================================================
    // Excel 連携（起動中のExcelから bin 内ブックの保存状態を確認し、必要なら保存する）
    // =========================================================================
    public class OpenWorkbook
    {
        public string FullName;
        public string Name;
        public bool Saved;        // true = 保存していない変更なし
        public bool ReadOnly;
        public bool Unreadable;   // Excelが操作を受け付けず、状態を確認できなかった
        public string Error;
        public object Com;
    }

    public static class ExcelBridge
    {
        [DllImport("ole32.dll")]
        private static extern int GetRunningObjectTable(int reserved, out ComTypes.IRunningObjectTable prot);

        [DllImport("ole32.dll")]
        private static extern int CreateBindCtx(int reserved, out ComTypes.IBindCtx ppbc);

        private static object GetProp(object o, string name)
        {
            return o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null);
        }

        private static Exception Unwrap(Exception ex)
        {
            TargetInvocationException tie = ex as TargetInvocationException;
            return (tie != null && tie.InnerException != null) ? tie.InnerException : ex;
        }

        private static bool IsTargetPath(string display, string binDir)
        {
            try
            {
                if (string.IsNullOrEmpty(display) || !Path.IsPathRooted(display)) return false;
                if (!ProjectFiles.IsWorkbook(display)) return false;
                string dir = Path.GetDirectoryName(display);
                if (dir == null) return false;
                return string.Equals(dir.TrimEnd('\\', '/'), binDir.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 起動中の全Excel（複数起動も含む）から、binDir 直下のブックを探して保存状態を取得する。
        /// 使い終わったら Release を呼ぶこと。
        /// </summary>
        public static List<OpenWorkbook> FindOpenWorkbooks(string binDir, Action<string> log)
        {
            var result = new List<OpenWorkbook>();
            ComTypes.IRunningObjectTable rot = null;
            ComTypes.IEnumMoniker en = null;
            try
            {
                string target;
                try { target = Path.GetFullPath(binDir); }
                catch { return result; }

                if (GetRunningObjectTable(0, out rot) != 0 || rot == null) return result;
                rot.EnumRunning(out en);
                if (en == null) return result;
                en.Reset();

                var mons = new ComTypes.IMoniker[1];
                while (en.Next(1, mons, IntPtr.Zero) == 0)
                {
                    ComTypes.IMoniker mon = mons[0];
                    ComTypes.IBindCtx ctx = null;
                    object obj = null;
                    try
                    {
                        if (CreateBindCtx(0, out ctx) != 0 || ctx == null) continue;

                        string display;
                        mon.GetDisplayName(ctx, null, out display);
                        if (!IsTargetPath(display, target)) continue;

                        rot.GetObject(mon, out obj);
                        if (obj == null) continue;

                        var wb = new OpenWorkbook { FullName = display, Name = Path.GetFileName(display), Com = obj };
                        try
                        {
                            wb.Saved = (bool)GetProp(obj, "Saved");
                            wb.ReadOnly = (bool)GetProp(obj, "ReadOnly");
                        }
                        catch (Exception ex)
                        {
                            wb.Unreadable = true;
                            wb.Error = Unwrap(ex).Message;
                        }
                        result.Add(wb);
                        obj = null;   // 所有権を result へ移した
                    }
                    catch (Exception ex)
                    {
                        if (log != null) log("[警告] Excel連携の確認中にエラーが発生しました: " + Unwrap(ex).Message);
                    }
                    finally
                    {
                        if (obj != null) { try { Marshal.ReleaseComObject(obj); } catch { } }
                        if (ctx != null) { try { Marshal.ReleaseComObject(ctx); } catch { } }
                        if (mon != null) { try { Marshal.ReleaseComObject(mon); } catch { } }
                    }
                }
            }
            catch (Exception ex)
            {
                if (log != null) log("[警告] 起動中のExcelを確認できませんでした: " + Unwrap(ex).Message);
            }
            finally
            {
                if (en != null) { try { Marshal.ReleaseComObject(en); } catch { } }
                if (rot != null) { try { Marshal.ReleaseComObject(rot); } catch { } }
            }
            return result;
        }

        /// <summary>ブックを上書き保存する。Excelが取り込み中のときは数回やり直す。</summary>
        public static bool TrySave(OpenWorkbook wb, out string error)
        {
            error = "";
            for (int attempt = 0; attempt < 3; attempt++)
            {
                try
                {
                    wb.Com.GetType().InvokeMember("Save", BindingFlags.InvokeMethod, null, wb.Com, null);

                    // ブック内のマクロ(BeforeSave等)が保存を取りやめた場合に備えて、保存済みになったか確認する
                    bool saved = (bool)GetProp(wb.Com, "Saved");
                    if (!saved)
                    {
                        error = "保存が完了しませんでした（ブック内のマクロが保存を中止した可能性があります）。";
                        return false;
                    }
                    wb.Saved = true;
                    return true;
                }
                catch (Exception ex)
                {
                    Exception inner = Unwrap(ex);
                    COMException ce = inner as COMException;
                    uint code = ce != null ? unchecked((uint)ce.ErrorCode) : 0;
                    bool busy = (code == 0x80010001u || code == 0x8001010Au);   // 呼び出し拒否 / しばらくしてから再試行
                    if (busy && attempt < 2)
                    {
                        System.Threading.Thread.Sleep(700);
                        continue;
                    }
                    error = busy
                        ? "Excelが操作を受け付けられませんでした（セルの編集中や、ダイアログが開いている可能性があります）。"
                        : inner.Message;
                    return false;
                }
            }
            return false;
        }

        public static void Release(List<OpenWorkbook> list)
        {
            if (list == null) return;
            foreach (OpenWorkbook w in list)
            {
                try { if (w.Com != null) Marshal.ReleaseComObject(w.Com); } catch { }
                w.Com = null;
            }
        }
    }

    // =========================================================================
    // HTML差分ビューア生成（左右並列 Split 表示・完全オフライン完結）
    // =========================================================================
    public static class DiffHtmlBuilder
    {
        private const int KeepTempDiffFiles = 10;
        private static readonly Regex DiffHeaderRegex = new Regex(@"^diff --git a/(.+) b/(.+)$", RegexOptions.Compiled);
        private static readonly Regex HunkHeaderRegex = new Regex(@"^@@ -(\d+)(?:,\d+)? \+(\d+)(?:,\d+)? @@(.*)$", RegexOptions.Compiled);

        private class DiffRow
        {
            public bool IsHunkHeader;
            public string HunkText;
            public int? LeftNo;
            public string LeftText;
            public string LeftKind;   // "", "ctx", "del", "empty"
            public int? RightNo;
            public string RightText;
            public string RightKind;  // "", "ctx", "add", "empty"
        }

        private class DiffFile
        {
            public string DisplayPath;
            public string Status;     // "変更", "追加", "削除"
            public bool IsBinary;
            public int AddedCount;
            public int RemovedCount;
            public List<DiffRow> Rows = new List<DiffRow>();
        }

        private static string HtmlEncode(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            var sb = new StringBuilder(s.Length + 16);
            foreach (char c in s)
            {
                switch (c)
                {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\'': sb.Append("&#39;"); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }

        private static List<DiffFile> ParseUnifiedDiff(string rawDiff)
        {
            var files = new List<DiffFile>();
            if (string.IsNullOrEmpty(rawDiff)) return files;

            string[] lines = rawDiff.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            DiffFile current = null;
            int leftNo = 0;
            int rightNo = 0;
            bool inHunk = false;

            var delBuf = new List<KeyValuePair<int, string>>();
            var addBuf = new List<KeyValuePair<int, string>>();

            Action flushChangeBlock = () =>
            {
                if (current == null || (delBuf.Count == 0 && addBuf.Count == 0)) return;
                int max = Math.Max(delBuf.Count, addBuf.Count);
                for (int k = 0; k < max; k++)
                {
                    var row = new DiffRow();
                    if (k < delBuf.Count)
                    {
                        row.LeftNo = delBuf[k].Key;
                        row.LeftText = delBuf[k].Value;
                        row.LeftKind = "del";
                    }
                    else
                    {
                        row.LeftNo = null;
                        row.LeftText = "";
                        row.LeftKind = "empty";
                    }

                    if (k < addBuf.Count)
                    {
                        row.RightNo = addBuf[k].Key;
                        row.RightText = addBuf[k].Value;
                        row.RightKind = "add";
                    }
                    else
                    {
                        row.RightNo = null;
                        row.RightText = "";
                        row.RightKind = "empty";
                    }
                    current.Rows.Add(row);
                }
                delBuf.Clear();
                addBuf.Clear();
            };

            foreach (string rawLine in lines)
            {
                Match mh = DiffHeaderRegex.Match(rawLine);
                if (mh.Success)
                {
                    flushChangeBlock();
                    string path = mh.Groups[2].Value;
                    if (path.StartsWith("src/", StringComparison.OrdinalIgnoreCase))
                    {
                        path = path.Substring(4);
                    }
                    current = new DiffFile
                    {
                        DisplayPath = path,
                        Status = "変更"
                    };
                    files.Add(current);
                    inHunk = false;
                    continue;
                }

                if (current == null) continue;

                if (!inHunk)
                {
                    if (rawLine.StartsWith("new file mode", StringComparison.Ordinal))
                    {
                        current.Status = "追加";
                        continue;
                    }
                    if (rawLine.StartsWith("deleted file mode", StringComparison.Ordinal))
                    {
                        current.Status = "削除";
                        continue;
                    }
                    if (rawLine.StartsWith("Binary files ", StringComparison.Ordinal) || rawLine.StartsWith("GIT binary patch", StringComparison.Ordinal))
                    {
                        current.IsBinary = true;
                        continue;
                    }
                }

                Match mk = HunkHeaderRegex.Match(rawLine);
                if (mk.Success)
                {
                    flushChangeBlock();
                    int.TryParse(mk.Groups[1].Value, out leftNo);
                    int.TryParse(mk.Groups[2].Value, out rightNo);
                    inHunk = true;
                    current.Rows.Add(new DiffRow
                    {
                        IsHunkHeader = true,
                        HunkText = rawLine
                    });
                    continue;
                }

                if (!inHunk) continue;

                if (rawLine.StartsWith("-", StringComparison.Ordinal))
                {
                    delBuf.Add(new KeyValuePair<int, string>(leftNo++, rawLine.Substring(1)));
                    current.RemovedCount++;
                }
                else if (rawLine.StartsWith("+", StringComparison.Ordinal))
                {
                    addBuf.Add(new KeyValuePair<int, string>(rightNo++, rawLine.Substring(1)));
                    current.AddedCount++;
                }
                else if (rawLine.StartsWith(" ", StringComparison.Ordinal))
                {
                    flushChangeBlock();
                    string txt = rawLine.Substring(1);
                    current.Rows.Add(new DiffRow
                    {
                        LeftNo = leftNo++,
                        LeftText = txt,
                        LeftKind = "ctx",
                        RightNo = rightNo++,
                        RightText = txt,
                        RightKind = "ctx"
                    });
                }
                else if (rawLine.StartsWith("\\ No newline", StringComparison.Ordinal))
                {
                    // 末尾改行なしマーカーは無視
                }
            }

            flushChangeBlock();
            return files;
        }

        private static void PruneTempFiles(string tempDir)
        {
            try
            {
                var files = Directory.GetFiles(tempDir, "diff_*.html")
                    .Select(f => new FileInfo(f))
                    .OrderByDescending(fi => fi.LastWriteTimeUtc)
                    .Skip(KeepTempDiffFiles);
                foreach (FileInfo fi in files)
                {
                    try { fi.Delete(); } catch { }
                }
            }
            catch { }
        }

        private static string DecodeMixedDiff(byte[] rawBytes)
        {
            if (rawBytes == null || rawBytes.Length == 0) return "";
            Encoding utf8 = Encoding.UTF8;
            Encoding sjis;
            try { sjis = Encoding.GetEncoding(932); }
            catch { sjis = Encoding.Default; }

            var sb = new StringBuilder(rawBytes.Length);
            int start = 0;
            while (start < rawBytes.Length)
            {
                int nl = Array.IndexOf(rawBytes, (byte)'\n', start);
                int end = (nl >= 0) ? nl : rawBytes.Length;
                int len = end - start;
                if (len > 0 && rawBytes[start + len - 1] == (byte)'\r') len--;

                // diff --git / --- / +++ / Binary files などのヘッダ行は UTF-8、それ以外（VBAコード）は Shift-JIS
                string headCheck = (len > 0) ? Encoding.ASCII.GetString(rawBytes, start, Math.Min(len, 16)) : "";
                bool isHeader = headCheck.StartsWith("diff --git ", StringComparison.Ordinal)
                             || headCheck.StartsWith("--- ", StringComparison.Ordinal)
                             || headCheck.StartsWith("+++ ", StringComparison.Ordinal)
                             || headCheck.StartsWith("Binary files ", StringComparison.Ordinal)
                             || headCheck.StartsWith("rename from ", StringComparison.Ordinal)
                             || headCheck.StartsWith("rename to ", StringComparison.Ordinal);

                string line = (len > 0) ? (isHeader ? utf8 : sjis).GetString(rawBytes, start, len) : "";
                sb.AppendLine(line);
                start = (nl >= 0) ? nl + 1 : rawBytes.Length;
            }
            return sb.ToString();
        }

        /// <summary>
        /// 差分HTMLを生成して %TEMP%\VbaGitTool_Diff\ へ保存し、ファイルパスを返す。
        /// 差分ファイルが0件の場合は null を返す。
        /// </summary>
        public static string BuildAndSave(string projectName, string commitHash, string commitDate, string commitSubject, string tagsText, byte[] rawDiffBytes)
        {
            string rawDiff = DecodeMixedDiff(rawDiffBytes);
            List<DiffFile> files = ParseUnifiedDiff(rawDiff);
            if (files.Count == 0) return null;

            string tempDir = Path.Combine(Path.GetTempPath(), "VbaGitTool_Diff");
            Directory.CreateDirectory(tempDir);

            int totalAdd = files.Sum(f => f.AddedCount);
            int totalDel = files.Sum(f => f.RemovedCount);

            var sb = new StringBuilder(32768);
            sb.AppendLine("<!DOCTYPE html>");
            sb.AppendLine("<html lang=\"ja\">");
            sb.AppendLine("<head>");
            sb.AppendLine("<meta charset=\"UTF-8\">");
            sb.AppendLine("<meta name=\"viewport\" content=\"width=device-width, initial-scale=1.0\">");
            sb.AppendLine("<title>差分表示 [" + HtmlEncode(commitHash) + "] - " + HtmlEncode(projectName) + "</title>");
            sb.AppendLine("<style>");
            sb.AppendLine("  * { box-sizing: border-box; }");
            sb.AppendLine("  body { margin: 0; font-family: 'Yu Gothic UI', 'Meiryo', sans-serif; background: #f6f8fa; color: #1f2328; font-size: 14px; }");
            sb.AppendLine("  header { position: sticky; top: 0; z-index: 10; background: #ffffff; border-bottom: 1px solid #d0d7de; padding: 14px 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.04); }");
            sb.AppendLine("  .hdr-top { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; }");
            sb.AppendLine("  .title { font-size: 16px; font-weight: bold; }");
            sb.AppendLine("  .hash { font-family: Consolas, monospace; background: #ddf4ff; color: #0969da; padding: 2px 7px; border-radius: 4px; font-size: 13px; margin-right: 8px; }");
            sb.AppendLine("  .meta { margin-top: 6px; color: #57606a; font-size: 13px; }");
            sb.AppendLine("  .tag-badge { display: inline-block; background: #fff8c5; color: #9a6700; border: 1px solid #d4a72c; border-radius: 12px; padding: 1px 9px; font-size: 12px; font-weight: bold; margin-left: 8px; }");
            sb.AppendLine("  .btn-group button { background: #f6f8fa; border: 1px solid #d0d7de; border-radius: 6px; padding: 5px 12px; cursor: pointer; font-size: 12px; margin-left: 6px; font-family: inherit; }");
            sb.AppendLine("  .btn-group button:hover { background: #eaeef2; }");
            sb.AppendLine("  main { max-width: 1600px; margin: 16px auto 40px; padding: 0 16px; }");
            sb.AppendLine("  .toc { background: #ffffff; border: 1px solid #d0d7de; border-radius: 6px; padding: 12px 16px; margin-bottom: 16px; }");
            sb.AppendLine("  .toc-title { font-weight: bold; margin-bottom: 8px; font-size: 13px; color: #57606a; }");
            sb.AppendLine("  .toc-list { display: flex; flex-wrap: wrap; gap: 8px; list-style: none; margin: 0; padding: 0; }");
            sb.AppendLine("  .toc-list a { display: inline-flex; align-items: center; gap: 6px; text-decoration: none; color: #0969da; background: #f6f8fa; border: 1px solid #d0d7de; border-radius: 6px; padding: 4px 10px; font-size: 12.5px; }");
            sb.AppendLine("  .toc-list a:hover { background: #ddf4ff; border-color: #54aeff; }");
            sb.AppendLine("  .stat-add { color: #1a7f37; font-weight: bold; font-family: Consolas, monospace; }");
            sb.AppendLine("  .stat-del { color: #cf222e; font-weight: bold; font-family: Consolas, monospace; }");
            sb.AppendLine("  .badge { font-size: 11px; padding: 1px 6px; border-radius: 4px; font-weight: bold; }");
            sb.AppendLine("  .b-add { background: #dafbe1; color: #116329; }");
            sb.AppendLine("  .b-del { background: #ffebe9; color: #82071e; }");
            sb.AppendLine("  .b-mod { background: #ddf4ff; color: #0550ae; }");
            sb.AppendLine("  .b-bin { background: #eaeef2; color: #57606a; }");
            sb.AppendLine("  details.file-card { background: #ffffff; border: 1px solid #d0d7de; border-radius: 6px; margin-bottom: 16px; overflow: hidden; }");
            sb.AppendLine("  details.file-card > summary { list-style: none; cursor: pointer; background: #f6f8fa; padding: 9px 14px; border-bottom: 1px solid #d0d7de; display: flex; align-items: center; justify-content: space-between; font-weight: bold; user-select: none; }");
            sb.AppendLine("  details.file-card > summary::-webkit-details-marker { display: none; }");
            sb.AppendLine("  details.file-card:not([open]) > summary { border-bottom: none; }");
            sb.AppendLine("  .file-name { font-family: Consolas, 'Yu Gothic UI', monospace; font-size: 13.5px; }");
            sb.AppendLine("  .binary-note { padding: 14px 18px; color: #57606a; font-style: italic; }");
            sb.AppendLine("  .diff-wrap { overflow-x: auto; }");
            sb.AppendLine("  table.diff { width: 100%; border-collapse: collapse; table-layout: fixed; font-family: Consolas, 'MS Gothic', monospace; font-size: 12.5px; line-height: 1.5; }");
            sb.AppendLine("  table.diff col.ln { width: 48px; }");
            sb.AppendLine("  table.diff col.code { width: calc(50% - 48px); }");
            sb.AppendLine("  table.diff td { padding: 1px 8px; vertical-align: top; border-right: 1px solid #eaeef2; }");
            sb.AppendLine("  table.diff td.ln { text-align: right; color: #6e7781; background: #f6f8fa; user-select: none; padding-right: 8px; border-right: 1px solid #d0d7de; }");
            sb.AppendLine("  table.diff td.code { white-space: pre-wrap; word-break: break-all; }");
            sb.AppendLine("  table.diff td.mid { border-right: 2px solid #d0d7de; }");
            sb.AppendLine("  table.diff tr.hunk td { background: #ddf4ff; color: #0550ae; padding: 4px 10px; border-top: 1px solid #d0d7de; border-bottom: 1px solid #d0d7de; font-size: 12px; }");
            sb.AppendLine("  td.del { background: #ffebe9; }");
            sb.AppendLine("  td.ln-del { background: #ffd7d5; color: #82071e; }");
            sb.AppendLine("  td.add { background: #e6ffec; }");
            sb.AppendLine("  td.ln-add { background: #ccffd8; color: #116329; }");
            sb.AppendLine("  td.empty { background: #f6f8fa; }");
            sb.AppendLine("  .side-hdr th { background: #f6f8fa; color: #57606a; font-size: 11.5px; font-weight: normal; text-align: left; padding: 4px 10px; border-bottom: 1px solid #d0d7de; }");
            sb.AppendLine("  .side-hdr th.mid { border-right: 2px solid #d0d7de; }");
            sb.AppendLine("</style>");
            sb.AppendLine("</head>");
            sb.AppendLine("<body>");

            // ヘッダー
            sb.AppendLine("<header>");
            sb.AppendLine("  <div class=\"hdr-top\">");
            sb.AppendLine("    <div class=\"title\"><span class=\"hash\">" + HtmlEncode(commitHash) + "</span>" + HtmlEncode(commitSubject) +
                (string.IsNullOrEmpty(tagsText) ? "" : "<span class=\"tag-badge\">★ " + HtmlEncode(tagsText) + "</span>") + "</div>");
            sb.AppendLine("    <div class=\"btn-group\">");
            sb.AppendLine("      <button type=\"button\" onclick=\"toggleAll(true)\">すべて開く</button>");
            sb.AppendLine("      <button type=\"button\" onclick=\"toggleAll(false)\">すべて閉じる</button>");
            sb.AppendLine("    </div>");
            sb.AppendLine("  </div>");
            sb.AppendLine("  <div class=\"meta\">プロジェクト: <strong>" + HtmlEncode(projectName) + "</strong> ｜ 日付: " + HtmlEncode(commitDate) +
                " ｜ 変更ファイル: " + files.Count + "件 （<span class=\"stat-add\">+" + totalAdd + "</span> / <span class=\"stat-del\">-" + totalDel + "</span>）</div>");
            sb.AppendLine("</header>");

            sb.AppendLine("<main>");

            // 目次
            sb.AppendLine("  <div class=\"toc\">");
            sb.AppendLine("    <div class=\"toc-title\">変更されたモジュール一覧（クリックでジャンプ）</div>");
            sb.AppendLine("    <ul class=\"toc-list\">");
            for (int i = 0; i < files.Count; i++)
            {
                DiffFile f = files[i];
                string badgeClass = f.IsBinary ? "b-bin" : (f.Status == "追加" ? "b-add" : (f.Status == "削除" ? "b-del" : "b-mod"));
                string badgeLabel = f.IsBinary ? "バイナリ" : f.Status;
                string stat = f.IsBinary
                    ? ""
                    : " <span class=\"stat-add\">+" + f.AddedCount + "</span> <span class=\"stat-del\">-" + f.RemovedCount + "</span>";
                sb.AppendLine("      <li><a href=\"#file-" + i + "\"><span class=\"badge " + badgeClass + "\">" + badgeLabel + "</span>" + HtmlEncode(f.DisplayPath) + stat + "</a></li>");
            }
            sb.AppendLine("    </ul>");
            sb.AppendLine("  </div>");

            // 各ファイルの差分カード
            for (int i = 0; i < files.Count; i++)
            {
                DiffFile f = files[i];
                string badgeClass = f.IsBinary ? "b-bin" : (f.Status == "追加" ? "b-add" : (f.Status == "削除" ? "b-del" : "b-mod"));
                string badgeLabel = f.IsBinary ? "バイナリ" : f.Status;
                string stat = f.IsBinary
                    ? "<span class=\"badge b-bin\">バイナリ</span>"
                    : "<span class=\"stat-add\">+" + f.AddedCount + "</span> / <span class=\"stat-del\">-" + f.RemovedCount + "</span>";

                sb.AppendLine("  <details class=\"file-card\" open id=\"file-" + i + "\">");
                sb.AppendLine("    <summary><span class=\"file-name\"><span class=\"badge " + badgeClass + "\">" + badgeLabel + "</span> " + HtmlEncode(f.DisplayPath) + "</span><span>" + stat + "</span></summary>");

                if (f.IsBinary)
                {
                    sb.AppendLine("    <div class=\"binary-note\">バイナリファイル（フォームのデザイン情報 .frx 等）のため、テキスト差分は省略されました。</div>");
                }
                else
                {
                    sb.AppendLine("    <div class=\"diff-wrap\">");
                    sb.AppendLine("      <table class=\"diff\">");
                    sb.AppendLine("        <colgroup><col class=\"ln\"><col class=\"code\"><col class=\"ln\"><col class=\"code\"></colgroup>");
                    sb.AppendLine("        <thead><tr class=\"side-hdr\"><th colspan=\"2\" class=\"mid\">変更前（1つ前の状態）</th><th colspan=\"2\">変更後（このSaveの状態）</th></tr></thead>");
                    sb.AppendLine("        <tbody>");

                    foreach (DiffRow row in f.Rows)
                    {
                        if (row.IsHunkHeader)
                        {
                            sb.AppendLine("          <tr class=\"hunk\"><td colspan=\"4\">" + HtmlEncode(row.HunkText) + "</td></tr>");
                            continue;
                        }

                        string lLnCls = row.LeftKind == "del" ? "ln ln-del" : (row.LeftKind == "empty" ? "ln empty" : "ln");
                        string lCodeCls = row.LeftKind == "del" ? "code del mid" : (row.LeftKind == "empty" ? "code empty mid" : "code mid");
                        string rLnCls = row.RightKind == "add" ? "ln ln-add" : (row.RightKind == "empty" ? "ln empty" : "ln");
                        string rCodeCls = row.RightKind == "add" ? "code add" : (row.RightKind == "empty" ? "code empty" : "code");

                        string lNum = row.LeftNo.HasValue ? row.LeftNo.Value.ToString(CultureInfo.InvariantCulture) : "";
                        string rNum = row.RightNo.HasValue ? row.RightNo.Value.ToString(CultureInfo.InvariantCulture) : "";

                        sb.Append("          <tr>");
                        sb.Append("<td class=\"").Append(lLnCls).Append("\">").Append(lNum).Append("</td>");
                        sb.Append("<td class=\"").Append(lCodeCls).Append("\">").Append(HtmlEncode(row.LeftText)).Append("</td>");
                        sb.Append("<td class=\"").Append(rLnCls).Append("\">").Append(rNum).Append("</td>");
                        sb.Append("<td class=\"").Append(rCodeCls).Append("\">").Append(HtmlEncode(row.RightText)).Append("</td>");
                        sb.AppendLine("</tr>");
                    }

                    sb.AppendLine("        </tbody>");
                    sb.AppendLine("      </table>");
                    sb.AppendLine("    </div>");
                }
                sb.AppendLine("  </details>");
            }

            sb.AppendLine("</main>");
            sb.AppendLine("<script>");
            sb.AppendLine("  function toggleAll(open) {");
            sb.AppendLine("    var list = document.querySelectorAll('details.file-card');");
            sb.AppendLine("    for (var i = 0; i < list.length; i++) { list[i].open = open; }");
            sb.AppendLine("  }");
            sb.AppendLine("</script>");
            sb.AppendLine("</body>");
            sb.AppendLine("</html>");

            string safeHash = Regex.Replace(commitHash ?? "diff", "[^0-9a-zA-Z_-]", "");
            string fileName = "diff_" + safeHash + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".html";
            string outPath = Path.Combine(tempDir, fileName);
            File.WriteAllText(outPath, sb.ToString(), new UTF8Encoding(true));

            PruneTempFiles(tempDir);
            return outPath;
        }
    }

    // =========================================================================
    // 退避（バックアップ）/ .gitignore 補助 / フォルダ自動補正 / src隠し属性
    // =========================================================================
    public static class ProjectFiles
    {
        // backup/ は Git に入れない（ブックのコピーが履歴に紛れ込むのを防ぐ）
        public static readonly string[] DefaultIgnoreLines = { "bin/*", "!bin/.gitkeep", "~$*", "backup/" };

        public const string BackupFolderName = "backup";
        private const string RestorePrefix = "restore_";   // 復元・Pull直前の src/bin 退避

        // ブックのバックアップ名の末尾につける日時スタンプ（例: _01.06_0902 = 1月6日 9時02分）
        private static readonly Regex StampRegex = new Regex(@"_\d{2}\.\d{2}_\d{4}$", RegexOptions.Compiled);
        private static readonly Regex BackupNameRegex = new Regex(@"^(?<base>.+)_\d{2}\.\d{2}_\d{4}(?<ext>\.[^.]+)$", RegexOptions.Compiled);
        private const int KeepSaveBackups = 10;
        private const int KeepRestoreBackups = 10;
        public const long BackupWarnBytes = 1024L * 1024L * 1024L;   // 合計1GBで警告

        private static readonly string[] WorkbookExtensions =
            { ".xls", ".xlsx", ".xlsm", ".xlsb", ".xlam", ".xla", ".xltm", ".xltx", ".xlt" };

        /// <summary>
        /// 指定フォルダ（カレント）と1階層上の親フォルダを確認し、
        /// bin フォルダ内から起動された場合は1階層上の親フォルダへ自動補正する。
        /// </summary>
        public static string ResolveProjectRoot(string dir, out bool adjusted)
        {
            adjusted = false;
            if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir)) return dir;

            string trimmed = dir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

            if (HasGitFolder(trimmed)) return trimmed;

            DirectoryInfo parentInfo = null;
            try { parentInfo = Directory.GetParent(trimmed); } catch { }
            if (parentInfo == null || !parentInfo.Exists) return trimmed;

            string parentPath = parentInfo.FullName;
            string currentFolderName = Path.GetFileName(trimmed);

            bool parentHasGit = HasGitFolder(parentPath);
            bool isBinFolder = currentFolderName.Equals("bin", StringComparison.OrdinalIgnoreCase);
            bool parentHasMarkers = Directory.Exists(Path.Combine(parentPath, "bin"))
                                 || Directory.Exists(Path.Combine(parentPath, "src"));

            if (isBinFolder && (parentHasGit || parentHasMarkers))
            {
                adjusted = true;
                return parentPath;
            }

            return trimmed;
        }

        private static bool HasGitFolder(string path)
        {
            string dotGit = Path.Combine(path, ".git");
            return Directory.Exists(dotGit) || File.Exists(dotGit);
        }

        /// <summary>
        /// src フォルダの隠しファイル属性（Hidden）を設定・解除する。
        /// ユーザーが直接編集しないよう普段は隠し属性を付与し、vbacやgitが書き換える直前に一時解除する。
        /// </summary>
        public static void SetSrcHidden(string projectDir, bool hidden)
        {
            try
            {
                string srcPath = Path.Combine(projectDir, "src");
                if (!Directory.Exists(srcPath)) return;

                var di = new DirectoryInfo(srcPath);
                if (hidden)
                {
                    if ((di.Attributes & FileAttributes.Hidden) == 0)
                    {
                        di.Attributes |= FileAttributes.Hidden;
                    }
                }
                else
                {
                    if ((di.Attributes & FileAttributes.Hidden) != 0)
                    {
                        di.Attributes &= ~FileAttributes.Hidden;
                    }
                }
            }
            catch { }
        }

        // ---------------------------------------------------------------------
        // backup フォルダ
        // ---------------------------------------------------------------------
        public static string GetBackupRoot(string dir)
        {
            return Path.Combine(dir, BackupFolderName);
        }

        private static void EnsureBackupReadme(string root)
        {
            try
            {
                string readme = Path.Combine(root, "README.txt");
                if (File.Exists(readme) && File.ReadAllText(readme, Encoding.UTF8).Contains("[README v2]")) return;

                string text =
                    "このフォルダは「VBA Git 管理ツール」が自動で作るバックアップ置き場です。\r\n" +
                    "（Gitの履歴には含まれません。フォルダごと別の場所へコピーしても構いません）\r\n\r\n" +
                    "■ ブック名_月.日_時分.xlsm など（例: 給油集計表_11.16_0902.xlsm）\r\n" +
                    "  「Save」を実行するたびに作られる、Excelブック本体のコピーです（シートの内容も含みます）。\r\n" +
                    "  名前の末尾は Save した日時です（11.16 = 11月16日、0902 = 9時02分）。\r\n" +
                    "  Gitの履歴にはVBAコードしか記録されないため、シートのデータや書式を\r\n" +
                    "  昔の状態に戻したいときに使います。\r\n" +
                    "  使い方: 戻りたい日時のブックを開き、必要なシートやセルを今のブックへコピーしてください。\r\n" +
                    "  ツールの「過去の履歴」一覧にあるコミットメモ末尾の日時（例: 2026/11/16 09:02）と見比べられます。\r\n" +
                    "  ブックごとに最新10回分だけ保持されます（古いものは自動で削除されます）。\r\n" +
                    "  ※このフォルダのブックは、直接開いて上書き保存せず、別の場所へコピーしてから開いてください。\r\n\r\n" +
                    "■ restore_日時 フォルダ\r\n" +
                    "  「復元」「Pull」を実行する直前の、src フォルダと bin フォルダの退避です。\r\n" +
                    "  操作をやり直したいときに使います。最新10回分だけ保持されます。\r\n\r\n" +
                    "[README v2]\r\n";
                File.WriteAllText(readme, text, new UTF8Encoding(true));
            }
            catch { }
        }

        private static void PruneBackups(string root, string prefix, int keep)
        {
            try
            {
                foreach (string old in Directory.GetDirectories(root, prefix + "*")
                    .OrderByDescending(d => Path.GetFileName(d)).Skip(keep))
                {
                    try { Directory.Delete(old, true); } catch { }
                }
            }
            catch { }
        }

        public static long GetDirectorySize(string path)
        {
            long total = 0;
            try
            {
                foreach (string f in Directory.GetFiles(path, "*", SearchOption.AllDirectories))
                {
                    try { total += new FileInfo(f).Length; } catch { }
                }
            }
            catch { }
            return total;
        }

        public static bool IsWorkbook(string path)
        {
            string name = Path.GetFileName(path);
            if (name.StartsWith("~$")) return false;
            string ext = Path.GetExtension(name);
            return WorkbookExtensions.Any(e => e.Equals(ext, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// 復元・Pull の直前に src と bin を backup\restore_日時 へ退避する。
        /// 戻り値: 退避先パス / 退避対象なしなら "" / 失敗なら null
        /// </summary>
        public static string BackupWorkingState(string dir, Action<string> log)
        {
            try
            {
                string src = Path.Combine(dir, "src");
                string bin = Path.Combine(dir, "bin");
                if (!Directory.Exists(src) && !Directory.Exists(bin)) return "";

                string root = GetBackupRoot(dir);
                Directory.CreateDirectory(root);
                EnsureBackupReadme(root);

                string dest = Path.Combine(root, RestorePrefix + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                Directory.CreateDirectory(dest);

                if (Directory.Exists(src)) CopyDirectory(src, Path.Combine(dest, "src"));
                if (Directory.Exists(bin)) CopyDirectory(bin, Path.Combine(dest, "bin"));

                PruneBackups(root, RestorePrefix, KeepRestoreBackups);
                return dest;
            }
            catch (Exception ex)
            {
                if (log != null) log("[警告] 退避に失敗しました: " + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// バックアップ用のファイル名を作る。
        /// 元の名前の末尾に既に「_月.日_時分」があれば取り除き、新しい日時を付け直す。
        /// 例: 給油集計表（2026年度）.xlsm → 給油集計表（2026年度）_01.06_0902.xlsm
        /// </summary>
        public static string MakeBackupFileName(string sourceFileName, DateTime t)
        {
            string baseName = Path.GetFileNameWithoutExtension(sourceFileName);
            string ext = Path.GetExtension(sourceFileName);
            string stripped = StampRegex.Replace(baseName, "");
            if (stripped.Length == 0) stripped = baseName;
            return stripped + "_" + t.ToString("MM'.'dd'_'HHmm", CultureInfo.InvariantCulture) + ext;
        }

        /// <summary>
        /// backup 直下の「ブック名_月.日_時分.拡張子」を、ブックごとに最新 keep 件だけ残して削除する。
        /// 新旧の判定は名前の日付（年がない）ではなく、コピーを作った時刻で行う。
        /// 対象外（README.txt、フォルダ、名前の形式が違うファイル）には触らない。
        /// </summary>
        private static void PruneWorkbookBackups(string root, int keep)
        {
            try
            {
                var groups = new Dictionary<string, List<FileInfo>>(StringComparer.OrdinalIgnoreCase);
                foreach (string f in Directory.GetFiles(root))
                {
                    Match m = BackupNameRegex.Match(Path.GetFileName(f));
                    if (!m.Success || !IsWorkbook(f)) continue;

                    string key = m.Groups["base"].Value + m.Groups["ext"].Value;
                    List<FileInfo> list;
                    if (!groups.TryGetValue(key, out list))
                    {
                        list = new List<FileInfo>();
                        groups[key] = list;
                    }
                    list.Add(new FileInfo(f));
                }

                foreach (var kv in groups)
                {
                    foreach (FileInfo fi in kv.Value
                        .OrderByDescending(x => x.CreationTime)
                        .ThenByDescending(x => x.LastWriteTime)
                        .Skip(keep))
                    {
                        try { fi.Delete(); } catch { }
                    }
                }
            }
            catch { }
        }

        /// <summary>
        /// Save でコミットが作られたとき、bin 内のExcelブック本体を backup 直下へ
        /// 「ブック名_月.日_時分.拡張子」の名前でコピーする。
        /// 戻り値: コピーしたファイルのパス一覧 / 対象ブックなしなら空配列 / 失敗なら null
        /// </summary>
        public static string[] BackupWorkbooks(string dir, DateTime saveTime, Action<string> log)
        {
            try
            {
                string bin = Path.Combine(dir, "bin");
                if (!Directory.Exists(bin)) return new string[0];

                string[] files = Directory.GetFiles(bin).Where(f => IsWorkbook(f)).ToArray();
                if (files.Length == 0) return new string[0];

                string root = GetBackupRoot(dir);
                Directory.CreateDirectory(root);
                EnsureBackupReadme(root);

                var created = new List<string>();
                foreach (string f in files)
                {
                    string dest = Path.Combine(root, MakeBackupFileName(Path.GetFileName(f), saveTime));
                    try
                    {
                        // 同じ分に再Saveした場合は上書き（作り直して、作成時刻も新しくする）
                        if (File.Exists(dest)) File.Delete(dest);
                        File.Copy(f, dest, false);
                        created.Add(dest);
                    }
                    catch (Exception ex)
                    {
                        if (log != null) log("[警告] ブックのコピーに失敗しました: " + Path.GetFileName(f) + " (" + ex.Message + ")");
                    }
                }

                if (created.Count == 0) return null;

                PruneWorkbookBackups(root, KeepSaveBackups);
                return created.ToArray();
            }
            catch (Exception ex)
            {
                if (log != null) log("[警告] ブックのバックアップに失敗しました: " + ex.Message);
                return null;
            }
        }

        private static void CopyDirectory(string from, string to)
        {
            Directory.CreateDirectory(to);
            foreach (string f in Directory.GetFiles(from))
            {
                string name = Path.GetFileName(f);
                if (name.StartsWith("~$")) continue;
                File.Copy(f, Path.Combine(to, name), true);
            }
            foreach (string d in Directory.GetDirectories(from))
            {
                CopyDirectory(d, Path.Combine(to, Path.GetFileName(d)));
            }
        }

        // ---------------------------------------------------------------------
        // .gitignore
        // ---------------------------------------------------------------------
        public static void EnsureDefaultGitignore(string dir)
        {
            string path = Path.Combine(dir, ".gitignore");
            var lines = new List<string>();
            if (File.Exists(path))
            {
                lines.AddRange(File.ReadAllLines(path, Encoding.UTF8).Select(l => l.TrimEnd()));
            }
            foreach (string item in DefaultIgnoreLines)
            {
                if (!lines.Contains(item)) lines.Add(item);
            }
            File.WriteAllText(path, string.Join("\r\n", lines.Where(l => l.Length > 0).ToArray()) + "\r\n", new UTF8Encoding(false));

            string bin = Path.Combine(dir, "bin");
            Directory.CreateDirectory(bin);
            string keep = Path.Combine(bin, ".gitkeep");
            if (!File.Exists(keep)) File.WriteAllText(keep, "", new UTF8Encoding(false));
        }

        public static bool GitignoreCoversBin(string dir)
        {
            string path = Path.Combine(dir, ".gitignore");
            if (!File.Exists(path)) return false;
            var accepted = new[] { "bin", "bin/", "bin/*", "/bin", "/bin/", "/bin/*" };
            return File.ReadAllLines(path, Encoding.UTF8).Any(l => accepted.Contains(l.Trim()));
        }

        public static bool GitignoreCoversBackup(string dir)
        {
            string path = Path.Combine(dir, ".gitignore");
            if (!File.Exists(path)) return false;
            var accepted = new[] { "backup", "backup/", "backup/*", "/backup", "/backup/", "/backup/*" };
            return File.ReadAllLines(path, Encoding.UTF8).Any(l => accepted.Contains(l.Trim()));
        }

        /// <summary>
        /// .gitignore に backup/ が無ければ追記する（他の行は変更しない）。
        /// 追記した場合は true。
        /// </summary>
        public static bool EnsureBackupIgnored(string dir)
        {
            try
            {
                if (GitignoreCoversBackup(dir)) return false;

                string path = Path.Combine(dir, ".gitignore");
                var lines = new List<string>();
                if (File.Exists(path))
                {
                    lines.AddRange(File.ReadAllLines(path, Encoding.UTF8).Select(l => l.TrimEnd()));
                }
                lines.Add("backup/");
                File.WriteAllText(path, string.Join("\r\n", lines.Where(l => l.Length > 0).ToArray()) + "\r\n", new UTF8Encoding(false));
                return true;
            }
            catch
            {
                return false;
            }
        }
    }

    // =========================================================================
    // メインフォーム (ローカル管理特化カラーリング ＋ 実測フォント基準レスポンシブ設計)
    // =========================================================================
    public class MainForm : Form
    {
        private string _targetDir;
        private readonly bool _initialDirAdjusted;
        private readonly string _appDir;
        private readonly string _masterVbacPath;
        private readonly CommandRunner _cmd;

        // カラー定義
        private static readonly Color BgBlue  = Color.FromArgb(230, 242, 255);
        private static readonly Color FgBlue  = Color.FromArgb(0, 70, 160);
        private static readonly Color BgGreen = Color.FromArgb(215, 245, 225);
        private static readonly Color FgGreen = Color.FromArgb(20, 100, 40);
        private static readonly Color BgWhite = Color.White;
        private static readonly Color FgBlack = Color.Black;

        // 状態
        private bool _busy;
        private bool _gitAvailable = true;
        private string _branch;
        private bool _hasRemote;
        private string _remoteUrl;

        // UI
        private Panel pnlTop;
        private Label lblTargetDir;
        private Label lblGitInfo;
        private Label lblMsg;
        private Label lblTag;
        private Label lblHist;
        private Label lblLog;
        private TextBox txtCommitMsg;
        private TextBox txtTagName;
        private Button btnSave;
        private Button btnSaveAndPush;
        private Button btnConnectGitHub;   // GitHubに接続 (初回登録)
        private Button btnChangeRemote;    // GitHub接続先変更
        private Button btnPull;
        private Button btnRestoreLatest;
        private ListBox lstHistory;
        private Button btnRestoreLocal;
        private Button btnRestoreGithub;
        private Button btnAddTag;
        private Button btnRefreshHist;
        private Button btnInitLocalNew;
        private Button btnCloneNew;
        private Button btnInitProject;
        private Button btnToggleReg;
        private Button btnOpenBackup;
        private Button btnChangeDir;
        private Button btnHelp;
        private GroupBox grpSave;
        private GroupBox grpRestore;
        private GroupBox grpSetup;
        private TextBox txtLog;
        private HelpForm _helpForm;
        private Label lblHistNote;      // 履歴一覧の使い方の説明
        private CheckBox chkTagOnly; // タグを付けた履歴だけを表示
        private Label lblHistDetail;    // 選択した履歴で変わったモジュール
        private ToolTip _tip;

        private class HistoryItem
        {
            public string Hash;
            public string Date;
            public string Subject;
            public string Display;
            public string Detail;
            public List<TagEntry> Tags;
            public override string ToString() { return Display; }
        }

        public MainForm(string initialDir)
        {
            bool adjusted;
            _targetDir = ProjectFiles.ResolveProjectRoot(initialDir, out adjusted);
            _initialDirAdjusted = adjusted;

            _appDir = AppDomain.CurrentDomain.BaseDirectory;
            _masterVbacPath = Path.Combine(_appDir, "vbac.wsf");
            _cmd = new CommandRunner(AppendLog);

            InitializeComponents();
            this.Layout += (s, e) => ApplyResponsiveLayout();
            this.Shown += async (s, e) =>
            {
                ApplyResponsiveLayout();
                await InitialLoadAsync();
            };
            this.FormClosing += (s, e) =>
            {
                if (_busy)
                {
                    MessageBox.Show("処理の実行中です。完了するまでお待ちください。", "終了できません",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    e.Cancel = true;
                }
            };
        }

        private Button CreateStyledButton(string text, Color backColor, Color foreColor, bool bold)
        {
            var btn = new Button
            {
                Text = text,
                BackColor = backColor,
                ForeColor = foreColor,
                UseVisualStyleBackColor = false,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Yu Gothic UI", 9.5f, bold ? FontStyle.Bold : FontStyle.Regular),
                AutoEllipsis = false
            };
            btn.FlatAppearance.BorderColor = Color.FromArgb(200, 205, 210);
            btn.FlatAppearance.BorderSize = 1;

            btn.Paint += (s, e) =>
            {
                var b = (Button)s;
                if (!b.Enabled)
                {
                    var rect = new Rectangle(1, 1, b.Width - 2, b.Height - 2);
                    using (var brush = new SolidBrush(b.BackColor))
                    {
                        e.Graphics.FillRectangle(brush, rect);
                    }
                    TextRenderer.DrawText(
                        e.Graphics,
                        b.Text,
                        b.Font,
                        rect,
                        b.ForeColor,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
                }
            };
            return btn;
        }

        private static int MeasureButtonWidth(Control btn, int extraPadding)
        {
            Size sz = TextRenderer.MeasureText(btn.Text, btn.Font);
            return sz.Width + extraPadding;
        }

        // ---------------------------------------------------------------------
        // UI 構築
        // ---------------------------------------------------------------------
        private void InitializeComponents()
        {
            this.AutoScaleMode = AutoScaleMode.None;
            this.Font = new Font("Yu Gothic UI", 9.5f, FontStyle.Regular);

            int fh = this.Font.Height;
            int initW = Math.Max(1000, fh * 56);
            float dpiY;
            using (Graphics gScr = Graphics.FromHwnd(IntPtr.Zero)) { dpiY = gScr.DpiY; }
            int initH = Math.Max(780, fh * 43) - (int)(dpiY / 2.54f * 2.0f);   // 2.0f が「2cm」。この数字で調整できます

            Rectangle workArea = Screen.PrimaryScreen.WorkingArea;
            if (initW > workArea.Width - 20) initW = workArea.Width - 20;
            if (initH > workArea.Height - 20) initH = workArea.Height - 20;

            this.Text = "VBA Git 管理ツール";
            this.ClientSize = new Size(initW, initH);
            this.MinimumSize = new Size(Math.Min(860, initW), Math.Min(720, initH));
            this.StartPosition = FormStartPosition.CenterScreen;

            // 上部ヘッダー
            pnlTop = new Panel { BackColor = Color.FromArgb(240, 244, 248) };
            lblTargetDir = new Label { AutoSize = false, Font = new Font("Yu Gothic UI", 9.5f, FontStyle.Bold), AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft };
            lblGitInfo = new Label { AutoSize = false, ForeColor = Color.FromArgb(40, 80, 140), AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft };

            btnChangeDir = CreateStyledButton("フォルダ変更...", BgWhite, FgBlack, false);
            btnChangeDir.Click += (s, e) => ChangeTargetDirectory();

            btnHelp = CreateStyledButton("ヘルプ / 使い方", BgBlue, FgBlue, false);
            btnHelp.Click += (s, e) => ShowHelpWindow();

            pnlTop.Controls.AddRange(new Control[] { lblTargetDir, lblGitInfo, btnChangeDir, btnHelp });

            _tip = new ToolTip();

            // Group 1: 日常のセーブ・GitHub同期
            grpSave = new GroupBox { Text = "1. 日常のセーブ・GitHub同期" };
            lblMsg = new Label { Text = "コミットメモ:", AutoSize = true };
            txtCommitMsg = new TextBox();
            lblTag = new Label { Text = "タグ(任意):", AutoSize = true };
            txtTagName = new TextBox();

            btnSave = CreateStyledButton("Save (ローカル保存のみ)", BgBlue, FgBlue, true);
            btnSave.Click += async (s, e) => await RunOperationAsync(() => ExecuteSaveAsync(false));

            btnSaveAndPush = CreateStyledButton("Save ＆ GitHub送信 (一括)", BgWhite, FgBlack, false);
            btnSaveAndPush.Click += async (s, e) => await RunOperationAsync(() => ExecuteSaveAsync(true));

            grpSave.Controls.AddRange(new Control[] { lblMsg, txtCommitMsg, lblTag, txtTagName, btnSave, btnSaveAndPush });

            // Group 2: 取得・復元（やり直し）
            grpRestore = new GroupBox { Text = "2. 取得・復元（やり直し） ※Excelを閉じてから実行" };
            lblHist = new Label { Text = "過去の履歴・タグ一覧（選択して復元 or タグ付け）:", AutoSize = true };
            lblHistNote = new Label
            {
                Text = "※行を選択すると変更モジュールが下に表示されます。ダブルクリックで差分をブラウザ表示します。",
                AutoSize = false,
                AutoEllipsis = true,
                Font = new Font("Yu Gothic UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(90, 90, 90),
                TextAlign = ContentAlignment.MiddleLeft
            };
            _tip.SetToolTip(lblHistNote, lblHistNote.Text);
            chkTagOnly = new CheckBox { Text = "タグだけ表示", AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
            chkTagOnly.CheckedChanged += async (s, e) => await RunOperationAsync(() => Task.FromResult(0));
            _tip.SetToolTip(chkTagOnly, "タグを付けた履歴だけを、古いものも含めてすべて表示します。");

            btnRefreshHist = CreateStyledButton("履歴再読込", BgBlue, FgBlue, false);
            btnRefreshHist.Click += async (s, e) => await RunOperationAsync(() => RefreshHistoryListAsync());

            lstHistory = new ListBox { Font = new Font("Consolas", 9.5f), HorizontalScrollbar = true, IntegralHeight = false };
            lstHistory.SelectedIndexChanged += (s, e) => UpdateHistoryDetail();
            lstHistory.DoubleClick += async (s, e) => await RunOperationAsync(() => ExecuteShowDiffAsync());
            lblHistDetail = new Label { AutoSize = false, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Color.FromArgb(70, 70, 70) };

            btnRestoreLocal = CreateStyledButton("選択した履歴へ復元 (ローカル)", BgBlue, FgBlue, true);
            btnRestoreLocal.Click += async (s, e) => await RunOperationAsync(() => ExecuteRestoreSelectedAsync(false));

            btnRestoreLatest = CreateStyledButton("直前のSave状態へ戻す (ローカル)", BgGreen, FgGreen, false);
            btnRestoreLatest.Click += async (s, e) => await RunOperationAsync(() => ExecuteRestoreLatestAsync());

            btnPull = CreateStyledButton("Pull (GitHub最新取得＋Excel反映)", BgWhite, FgBlack, false);
            btnPull.Click += async (s, e) => await RunOperationAsync(() => ExecutePullAsync());

            btnRestoreGithub = CreateStyledButton("選択した履歴へ復元 (GitHub取得後)", BgWhite, FgBlack, false);
            btnRestoreGithub.Click += async (s, e) => await RunOperationAsync(() => ExecuteRestoreSelectedAsync(true));

            btnAddTag = CreateStyledButton("選択履歴にタグ付与", BgWhite, FgBlack, false);
            btnAddTag.Click += async (s, e) => await RunOperationAsync(() => ExecuteTagSelectedAsync());

            grpRestore.Controls.AddRange(new Control[] { lblHist, lblHistNote, chkTagOnly, btnRefreshHist, lstHistory, lblHistDetail, btnRestoreLocal, btnRestoreLatest, btnPull, btnRestoreGithub, btnAddTag });

            // Group 3: 新規構築・初期設定・メンテナンス
            grpSetup = new GroupBox { Text = "3. 新規構築・初期設定・メンテナンス" };

            btnInitLocalNew = CreateStyledButton("新規作成 (ローカル専用)", BgWhite, FgBlack, false);
            btnInitLocalNew.Click += async (s, e) => await RunOperationAsync(() => ExecuteInitLocalNewAsync());

            btnCloneNew = CreateStyledButton("新規クローン (GitHubから)", BgWhite, FgBlack, false);
            btnCloneNew.Click += async (s, e) => await RunOperationAsync(() => ExecuteCloneNewAsync());

            btnConnectGitHub = CreateStyledButton("GitHubに接続 (初回登録)", BgWhite, FgBlack, false);
            btnConnectGitHub.Click += async (s, e) => await RunOperationAsync(() => ExecuteConnectGitHubAsync());

            btnInitProject = CreateStyledButton("監視除外設定 (.gitignore)", BgWhite, FgBlack, false);
            btnInitProject.Click += async (s, e) => await RunOperationAsync(() => OpenGitignoreDialogAsync());

            btnChangeRemote = CreateStyledButton("GitHub接続先変更", BgWhite, FgBlack, false);
            btnChangeRemote.Click += async (s, e) => await RunOperationAsync(() => ExecuteChangeRemoteAsync());

            // 実行ログの行から、このグループへ移動（VBAコードの保存先 src と取り違えないよう、題名で区別する）
            btnOpenBackup = CreateStyledButton("Excelブックのバックアップを開く", BgBlue, FgBlue, false);
            btnOpenBackup.Click += (s, e) => OpenBackupFolder();

            _tip.SetToolTip(btnConnectGitHub, "手元で作った履歴を、GitHubへ初めて送信します。\nGitHub側は、README・.gitignore・ライセンスを追加しない「空のリポジトリ」で作ってください。");
            _tip.SetToolTip(btnChangeRemote, "GitHubの接続先（URL）を、別のリポジトリへ変更します。\n（リポジトリ名を変えたとき、別のアカウントや組織へ移したときなど）");
            _tip.SetToolTip(btnInitProject, "Gitの管理から外すファイルの設定（.gitignore）を、あとから追加・変更します。");
            _tip.SetToolTip(btnOpenBackup, "Saveのたびに作られる、Excelブック本体のコピー（backupフォルダ）を開きます。\nVBAコードの保存先（srcフォルダ）ではありません。");

            grpSetup.Controls.AddRange(new Control[] { btnInitLocalNew, btnConnectGitHub, btnCloneNew, btnInitProject, btnChangeRemote, btnOpenBackup });

            // 4. 実行ログ
            lblLog = new Label { Text = "実行ログ:", AutoSize = true };

            btnToggleReg = CreateStyledButton("右クリックメニュー登録済み (解除する)", BgWhite, FgBlack, false);
            btnToggleReg.Click += (s, e) => ToggleContextMenuRegistration();

            txtLog = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(30, 30, 30),
                ForeColor = Color.FromArgb(220, 235, 220),
                Font = new Font("Consolas", 9.5f)
            };

            this.Controls.AddRange(new Control[] { pnlTop, grpSave, grpRestore, grpSetup, lblLog, btnToggleReg, txtLog });
            EnsureWidthForButtonLabels();
            ApplyResponsiveLayout();
        }

        /// <summary>
        /// 起動時にボタンの文字が切れないよう、必要な幅を計算して、画面の幅と最小幅に反映する。
        /// （グループ1は2列、グループ3は3列。いちばん長い文字に合わせる）
        /// </summary>
        private void EnsureWidthForButtonLabels()
        {
            int gap = 10, pad = 12, innerPad = 14;
            int w1 = Math.Max(MeasureButtonWidth(btnSave, 28), MeasureButtonWidth(btnSaveAndPush, 28));
            int w3 = new[] { btnInitLocalNew, btnConnectGitHub, btnCloneNew, btnInitProject, btnChangeRemote, btnOpenBackup }
                .Max(b => MeasureButtonWidth(b, 28));
            int need1 = w1 * 2 + gap + innerPad * 2 + pad * 2;
            int need3 = w3 * 3 + gap * 2 + innerPad * 2 + pad * 2;
            int needW = Math.Max(need1, need3);

            Rectangle workArea = Screen.PrimaryScreen.WorkingArea;
            needW = Math.Min(needW, workArea.Width - 20);
            if (this.ClientSize.Width < needW) this.ClientSize = new Size(needW, this.ClientSize.Height);

            int frameW = this.Width - this.ClientSize.Width;
            if (this.MinimumSize.Width < needW + frameW)
            {
                this.MinimumSize = new Size(needW + frameW, this.MinimumSize.Height);
            }
        }

        private void ApplyResponsiveLayout()
        {
            if (pnlTop == null || this.ClientSize.Width < 200 || this.ClientSize.Height < 200) return;

            int cw = this.ClientSize.Width;
            int ch = this.ClientSize.Height;

            int fh = this.Font.Height;
            int btnH = fh + 16;
            int smallBtnH = fh + 10;
            int pad = 12;
            int innerPad = 14;
            int gap = 10;

            // 1. 上部ヘッダー
            int topH = fh * 2 + 24;
            pnlTop.Bounds = new Rectangle(0, 0, cw, topH);

            int helpW = MeasureButtonWidth(btnHelp, 28);
            int chgW = MeasureButtonWidth(btnChangeDir, 28);
            int topBtnY = (topH - btnH) / 2;

            btnHelp.Bounds = new Rectangle(cw - pad - helpW, topBtnY, helpW, btnH);
            btnChangeDir.Bounds = new Rectangle(btnHelp.Left - 8 - chgW, topBtnY, chgW, btnH);

            int infoW = Math.Max(100, btnChangeDir.Left - pad - 12);
            lblTargetDir.Bounds = new Rectangle(pad, 8, infoW, fh + 4);
            lblGitInfo.Bounds = new Rectangle(pad, 12 + fh, infoW, fh + 4);

            int grpW = cw - pad * 2;
            int innerW = grpW - innerPad * 2;

            // 2. Group 1 (Save)
            int grp1Y = topH + 8;
            int grpTopMargin = fh + 8;
            int txtH = txtCommitMsg.PreferredHeight;

            int lblMsgW = TextRenderer.MeasureText(lblMsg.Text, lblMsg.Font).Width;
            int lblTagW = TextRenderer.MeasureText(lblTag.Text, lblTag.Font).Width;

            lblMsg.Location = new Point(innerPad, grpTopMargin + (txtH - fh) / 2);
            int tagW = Math.Max(130, innerW / 6);
            txtTagName.Bounds = new Rectangle(grpW - innerPad - tagW, grpTopMargin, tagW, txtH);
            lblTag.Location = new Point(txtTagName.Left - lblTagW - 6, grpTopMargin + (txtH - fh) / 2);

            int msgLeft = innerPad + lblMsgW + 6;
            int msgW = Math.Max(100, lblTag.Left - 16 - msgLeft);
            txtCommitMsg.Bounds = new Rectangle(msgLeft, grpTopMargin, msgW, txtH);

            int saveBtnY = grpTopMargin + txtH + 10;
            int saveW1 = (innerW - gap) / 2;
            int saveW2 = innerW - gap - saveW1;

            btnSave.Bounds = new Rectangle(innerPad, saveBtnY, saveW1, btnH);
            btnSaveAndPush.Bounds = new Rectangle(btnSave.Right + gap, saveBtnY, saveW2, btnH);

            int grp1H = saveBtnY + btnH + 12;
            grpSave.Bounds = new Rectangle(pad, grp1Y, grpW, grp1H);

            // 3. Group 3 (Setup) の高さを確定
            int setupBtnY = fh + 8;
            int setupRowGap = 8;
            int grp3H = setupBtnY + btnH * 2 + setupRowGap + 12;   // 2段

            // 4. 残り高さを Group 2 (Restore) と Log に配分
            int logHeaderH = smallBtnH + 6;
            int usedFixedH = grp1Y + grp1H + 8 + grp3H + 8 + logHeaderH + pad;
            int availFlexH = Math.Max(220, ch - usedFixedH);
            int grp2H = Math.Max(fh * 12, (int)(availFlexH * 0.62));

            int grp2Y = grpSave.Bottom + 8;
            grpRestore.Bounds = new Rectangle(pad, grp2Y, grpW, grp2H);

            // Group 2 内部
            int rHeaderY = fh + 6;
            int refW = MeasureButtonWidth(btnRefreshHist, 24);
            int noteFh = lblHistNote.Font.Height;
            int hdrH = Math.Max(smallBtnH, noteFh * 2 + 2);   // 説明文は2行まで
            btnRefreshHist.Bounds = new Rectangle(grpW - innerPad - refW, rHeaderY + (hdrH - smallBtnH) / 2, refW, smallBtnH);
            lblHist.Location = new Point(innerPad, rHeaderY + (hdrH - fh) / 2);

            // 一覧の見出しの右側の空きに、使い方の説明を置く（幅が足りなければ2行に折り返す）
            int lblHistW = TextRenderer.MeasureText(lblHist.Text, lblHist.Font).Width;
            int noteX = innerPad + lblHistW + 14;
            int chkW = TextRenderer.MeasureText(chkTagOnly.Text, chkTagOnly.Font).Width + 30;
            int chkH = fh + 6;
            chkTagOnly.Bounds = new Rectangle(btnRefreshHist.Left - 10 - chkW, rHeaderY + (hdrH - chkH) / 2, chkW, chkH);
            int noteW = chkTagOnly.Left - 12 - noteX;
            lblHistNote.Visible = noteW >= 120;
            lblHistNote.Bounds = new Rectangle(noteX, rHeaderY, Math.Max(noteW, 0), hdrH);

            int rBotRowY = grp2H - 12 - btnH;
            int rMidRowY = rBotRowY - 8 - btnH;

            // 中段：2等分 (ローカル復元)
            int w2_1 = (innerW - gap) / 2;
            int w2_2 = innerW - gap - w2_1;
            btnRestoreLocal.Bounds = new Rectangle(innerPad, rMidRowY, w2_1, btnH);
            btnRestoreLatest.Bounds = new Rectangle(btnRestoreLocal.Right + gap, rMidRowY, w2_2, btnH);

            // 下段：3ボタン
            int subAvailW = innerW - gap * 2;
            int ws1 = (int)(subAvailW * 0.37);
            int ws2 = (int)(subAvailW * 0.37);
            int ws3 = subAvailW - ws1 - ws2;
            btnPull.Bounds = new Rectangle(innerPad, rBotRowY, ws1, btnH);
            btnRestoreGithub.Bounds = new Rectangle(btnPull.Right + gap, rBotRowY, ws2, btnH);
            btnAddTag.Bounds = new Rectangle(btnRestoreGithub.Right + gap, rBotRowY, ws3, btnH);

            // 履歴リストボックス
            int detailH = fh + 6;
            int lstTop = rHeaderY + hdrH + 6;
            int lstH = Math.Max(40, rMidRowY - 8 - lstTop - detailH);
            lstHistory.Bounds = new Rectangle(innerPad, lstTop, innerW, lstH);
            lblHistDetail.Bounds = new Rectangle(innerPad, lstHistory.Bottom + 2, innerW, detailH);

            // 5. Group 3 (Setup)
            int grp3Y = grpRestore.Bottom + 8;
            grpSetup.Bounds = new Rectangle(pad, grp3Y, grpW, grp3H);

            // 6ボタンを、2段×3列の同じ幅で並べる
            int c3w1 = (innerW - gap * 2) / 3;
            int c3w2 = (innerW - gap * 2) / 3;
            int c3w3 = innerW - gap * 2 - c3w1 - c3w2;
            int row2Y = setupBtnY + btnH + setupRowGap;
            btnInitLocalNew.Bounds = new Rectangle(innerPad, setupBtnY, c3w1, btnH);
            btnConnectGitHub.Bounds = new Rectangle(btnInitLocalNew.Right + gap, setupBtnY, c3w2, btnH);
            btnCloneNew.Bounds = new Rectangle(btnConnectGitHub.Right + gap, setupBtnY, c3w3, btnH);
            btnInitProject.Bounds = new Rectangle(innerPad, row2Y, c3w1, btnH);
            btnChangeRemote.Bounds = new Rectangle(btnInitProject.Right + gap, row2Y, c3w2, btnH);
            btnOpenBackup.Bounds = new Rectangle(btnChangeRemote.Right + gap, row2Y, c3w3, btnH);

            // 6. 実行ログエリア
            int logHeaderY = grpSetup.Bottom + 8;
            int regW = MeasureButtonWidth(btnToggleReg, 28);
            btnToggleReg.Bounds = new Rectangle(cw - pad - regW, logHeaderY, regW, smallBtnH);
            lblLog.Location = new Point(pad + 2, logHeaderY + (smallBtnH - fh) / 2);

            int txtLogTop = btnToggleReg.Bottom + 6;
            int txtLogH = Math.Max(60, ch - pad - txtLogTop);
            txtLog.Bounds = new Rectangle(pad, txtLogTop, grpW, txtLogH);
        }

        private void ShowHelpWindow()
        {
            if (_helpForm == null || _helpForm.IsDisposed)
            {
                _helpForm = new HelpForm();
                _helpForm.Show(this);
            }
            else
            {
                _helpForm.BringToFront();
            }
        }

        // ---------------------------------------------------------------------
        // 実行制御（排他・例外処理）
        // ---------------------------------------------------------------------
        private async Task RunOperationAsync(Func<Task> body)
        {
            if (_busy) return;
            SetBusy(true);

            Exception error = null;
            try
            {
                await body();
            }
            catch (Exception ex)
            {
                error = ex;
            }

            try
            {
                await LoadDirectoryContextAsync();
            }
            catch (Exception ex2)
            {
                AppendLog("[例外] 状態の再読込に失敗: " + ex2.Message);
            }

            SetBusy(false);

            if (error != null)
            {
                AppendLog("[例外] " + error.Message);
                MessageBox.Show("処理中にエラーが発生しました:\n" + error.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void SetBusy(bool busy)
        {
            _busy = busy;
            bool enabled = !busy;
            grpSave.Enabled = enabled;
            grpRestore.Enabled = enabled;
            grpSetup.Enabled = enabled;
            btnChangeDir.Enabled = enabled;
            btnToggleReg.Enabled = enabled;
            this.UseWaitCursor = busy;
        }

        private async Task InitialLoadAsync()
        {
            SetBusy(true);
            try
            {
                if (_initialDirAdjusted)
                {
                    AppendLog("[案内] binフォルダから起動されたため、1階層上の親フォルダへ自動補正しました: " + _targetDir);
                }

                var r = await _cmd.RunAsync("git", "--version", _appDir, true);
                _gitAvailable = r.Success;
                if (!_gitAvailable)
                {
                    MessageBox.Show("git が見つかりません。\nGit for Windows をインストールし、PATH が通っていることを確認してください。",
                        "git 未検出", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    AppendLog("[エラー] git を実行できません。 " + r.Error.Trim());
                }
                await LoadDirectoryContextAsync();
            }
            catch (Exception ex)
            {
                AppendLog("[例外] 初期化に失敗: " + ex.Message);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private async Task LoadDirectoryContextAsync()
        {
            bool adjusted;
            string resolved = ProjectFiles.ResolveProjectRoot(_targetDir, out adjusted);
            if (adjusted)
            {
                _targetDir = resolved;
                AppendLog("[案内] 親フォルダ（開発用フォルダ）を検出したため、対象フォルダを自動補正しました: " + _targetDir);
            }

            // 既存の src フォルダがあれば自動的に隠し属性を付与して保護する
            ProjectFiles.SetSrcHidden(_targetDir, true);

            lblTargetDir.Text = "対象フォルダ: " + _targetDir;
            UpdateRegButtonText();

            if (!_gitAvailable)
            {
                lblGitInfo.Text = "状態: git が見つかりません";
                SetProjectButtonsEnabled(false, false, false);
                btnInitLocalNew.Enabled = false;
                btnCloneNew.Enabled = false;
                lstHistory.Items.Clear();
                return;
            }

            if (!File.Exists(_masterVbacPath))
            {
                AppendLog("[警告] アプリと同じフォルダに vbac.wsf が見つかりません: " + _masterVbacPath);
            }

            string dotGit = Path.Combine(_targetDir, ".git");
            bool isGitRepo = Directory.Exists(dotGit) || File.Exists(dotGit);
            if (!isGitRepo)
            {
                lblGitInfo.Text = "状態: Git未初期化フォルダ（親フォルダとして「新規作成」「クローン」が可能です）";
                _branch = null;
                _hasRemote = false;
                _remoteUrl = null;
                SetProjectButtonsEnabled(false, false, false);
                lstHistory.Items.Clear();
                return;
            }

            var br = await _cmd.GitAsync(_targetDir, true, "symbolic-ref", "--short", "-q", "HEAD");
            _branch = br.Success ? br.Output.Trim() : null;
            if (string.IsNullOrEmpty(_branch)) _branch = null;

            var rm = await _cmd.GitAsync(_targetDir, true, "remote", "get-url", "origin");
            string remoteUrl = rm.Success ? rm.Output.Trim() : "";
            _hasRemote = !string.IsNullOrEmpty(remoteUrl);
            _remoteUrl = remoteUrl;

            string branchText = _branch ?? "(detached HEAD)";
            string remoteText = _hasRemote ? remoteUrl : "(リモート未設定・ローカル専用)";
            lblGitInfo.Text = string.Format("ブランチ: {0}   |   接続先(origin): {1}", branchText, remoteText);

            bool canSync = _hasRemote && _branch != null;
            SetProjectButtonsEnabled(true, canSync, _hasRemote);

            if (_branch == null)
            {
                AppendLog("[警告] ブランチ上にいません (detached HEAD)。GitHub送信/取得は無効化しています。");
            }

            await RefreshHistoryListAsync();
        }

        private void SetProjectButtonsEnabled(bool isGitRepo, bool canSync, bool hasRemote)
        {
            btnInitLocalNew.Enabled = !isGitRepo;
            btnCloneNew.Enabled = !isGitRepo;

            btnSave.Enabled = isGitRepo;
            btnRestoreLatest.Enabled = isGitRepo;
            btnRestoreLocal.Enabled = isGitRepo;
            btnAddTag.Enabled = isGitRepo;
            chkTagOnly.Enabled = isGitRepo;
            btnRefreshHist.Enabled = isGitRepo;
            btnInitProject.Enabled = isGitRepo;
            btnOpenBackup.Enabled = isGitRepo;

            btnSaveAndPush.Enabled = isGitRepo && canSync;
            btnConnectGitHub.Enabled = isGitRepo && !hasRemote;   // GitHub未接続のときだけ
            btnChangeRemote.Enabled = isGitRepo && hasRemote;     // GitHub接続済みのときだけ
            btnPull.Enabled = isGitRepo && canSync;
            btnRestoreGithub.Enabled = isGitRepo && hasRemote;

            this.Invalidate(true);
        }

        private void ChangeTargetDirectory()
        {
            if (_busy) return;
            using (var dlg = new FolderBrowserDialog { Description = "操作対象のフォルダを選択してください", SelectedPath = _targetDir })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    bool adjusted;
                    _targetDir = ProjectFiles.ResolveProjectRoot(dlg.SelectedPath, out adjusted);
                    txtLog.Clear();
                    if (adjusted)
                    {
                        AppendLog("[案内] binフォルダが選択されたため、1階層上の親フォルダへ自動補正しました: " + _targetDir);
                    }
                    var ignored = RunOperationAsync(() => Task.FromResult(0));
                }
            }
        }

        private void OpenBackupFolder()
        {
            string path = ProjectFiles.GetBackupRoot(_targetDir);
            if (!Directory.Exists(path))
            {
                MessageBox.Show("まだバックアップがありません。\nSave を実行すると、Excelブックのコピーがここに作られます。\n\n保存先: " + path,
                    "バックアップなし", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                Process.Start(new ProcessStartInfo { FileName = path, UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show("フォルダを開けませんでした:\n" + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ---------------------------------------------------------------------
        // 差分表示（ダブルクリック → 一時HTML生成 → 既定のブラウザで開く）
        // ---------------------------------------------------------------------
        private async Task ExecuteShowDiffAsync()
        {
            string dir = _targetDir;
            var item = GetSelectedHistory();
            if (item == null) return;

            byte[] rawBytes = await _cmd.GitBytesAsync(dir,
                "show", "--format=", "--unified=3", "--no-renames", item.Hash, "--", "src");

            if (rawBytes == null)
            {
                AppendLog("[エラー] 差分の取得に失敗しました。");
                return;
            }

            if (rawBytes.Length == 0)
            {
                AppendLog("[案内] 履歴 [" + item.Hash + "] にはVBAコード(src)の変更がありません。");
                MessageBox.Show(
                    "この履歴にはVBAコード（src）の変更がないため、差分は表示されません。\n（.gitignore など設定ファイルの変更のみです）",
                    "VBAコードの変更なし", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string projectName = Path.GetFileName(dir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
            string tagsText = (item.Tags != null && item.Tags.Count > 0)
                ? string.Join(" / ", item.Tags.Select(t => t.Label).ToArray())
                : "";

            string htmlPath = await Task.Run(() =>
                DiffHtmlBuilder.BuildAndSave(projectName, item.Hash, item.Date, item.Subject, tagsText, rawBytes));

            if (string.IsNullOrEmpty(htmlPath))
            {
                AppendLog("[案内] 表示できる差分がありませんでした。");
                return;
            }

            try
            {
                Process.Start(new ProcessStartInfo { FileName = htmlPath, UseShellExecute = true });
                AppendLog("・差分をブラウザで開きました: [" + item.Hash + "] " + item.Subject);
            }
            catch (Exception ex)
            {
                AppendLog("[エラー] ブラウザを起動できませんでした: " + ex.Message);
                MessageBox.Show("ブラウザを起動できませんでした:\n" + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ---------------------------------------------------------------------
        // 安全装置 / vbac (実行前後に src の隠し属性を自動制御)
        // ---------------------------------------------------------------------
        private bool IsExcelOpenInBin(string dir)
        {
            string binDir = Path.Combine(dir, "bin");
            if (!Directory.Exists(binDir)) return false;

            var lockFiles = Directory.GetFiles(binDir, "~$*");
            if (lockFiles.Length > 0)
            {
                string fileNames = string.Join("\n", lockFiles.Select(f => Path.GetFileName(f)).ToArray());
                MessageBox.Show(
                    "binフォルダ内のExcelブックが開かれています！\n\n検出された一時ファイル:\n" + fileNames + "\n\nExcelを完全に閉じてから再実行してください。",
                    "Excel使用中警告（安全装置）",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return true;
            }
            return false;
        }

        private async Task<bool> RunVbacAsync(string dir, string mode)
        {
            if (!File.Exists(_masterVbacPath))
            {
                MessageBox.Show("アプリフォルダ内に vbac.wsf が存在しません。\n配置先: " + _masterVbacPath, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }

            string binDir = Path.Combine(dir, "bin");
            if (!Directory.Exists(binDir)) Directory.CreateDirectory(binDir);

            // vbac.wsf が src フォルダへアクセスできるよう一時的に隠し属性を解除
            ProjectFiles.SetSrcHidden(dir, false);

            string tempVbac = Path.Combine(dir, "vbac.wsf");
            bool copiedTemp = false;
            try
            {
                if (!File.Exists(tempVbac))
                {
                    File.Copy(_masterVbacPath, tempVbac, true);
                    copiedTemp = true;
                }

                AppendLog(string.Format("> cscript //nologo vbac.wsf {0}", mode));
                var res = await _cmd.RunAsync("cscript", "//nologo vbac.wsf " + mode, dir, false);
                return res.ExitCode == 0;
            }
            finally
            {
                if (copiedTemp && File.Exists(tempVbac))
                {
                    try { File.Delete(tempVbac); } catch { }
                }
                // 処理完了後、ユーザーが誤って触らないよう src フォルダを再び隠しフォルダにする
                ProjectFiles.SetSrcHidden(dir, true);
            }
        }

        /// <summary>復元・Pull の直前に src と bin を backup\restore_日時 へ退避する。続行してよければ true。</summary>
        private async Task<bool> BackupBeforeOverwriteAsync(string dir)
        {
            string path = await Task.Run(() => ProjectFiles.BackupWorkingState(dir, AppendLog));
            if (path == null)
            {
                return MessageBox.Show("現在の状態の退避に失敗しました。\n退避なしで続行すると、未保存の編集内容を失う可能性があります。\n続行しますか？",
                    "退避失敗", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes;
            }
            if (path.Length > 0) AppendLog("・安全のため現在の状態を退避しました: " + path);
            return true;
        }

        /// <summary>Save でコミットが作られた直後に、bin内のExcelブック本体を backup 直下へ「ブック名_月.日_時分」でコピーする。</summary>
        private async Task BackupWorkbooksAfterCommitAsync(string dir, DateTime saveTime)
        {
            string[] created = await Task.Run(() => ProjectFiles.BackupWorkbooks(dir, saveTime, AppendLog));
            if (created == null)
            {
                AppendLog("[警告] ブックのバックアップに失敗しました（Save 自体は成功しています）。");
                return;
            }
            if (created.Length == 0) return;

            AppendLog("・ブック本体を backup フォルダへバックアップしました:");
            foreach (string p in created)
            {
                AppendLog("    " + Path.GetFileName(p));
            }

            long size = await Task.Run(() => ProjectFiles.GetDirectorySize(ProjectFiles.GetBackupRoot(dir)));
            if (size > ProjectFiles.BackupWarnBytes)
            {
                AppendLog(string.Format("[警告] backup フォルダの合計が約 {0} MB になりました。ブックのサイズが大きいため、容量を多く使っています。",
                    size / 1024 / 1024));
                AppendLog("  不要な古いファイルは「Excelブックのバックアップを開く」から手動で削除してください。");
            }
        }

        private const int MaxTagLength = 100;

        /// <summary>
        /// タグの内部名（Gitのタグ名）を作る。日本語の文はタグの説明として保存し、名前は安全な半角文字（tag_日時）にする。
        /// </summary>
        private async Task<string> NewTagNameAsync(string dir)
        {
            string baseName = "tag_" + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture);
            string name = baseName;
            for (int i = 2; i < 100; i++)
            {
                var r = await _cmd.GitAsync(dir, true, "show-ref", "--verify", "-q", "refs/tags/" + name);
                if (!r.Success) return name;   // 存在しない = 使える
                name = baseName + "_" + i;
            }
            return name;
        }

        /// <summary>指定の履歴にタグを付ける（内部では注釈付きタグ）。</summary>
        private async Task<bool> CreateTagAsync(string dir, string rev, string text)
        {
            string name = await NewTagNameAsync(dir);
            var res = await _cmd.GitAsync(dir, false, "tag", "-a", name, rev, "-m", text);
            return res.Success;
        }

        private async Task<bool> HasStagedChangesAsync(string dir)
        {
            var r = await _cmd.GitAsync(dir, true, "diff", "--cached", "--quiet");
            return r.ExitCode != 0;
        }

        // ---------------------------------------------------------------------
        // 記録者（user.name / user.email）の初回登録
        // ---------------------------------------------------------------------
        /// <summary>
        /// コミット・タグを作る直前に呼ぶ。未設定なら登録ダイアログを出す。
        /// 設定済み、または登録できたら true。キャンセル・失敗なら false。
        /// </summary>
        private async Task<bool> EnsureGitIdentityAsync(string dir)
        {
            var n = await _cmd.GitAsync(dir, true, "config", "user.name");
            var m = await _cmd.GitAsync(dir, true, "config", "user.email");
            bool hasName = n.Success && !string.IsNullOrWhiteSpace(n.Output);
            bool hasMail = m.Success && !string.IsNullOrWhiteSpace(m.Output);
            if (hasName && hasMail) return true;

            string[] input = PromptGitIdentity(hasName ? n.Output.Trim() : "", hasMail ? m.Output.Trim() : "");
            if (input == null) return false;

            // このPC共通の設定として保存（次回以降は聞かれない）。書けなければこのプロジェクトだけに保存。
            var r1 = await _cmd.GitAsync(dir, true, "config", "--global", "user.name", input[0]);
            var r2 = await _cmd.GitAsync(dir, true, "config", "--global", "user.email", input[1]);
            if (!r1.Success || !r2.Success)
            {
                r1 = await _cmd.GitAsync(dir, true, "config", "--local", "user.name", input[0]);
                r2 = await _cmd.GitAsync(dir, true, "config", "--local", "user.email", input[1]);
            }

            if (!r1.Success || !r2.Success)
            {
                AppendLog("[エラー] 記録者の登録に失敗しました。");
                return false;
            }

            AppendLog("・記録者を登録しました: " + input[0] + " <" + input[1] + ">");
            return true;
        }

        private string[] PromptGitIdentity(string defName, string defMail)
        {
            using (Form f = new Form())
            {
                f.AutoScaleMode = AutoScaleMode.None;
                f.Font = this.Font;
                int fh = this.Font.Height;
                int W = Math.Max(600, fh * 34);
                int labelMax = W - 32;

                f.Text = "記録者の登録（初回のみ）";
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.MaximizeBox = false;
                f.MinimizeBox = false;
                f.StartPosition = FormStartPosition.CenterParent;

                var tlp = new TableLayoutPanel
                {
                    Dock = DockStyle.Top,
                    AutoSize = true,
                    ColumnCount = 1,
                    Padding = new Padding(14),
                    Width = W
                };
                tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

                var lblInfo = new Label
                {
                    Text = "履歴には「誰が記録したか」が名前として残ります。\n最初に1度だけ登録してください（このPCの設定として保存され、次回からは聞かれません）。\n\n" +
                           "登録した名前は、履歴を GitHub へ送信した場合、GitHub上でも見える情報になります。",
                    AutoSize = true,
                    MaximumSize = new Size(labelMax, 0),
                    Margin = new Padding(0, 0, 0, 12)
                };

                var lblName = new Label { Text = "記録者名（必須）:", AutoSize = true, Margin = new Padding(0, 0, 0, 2) };
                var txtName = new TextBox { Text = defName, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 10) };

                var lblMail = new Label { Text = "メールアドレス（任意）:", AutoSize = true, Margin = new Padding(0, 0, 0, 2) };
                var txtMail = new TextBox { Text = defMail, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 0, 6) };

                var lblNote = new Label
                {
                    Text = "※空欄のままにすると、仮のアドレス（noreply@local）が記録されます。\n" +
                           " GitHubで自分の履歴として表示させたい場合は、GitHubに登録している実際のメールアドレスを入力してください。",
                    AutoSize = true,
                    MaximumSize = new Size(labelMax, 0),
                    ForeColor = Color.FromArgb(90, 90, 90),
                    Margin = new Padding(0, 0, 0, 12)
                };

                var pnlBtns = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Margin = new Padding(0) };
                var cancel = new Button { Text = "キャンセル", AutoSize = true, Padding = new Padding(10, 3, 10, 3), DialogResult = DialogResult.Cancel };
                var ok = new Button
                {
                    Text = "登録して続ける",
                    AutoSize = true,
                    Padding = new Padding(14, 3, 14, 3),
                    BackColor = BgBlue,
                    ForeColor = FgBlue,
                    Margin = new Padding(0, 0, 8, 0)
                };
                ok.Click += (s, e) =>
                {
                    string nm = txtName.Text.Trim();
                    string ml = txtMail.Text.Trim();

                    if (nm.Length == 0)
                    {
                        MessageBox.Show("記録者名を入力してください。", "入力エラー", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        txtName.Focus();
                        return;
                    }
                    if (nm.IndexOfAny(new[] { '<', '>', '\r', '\n' }) >= 0)
                    {
                        MessageBox.Show("記録者名に使用できない文字（< > や改行）が含まれています。", "入力エラー", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        txtName.Focus();
                        return;
                    }
                    if (ml.Length > 0 && (ml.IndexOf('@') < 1 || ml.Any(c => char.IsWhiteSpace(c) || c == '<' || c == '>')))
                    {
                        MessageBox.Show("メールアドレスの形式が正しくありません。\n（空欄にすると仮のアドレスが使われます）", "入力エラー", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        txtMail.Focus();
                        return;
                    }
                    f.DialogResult = DialogResult.OK;
                };
                pnlBtns.Controls.Add(cancel);
                pnlBtns.Controls.Add(ok);

                tlp.Controls.Add(lblInfo, 0, 0);
                tlp.Controls.Add(lblName, 0, 1);
                tlp.Controls.Add(txtName, 0, 2);
                tlp.Controls.Add(lblMail, 0, 3);
                tlp.Controls.Add(txtMail, 0, 4);
                tlp.Controls.Add(lblNote, 0, 5);
                tlp.Controls.Add(pnlBtns, 0, 6);

                f.Controls.Add(tlp);
                f.ClientSize = new Size(W, 200);
                int h = tlp.GetPreferredSize(new Size(W, 0)).Height;
                f.ClientSize = new Size(W, Math.Max(h, 200));
                f.AcceptButton = ok;
                f.CancelButton = cancel;

                if (f.ShowDialog(this) != DialogResult.OK) return null;

                string finalName = txtName.Text.Trim();
                string finalMail = txtMail.Text.Trim();
                if (finalMail.Length == 0) finalMail = "noreply@local";
                return new[] { finalName, finalMail };
            }
        }

        // ---------------------------------------------------------------------
        // 日常操作
        // ---------------------------------------------------------------------
        private bool ConfirmGitignoreBeforeSave(string dir)
        {
            if (ProjectFiles.GitignoreCoversBin(dir)) return true;

            var r = MessageBox.Show(
                ".gitignore に bin/ の除外設定が見つかりません。\nこのまま Save すると、binフォルダ内のExcelブック(.xlsm等)がそのままGitに登録される可能性があります。\n\n" +
                "[はい] 標準の除外設定（bin/* , ~$* , backup/ ）を自動追加して続行\n" +
                "[いいえ] 除外設定なしで続行\n" +
                "[キャンセル] Saveを中止",
                "除外設定の確認", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Warning);

            if (r == DialogResult.Cancel) return false;
            if (r == DialogResult.Yes)
            {
                ProjectFiles.EnsureDefaultGitignore(dir);
                AppendLog("・.gitignore に標準の除外設定を追加しました。");
                AppendLog("  ※すでにbin内のファイルをGit登録済みの場合は「監視除外設定」で監視解除してください。");
            }
            return true;
        }

        private async Task ExecuteSaveAsync(bool alsoPush)
        {
            string dir = _targetDir;

            if (!ConfirmGitignoreBeforeSave(dir)) return;

            // バックアップフォルダ(backup/)が Git に取り込まれないよう、必ず除外しておく
            if (ProjectFiles.EnsureBackupIgnored(dir))
            {
                AppendLog("・.gitignore に backup/ を追加しました（ブックのバックアップを履歴に入れないため）。");
            }

            string tagText = Validation.SanitizeMessage(txtTagName.Text);
            if (tagText.Length > MaxTagLength)
            {
                MessageBox.Show("タグの文が長すぎます（" + MaxTagLength + "文字以内）。\n短くまとめてから、もう一度 Save してください。",
                    "タグの入力エラー", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtTagName.Focus();
                return;
            }

            if (alsoPush && (!_hasRemote || _branch == null))
            {
                AppendLog("[エラー] リモート未設定、またはブランチ上にいないため GitHub へ送信できません。");
                return;
            }

            // Excelに保存していない変更があれば、先に保存するか確認する
            if (!PrepareExcelBeforeSave(dir)) return;

            AppendLog("========== Save 処理開始 ==========");
            if (!await RunVbacAsync(dir, "decombine"))
            {
                AppendLog("[エラー] vbac.wsf decombine に失敗しました。");
                return;
            }

            var addRes = await _cmd.GitAsync(dir, false, "add", "-A");
            if (!addRes.Success)
            {
                AppendLog("[エラー] git add に失敗しました。");
                return;
            }

            // コミットメモ: 入力があれば「メモ (日時)」、空欄なら「作業セーブ (日時)」
            string userMemo = Validation.SanitizeMessage(txtCommitMsg.Text);
            DateTime saveTime = DateTime.Now;   // コミットメモとバックアップ名で同じ日時を使う
            string stamp = saveTime.ToString("yyyy/MM/dd HH:mm", CultureInfo.InvariantCulture);
            string msg = userMemo.Length > 0
                ? userMemo + " (" + stamp + ")"
                : "作業セーブ (" + stamp + ")";

            if (await HasStagedChangesAsync(dir))
            {
                // メモが空欄ならユーザーに確認する（変更がない場合は確認しない）
                if (userMemo.Length == 0)
                {
                    var answer = MessageBox.Show(
                        "コミットメモが入力されていません。\n\n" +
                        "メモなしで Save すると、更新日時だけが記録されます。\n" +
                        "あとで履歴から目的の状態を探しにくくなるため、\n" +
                        "「何を変えたか」を一言入力しておくことをおすすめします。\n\n" +
                        "メモなしで Save を続けますか？",
                        "コミットメモの確認",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question,
                        MessageBoxDefaultButton.Button2);   // 既定は「いいえ」

                    if (answer != DialogResult.Yes)
                    {
                        AppendLog("[案内] Save を中止しました。コミットメモを入力してから、もう一度 Save してください。");
                        txtCommitMsg.Focus();
                        return;
                    }
                }

                // 記録者が未設定なら、ここで初回登録
                if (!await EnsureGitIdentityAsync(dir))
                {
                    AppendLog("[案内] 記録者が登録されなかったため、Save を中止しました。");
                    return;
                }

                var commitRes = await _cmd.GitAsync(dir, false, "commit", "-m", msg);
                if (!commitRes.Success)
                {
                    AppendLog("[エラー] コミットに失敗しました。フックのエラーなどを確認してください。");
                    return;
                }
                txtCommitMsg.Clear();

                // コミットが作られたときだけ、ブック本体をバックアップ
                await BackupWorkbooksAfterCommitAsync(dir, saveTime);
            }
            else
            {
                AppendLog("[案内] 前回セーブからコードの変更点がないため、新規コミットはスキップされました（ブックのバックアップも作成しません）。");
            }

            if (tagText.Length > 0)
            {
                if (!await EnsureGitIdentityAsync(dir))
                {
                    AppendLog("[案内] 記録者が登録されなかったため、タグは付けませんでした。");
                }
                else if (await CreateTagAsync(dir, "HEAD", tagText))
                {
                    AppendLog("・タグを付けました: ★ " + tagText);
                    txtTagName.Clear();
                }
                else
                {
                    AppendLog("[エラー] タグを付けられませんでした。");
                }
            }

            if (alsoPush)
            {
                AppendLog(string.Format("> GitHub へ送信中 (git push -u origin {0} --follow-tags)...", _branch));
                var pushRes = await _cmd.GitAsync(dir, false, "push", "-u", "origin", _branch, "--follow-tags");
                if (pushRes.Success) AppendLog("完了: ローカル保存および GitHub への同期が完了しました！");
                else AppendLog("[エラー] GitHub への送信に失敗しました。認証・ネットワーク・リモート設定を確認してください。");
            }
            else
            {
                AppendLog("完了: ローカル Git へのセーブが完了しました！（srcフォルダは隠し属性で保護されています）");
            }
        }

        // ---------------------------------------------------------------------
        // GitHubへの接続（初回登録 / 接続先の変更）
        // ---------------------------------------------------------------------
        private const int NetworkTimeoutMs = 120000;   // 認証ウィンドウの放置などで止まらないよう、2分で打ち切る

        private const string EmptyRepoGuide =
            "GitHubでリポジトリを作るときは、「Add a README file」「Add .gitignore」「Choose a license」を\n" +
            "すべてオフ（追加しない）にして、空のリポジトリを作ってください。";

        private async Task RemoveOriginAsync(string dir)
        {
            await _cmd.GitAsync(dir, true, "remote", "remove", "origin");
        }

        private async Task RestoreOriginAsync(string dir, string oldUrl)
        {
            await _cmd.GitAsync(dir, true, "remote", "set-url", "origin", oldUrl);
        }

        private void ShowNetworkTimeout()
        {
            AppendLog("[エラー] 2分たっても応答がなかったため、中止しました。");
            MessageBox.Show(
                "2分たっても応答がなかったため、中止しました。\n\n" +
                "サインイン用のウィンドウが開いている場合は、サインインを完了するか、閉じてから、もう一度お試しください。",
                "応答がありません", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private void ShowConnectFailed(string url)
        {
            AppendLog("[エラー] GitHubに接続できませんでした。");
            MessageBox.Show(
                "GitHubに接続できませんでした。次の点を確認してください。\n\n" +
                "・URLが正しいか（GitHubの「Code」ボタンからコピーしたものか）\n" +
                "・GitHubにサインインできているか（初回は、サインイン用のウィンドウやブラウザが開きます）\n" +
                "・インターネットに接続できているか\n\n" +
                "サインインがうまくいかない場合は、コマンドプロンプトなどで次のコマンドを1度だけ実行して、\n" +
                "サインインを済ませてから、もう一度お試しください。\n\n" +
                "git ls-remote " + url,
                "GitHubに接続できません", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        /// <summary>
        /// ローカルで作ったリポジトリを、GitHubへ初めて登録（接続して最初の送信）する。
        /// GitHub側にブランチが1つでもあれば（READMEなどが作られていれば）「空ではない」と判定して、何も変更せずに止める。
        /// </summary>
        private async Task ExecuteConnectGitHubAsync()
        {
            string dir = _targetDir;

            if (_hasRemote)
            {
                MessageBox.Show("すでにGitHubへ接続されています。\n\n現在の接続先:\n" + _remoteUrl + "\n\n接続先を変えるときは、「GitHub接続先変更」を使ってください。",
                    "接続済み", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (_branch == null)
            {
                MessageBox.Show("ブランチ上にいない状態（detached HEAD）のため、接続できません。", "接続できません", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var head = await _cmd.GitAsync(dir, true, "rev-parse", "--verify", "-q", "HEAD");
            if (!head.Success)
            {
                MessageBox.Show("まだ履歴がありません。\n先に [Save] を実行して、最初の履歴を作ってから、もう一度お試しください。",
                    "履歴がありません", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var cnt = await _cmd.GitAsync(dir, true, "rev-list", "--count", "HEAD");
            string count = cnt.Success ? cnt.Output.Trim() : "?";

            string url = PromptInput("GitHubに接続 (初回登録)",
                "手元で作った履歴を、GitHubへ初めて送信します。\n" +
                "GitHubのリポジトリURLを貼り付けてください。\n" +
                "（GitHubの「Code」ボタンからコピーできます。例: https://github.com/ユーザー名/リポジトリ名.git）\n\n" +
                "【手元で作った履歴をGitHubへ上げる場合】\n" +
                EmptyRepoGuide + "\n" +
                "（GitHubから始める「新規クローン」のときは、READMEなどがあってもかまいません）",
                "");
            if (string.IsNullOrWhiteSpace(url)) return;
            url = url.Trim();

            if (!Validation.IsSafeCloneUrl(url))
            {
                MessageBox.Show("URLの形式が正しくありません。\n（空白・制御文字・先頭の「-」は使用できません）", "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            var confirm = MessageBox.Show(
                "現在のブランチ「" + _branch + "」の履歴（" + count + "件）を、次のGitHubリポジトリへ送信します。\n\n" +
                " " + url + "\n\n" +
                "【確認してください】\n" +
                "・手元で作った履歴をGitHubへ上げる場合、GitHub側は、README・.gitignore・ライセンスを追加していない空のリポジトリであること\n" +
                " （追加していると、送信できません）\n" +
                "・リポジトリが「Public（公開）」の場合、履歴と記録者の名前が、誰でも見られる状態になります\n" +
                "・会社のコードを外部サービスへ送ってよいか、社内のルールを確認してください\n" +
                "・サインイン用のウィンドウやブラウザが開くことがあります（2分以内に完了してください）\n\n" +
                "送信してよろしいですか？",
                "GitHubへの初回登録の確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (confirm != DialogResult.Yes)
            {
                AppendLog("[案内] GitHubへの接続を中止しました。");
                return;
            }

            AppendLog("========== GitHubに接続 (初回登録) ==========");
            var addRes = await _cmd.GitAsync(dir, false, "remote", "add", "origin", url);
            if (!addRes.Success)
            {
                AppendLog("[エラー] 接続先を登録できませんでした。");
                return;
            }

            // 1) GitHub側が空か確認する（READMEなどが1つでもあれば、ブランチがあるので「空ではない」）
            var ls = await _cmd.GitWithTimeoutAsync(dir, false, NetworkTimeoutMs, "ls-remote", "--heads", "origin");
            if (ls.TimedOut)
            {
                await RemoveOriginAsync(dir);
                ShowNetworkTimeout();
                return;
            }
            if (!ls.Success)
            {
                await RemoveOriginAsync(dir);
                ShowConnectFailed(url);
                return;
            }
            if (!string.IsNullOrWhiteSpace(ls.Output))
            {
                await RemoveOriginAsync(dir);
                AppendLog("[案内] GitHub側のリポジトリが空ではないため、接続を中止しました（何も変更していません）。");
                MessageBox.Show(
                    "GitHub側のリポジトリが空ではありません（READMEなどが、すでに作られています）。\n\n" +
                    "手元の履歴とGitHub側の履歴は、別々に始まったものなので、このまま合わせることはできません。\n" +
                    "何も変更せずに、接続を中止しました。\n\n" +
                    "【対処】\n" +
                    EmptyRepoGuide + "\n" +
                    "作り直してから、もう一度お試しください。\n\n" +
                    "※手元で作った履歴をGitHubへ上げる場合は、GitHub側を空にします。\n" +
                    " （GitHubから始める「新規クローン」のときは、READMEなどがあってもかまいません）",
                    "GitHub側が空ではありません", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 2) 最初の送信（タグも一緒に送る）
            AppendLog(string.Format("> GitHub へ送信中 (git push -u origin {0} --follow-tags)...", _branch));
            var push = await _cmd.GitWithTimeoutAsync(dir, false, NetworkTimeoutMs, "push", "-u", "origin", _branch, "--follow-tags");
            if (push.TimedOut)
            {
                ShowNetworkTimeout();
                AppendLog("  接続先は登録したままです。[Save ＆ GitHub送信 (一括)] で、もう一度送信できます。");
                return;
            }
            if (!push.Success)
            {
                AppendLog("[エラー] GitHub への送信に失敗しました。接続先は登録したままです。");
                AppendLog("  認証・ネットワークを確認して、[Save ＆ GitHub送信 (一括)] で、もう一度送信してください。");
                return;
            }

            AppendLog("完了: GitHubに接続し、履歴を送信しました！ 以降は [Save ＆ GitHub送信 (一括)] で、記録と送信を一度に行えます。");
        }

        /// <summary>
        /// GitHubの接続先（origin）を、別のリポジトリへ変更する。
        /// 新しい接続先が「空」、または「今の履歴の続き（先頭が手元の履歴に含まれる）」のときだけ進め、
        /// それ以外は何も変更せずに止める。失敗したときは、元の接続先へ戻す。
        /// </summary>
        private async Task ExecuteChangeRemoteAsync()
        {
            string dir = _targetDir;

            if (!_hasRemote)
            {
                MessageBox.Show("GitHubに接続されていません。\n先に「GitHubに接続 (初回登録)」を使ってください。", "未接続", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (_branch == null)
            {
                MessageBox.Show("ブランチ上にいない状態（detached HEAD）のため、変更できません。", "変更できません", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string oldUrl = _remoteUrl;

            string url = PromptInput("GitHub接続先変更",
                "現在の接続先:\n" + oldUrl + "\n\n" +
                "新しい接続先のURLを貼り付けてください。\n" +
                "（リポジトリの名前を変えたとき、別のアカウントや組織へ移したときなどに使います）\n\n" +
                "※新しい接続先は、空のリポジトリ（README・.gitignore・ライセンスを追加していないもの）、\n" +
                " または、今の履歴の続きが入っているものにしてください。",
                "");
            if (string.IsNullOrWhiteSpace(url)) return;
            url = url.Trim();

            if (!Validation.IsSafeCloneUrl(url))
            {
                MessageBox.Show("URLの形式が正しくありません。\n（空白・制御文字・先頭の「-」は使用できません）", "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if (string.Equals(url, oldUrl, StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show("現在の接続先と同じURLです。", "変更なし", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var confirm = MessageBox.Show(
                "今後のGitHubへの送信先を、次のように変更します。\n\n" +
                " 現在: " + oldUrl + "\n" +
                " 変更後: " + url + "\n\n" +
                "・変更後の接続先を確認してから、現在のブランチ「" + _branch + "」の履歴を送信します。\n" +
                "・古い接続先にあるデータは、そのまま残ります。\n" +
                "・サインイン用のウィンドウやブラウザが開くことがあります（2分以内に完了してください）。\n\n" +
                "変更してよろしいですか？",
                "GitHub接続先変更の確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (confirm != DialogResult.Yes)
            {
                AppendLog("[案内] 接続先の変更を中止しました。");
                return;
            }

            AppendLog("========== GitHub接続先の変更 ==========");
            var setRes = await _cmd.GitAsync(dir, false, "remote", "set-url", "origin", url);
            if (!setRes.Success)
            {
                AppendLog("[エラー] 接続先を変更できませんでした。");
                return;
            }

            // 新しい接続先を確認する
            var ls = await _cmd.GitWithTimeoutAsync(dir, false, NetworkTimeoutMs, "ls-remote", "--heads", "origin");
            if (ls.TimedOut)
            {
                await RestoreOriginAsync(dir, oldUrl);
                ShowNetworkTimeout();
                AppendLog("  元の接続先のままです。");
                return;
            }
            if (!ls.Success)
            {
                await RestoreOriginAsync(dir, oldUrl);
                ShowConnectFailed(url);
                AppendLog("  元の接続先のままです。");
                return;
            }

            bool remoteHasHeads = false;
            string remoteTip = null;   // 新しい接続先の、現在のブランチの先頭
            foreach (string line in ls.Output.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries))
            {
                string[] p = line.Split('\t');
                if (p.Length < 2) continue;
                remoteHasHeads = true;
                if (p[1].Trim() == "refs/heads/" + _branch) remoteTip = p[0].Trim();
            }

            if (remoteHasHeads)
            {
                // 空ではない: 現在のブランチの先頭が、手元の履歴に含まれている（= 今の履歴の続き）ときだけ進める
                bool continuation = false;
                if (remoteTip != null && Validation.IsValidCommitHash(remoteTip))
                {
                    var exists = await _cmd.GitAsync(dir, true, "cat-file", "-e", remoteTip + "^{commit}");
                    if (exists.Success)
                    {
                        var anc = await _cmd.GitAsync(dir, true, "merge-base", "--is-ancestor", remoteTip, "HEAD");
                        continuation = anc.Success;
                    }
                }

                if (!continuation)
                {
                    await RestoreOriginAsync(dir, oldUrl);
                    AppendLog("[案内] 新しい接続先に、今の履歴の続きではない内容があるため、変更を中止しました（元の接続先のままです）。");
                    MessageBox.Show(
                        "新しい接続先に、今の履歴の続きではない内容が入っています。\n" +
                        "（別々に始まった履歴、または、手元にない新しい履歴があります）\n\n" +
                        "何も変更せずに、元の接続先のままにしました。\n\n" +
                        "【対処】\n" +
                        "・新しい接続先として、空のリポジトリを作ってください。\n" +
                        EmptyRepoGuide + "\n" +
                        "・同じリポジトリの名前変更などで、GitHub側に手元にない新しい履歴がある場合は、\n" +
                        " 先に [Pull] で取得してから、もう一度お試しください。",
                        "接続先を変更できません", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            AppendLog(string.Format("> GitHub へ送信中 (git push -u origin {0} --follow-tags)...", _branch));
            var push = await _cmd.GitWithTimeoutAsync(dir, false, NetworkTimeoutMs, "push", "-u", "origin", _branch, "--follow-tags");
            if (push.TimedOut || !push.Success)
            {
                await RestoreOriginAsync(dir, oldUrl);
                if (push.TimedOut) ShowNetworkTimeout();
                else AppendLog("[エラー] GitHub への送信に失敗しました。");
                AppendLog("  接続先を、元のURLへ戻しました。");
                return;
            }

            AppendLog("完了: GitHubの接続先を変更しました。");
            AppendLog("  " + oldUrl);
            AppendLog("  → " + url);
        }

        private async Task ExecutePullAsync()
        {
            string dir = _targetDir;
            if (IsExcelOpenInBin(dir)) return;
            if (!_hasRemote || _branch == null)
            {
                AppendLog("[エラー] リモート未設定、またはブランチ上にいないため取得できません。");
                return;
            }

            if (!await BackupBeforeOverwriteAsync(dir)) return;

            AppendLog("========== GitHub から最新取得 (Pull) ==========");
            ProjectFiles.SetSrcHidden(dir, false);
            var pullRes = await _cmd.GitAsync(dir, false, "pull", "origin", _branch);
            ProjectFiles.SetSrcHidden(dir, true);

            if (!pullRes.Success)
            {
                AppendLog("[エラー] git pull に失敗しました。ローカルに未保存の変更があるか、リモート/認証に問題があります。");
                return;
            }

            if (await RunVbacAsync(dir, "combine"))
                AppendLog("完了: 最新コードを取得し、bin内のExcelブックへ反映しました！");
            else
                AppendLog("[エラー] Excelブックへの書き戻し（combine）に失敗しました。");
        }

        // ---------------------------------------------------------------------
        // 復元
        // ---------------------------------------------------------------------
        private async Task<bool> ReplaceSrcWithRevisionAsync(string dir, string rev)
        {
            var chk = await _cmd.GitAsync(dir, true, "cat-file", "-e", rev + ":src");
            if (!chk.Success)
            {
                AppendLog("[エラー] 指定の履歴には src/ フォルダが存在しません。復元を中止しました。");
                return false;
            }

            ProjectFiles.SetSrcHidden(dir, false);
            try
            {
                await _cmd.GitAsync(dir, true, "rm", "-r", "-f", "-q", "--ignore-unmatch", "--", "src");
                await _cmd.GitAsync(dir, true, "clean", "-f", "-d", "-q", "--", "src");

                var co = await _cmd.GitAsync(dir, false, "checkout", rev, "--", "src");
                if (!co.Success)
                {
                    AppendLog("[エラー] src/ の復元に失敗しました。HEAD からの復旧を試みます...");
                    await _cmd.GitAsync(dir, false, "checkout", "HEAD", "--", "src");
                    AppendLog("  backup フォルダ (restore_日時) に元の状態が残っています。");
                    return false;
                }
                return true;
            }
            finally
            {
                ProjectFiles.SetSrcHidden(dir, true);
            }
        }

        private async Task ExecuteRestoreLatestAsync()
        {
            string dir = _targetDir;
            if (IsExcelOpenInBin(dir)) return;

            if (MessageBox.Show("直前に Save した状態へソースコードとExcelブックを巻き戻します。\n現在の未保存の編集内容は破棄されます\n（ただし実行前に backup フォルダへ自動退避します）。\nよろしいですか？",
                "直前状態への復元確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            if (!await BackupBeforeOverwriteAsync(dir)) return;

            AppendLog("========== 直前の Save 状態へ復元 ==========");
            if (!await ReplaceSrcWithRevisionAsync(dir, "HEAD")) return;

            if (await RunVbacAsync(dir, "combine"))
                AppendLog("完了: 直前の Save 状態へ Excel ブックを復元しました！");
            else
                AppendLog("[エラー] Excelブックへの書き戻し（combine）に失敗しました。");
        }

        private HistoryItem GetSelectedHistory()
        {
            var item = lstHistory.SelectedItem as HistoryItem;
            if (item == null || !Validation.IsValidCommitHash(item.Hash)) return null;
            return item;
        }

        private async Task ExecuteRestoreSelectedAsync(bool fromGithub)
        {
            string dir = _targetDir;
            if (IsExcelOpenInBin(dir)) return;

            var item = GetSelectedHistory();
            if (item == null)
            {
                MessageBox.Show("一覧から復元したい履歴を1つ選択してください。", "選択エラー", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string commitHash = item.Hash;

            string sourceLabel = fromGithub ? "GitHub(origin)を取得したうえで、履歴" : "ローカルの履歴";
            if (MessageBox.Show(string.Format("{0} [{1}] の状態へ Excel ブックを復元します。\n現在の内容は backup フォルダへ自動退避されます。\nよろしいですか？", sourceLabel, commitHash),
                "過去履歴からの復元確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            if (!await BackupBeforeOverwriteAsync(dir)) return;

            AppendLog(string.Format("========== 履歴 [{0}] へ復元開始 ==========", commitHash));
            if (fromGithub)
            {
                if (!_hasRemote)
                {
                    AppendLog("[エラー] リモートが未設定です。");
                    return;
                }
                var fetchRes = await _cmd.GitAsync(dir, false, "fetch", "origin", "--tags");
                if (!fetchRes.Success)
                {
                    AppendLog("[エラー] GitHub からの取得(fetch)に失敗しました。");
                    return;
                }
            }

            var verify = await _cmd.GitAsync(dir, true, "rev-parse", "--verify", "-q", commitHash + "^{commit}");
            if (!verify.Success)
            {
                AppendLog("[エラー] 指定されたコミットIDが見つかりません。");
                return;
            }

            if (!await ReplaceSrcWithRevisionAsync(dir, commitHash)) return;

            if (await RunVbacAsync(dir, "combine"))
            {
                AppendLog(string.Format("完了: [{0}] の状態を Excel ブックへ復元しました！", commitHash));
                AppendLog("※この状態を新しい正として確定させる場合は、確認後に「Save」または「Save ＆ GitHub送信」を押してください。");
            }
            else
            {
                AppendLog("[エラー] Excelブックへの書き戻し（combine）に失敗しました。");
            }
        }

        /// <summary>
        /// 選択した履歴のタグを付与する。入力欄を空欄のまま OK したときは、その履歴のタグを削除する。
        /// </summary>
        private async Task ExecuteTagSelectedAsync()
        {
            string dir = _targetDir;
            var item = GetSelectedHistory();
            if (item == null)
            {
                MessageBox.Show("タグを付けたい（または削除したい）履歴を、一覧から選択してください。", "選択エラー", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string commitHash = item.Hash;
            List<TagEntry> current = item.Tags ?? new List<TagEntry>();

            string currentText = current.Count > 0
                ? "\n現在のタグ: " + string.Join(" / ", current.Select(t => "★ " + t.Label).ToArray())
                : "";

            string input = PromptInput("タグの付与・削除",
                string.Format("選択した履歴 [{0}] に付けるタグの文を入力してください。\n（動作確認ができた節目や、大きな変更の前の目印として使います）\n例: 月次集計の完成 / 関数の整理前{1}\n\n※タグを削除したいときは、空欄のまま [OK] を押してください。", commitHash, currentText),
                "");
            if (input == null) return;   // キャンセル

            string text = Validation.SanitizeMessage(input);
            if (text.Length == 0)
            {
                await DeleteTagsOfHistoryAsync(dir, item);
                return;
            }

            if (text.Length > MaxTagLength)
            {
                MessageBox.Show("タグの文が長すぎます（" + MaxTagLength + "文字以内）。", "タグの入力エラー", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!await EnsureGitIdentityAsync(dir))
            {
                AppendLog("[案内] 記録者が登録されなかったため、タグは付けませんでした。");
                return;
            }

            if (await CreateTagAsync(dir, commitHash, text))
                AppendLog(string.Format("完了: [{0}] にタグを付けました: ★ {1}（GitHubへは、次の「Save ＆ GitHub送信」で一緒に送られます）", commitHash, text));
            else
                AppendLog("[エラー] タグを付けられませんでした。");
        }

        /// <summary>選択した履歴に付いているタグを、確認のうえ削除する（GitHubへ送信済みのタグはGitHub側からも削除する）。</summary>
        private async Task DeleteTagsOfHistoryAsync(string dir, HistoryItem item)
        {
            List<TagEntry> tags = item.Tags ?? new List<TagEntry>();
            if (tags.Count == 0)
            {
                MessageBox.Show("この履歴にはタグが付いていないため、削除するものがありません。\n\nタグを付けるときは、文を入力してから [OK] を押してください。",
                    "タグがありません", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string list = string.Join("\n", tags.Select(t => " ★ " + t.Label).ToArray());
            string remoteNote = _hasRemote ? "\nGitHubへ送信済みのタグは、GitHub側からも削除します。" : "";
            var answer = MessageBox.Show(
                "選択した履歴 [" + item.Hash + "] の、次のタグを削除します。\n\n" + list + "\n\n" +
                "※履歴（VBAコードの記録）は消えません。目印のタグだけが外れます。" + remoteNote + "\n\n" +
                "よろしいですか？",
                "タグの削除の確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes)
            {
                AppendLog("[案内] タグの削除を中止しました。");
                return;
            }

            foreach (TagEntry t in tags)
            {
                if (_hasRemote)
                {
                    // GitHub側にも同じタグがあるか確認する（残したままだと、「GitHub取得」で再び表示されるため）
                    var ls = await _cmd.GitAsync(dir, true, "ls-remote", "--tags", "origin", "refs/tags/" + t.Name);
                    if (!ls.Success)
                    {
                        var localOnly = MessageBox.Show(
                            "GitHub側にタグがあるか確認できませんでした（通信や認証のエラーの可能性があります）。\n\n" +
                            "「" + t.Label + "」を、このPCからだけ削除しますか？\n\n" +
                            "※GitHub側にタグが残っている場合、「GitHub取得後に復元」などで、また表示されることがあります。",
                            "GitHubを確認できません", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                        if (localOnly != DialogResult.Yes)
                        {
                            AppendLog("[案内] タグ「" + t.Label + "」の削除を中止しました。");
                            continue;
                        }
                    }
                    else if (!string.IsNullOrWhiteSpace(ls.Output))
                    {
                        var del = await _cmd.GitAsync(dir, false, "push", "origin", "--delete", "refs/tags/" + t.Name);
                        if (!del.Success)
                        {
                            AppendLog("[エラー] GitHub側のタグを削除できませんでした: " + t.Label + "（このPCのタグも残しています）");
                            continue;
                        }
                        AppendLog("・GitHub側のタグを削除しました: " + t.Label);
                    }
                }

                var rm = await _cmd.GitAsync(dir, false, "tag", "-d", t.Name);
                if (rm.Success) AppendLog("完了: タグを削除しました: ★ " + t.Label);
                else AppendLog("[エラー] タグを削除できませんでした: " + t.Label);
            }
        }

        // ---------------------------------------------------------------------
        // 新規作成 / クローン / 監視除外設定
        // ---------------------------------------------------------------------
        private async Task ExecuteInitLocalNewAsync()
        {
            string folderName = PromptInput("新規作成 (ローカル専用)", "作成する新しいプロジェクトのフォルダ名を入力してください\n（例: 売上集計ツール）:", "New_VBA_Project");
            if (string.IsNullOrWhiteSpace(folderName)) return;
            folderName = folderName.Trim();

            if (!Validation.IsValidFolderName(folderName))
            {
                MessageBox.Show("フォルダ名に使用できない文字が含まれています。\n（\\ / : * ? \" < > | など）", "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            string newProjectPath = Path.Combine(_targetDir, folderName);
            if (Directory.Exists(newProjectPath))
            {
                MessageBox.Show("同名のフォルダが既に存在します:\n" + newProjectPath, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            AppendLog(string.Format("========== ローカル専用プロジェクト作成 ({0}) ==========", folderName));
            Directory.CreateDirectory(newProjectPath);

            var res = await _cmd.GitAsync(newProjectPath, false, "init");
            if (!res.Success)
            {
                AppendLog("[エラー] git init に失敗しました。");
                return;
            }

            await _cmd.GitAsync(newProjectPath, true, "symbolic-ref", "HEAD", "refs/heads/main");

            ProjectFiles.EnsureDefaultGitignore(newProjectPath);
            AppendLog("・標準の .gitignore (bin/* , ~$* , backup/) と bin/.gitkeep を作成しました。");

            AppendLog("完了: ローカル専用のGit管理フォルダを作成しました！作業対象を切り替えます。");
            _targetDir = newProjectPath;
        }

        private async Task ExecuteCloneNewAsync()
        {
            string cloneUrl = PromptInput("新規クローン (1/2)", "GitHubの「Code」ボタンからコピーした\nリポジトリURLをそのまま貼り付けてください:\n（例: https://github.com/ユーザー名/リポジトリ名.git）", "");
            if (string.IsNullOrWhiteSpace(cloneUrl)) return;
            cloneUrl = cloneUrl.Trim();

            if (!Validation.IsSafeCloneUrl(cloneUrl))
            {
                MessageBox.Show("URLの形式が正しくありません。\n（空白・制御文字・先頭の「-」は使用できません）", "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            string defaultFolder = "";
            string lastPart = cloneUrl.TrimEnd('/').Split('/', ':').Last();
            if (lastPart.EndsWith(".git", StringComparison.OrdinalIgnoreCase))
                lastPart = lastPart.Substring(0, lastPart.Length - 4);
            if (Validation.IsValidFolderName(lastPart)) defaultFolder = lastPart;

            string folderName = PromptInput("新規クローン (2/2)", "作成するローカルのフォルダ名を入力してください\n（そのままか、分かりやすい日本語名に変更可能です）:", defaultFolder);
            if (string.IsNullOrWhiteSpace(folderName)) return;
            folderName = folderName.Trim();

            if (!Validation.IsValidFolderName(folderName))
            {
                MessageBox.Show("フォルダ名に使用できない文字が含まれています。\n（\\ / : * ? \" < > | など）", "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            string newProjectPath = Path.Combine(_targetDir, folderName);
            if (Directory.Exists(newProjectPath))
            {
                MessageBox.Show("同名のフォルダが既に存在します:\n" + newProjectPath, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            AppendLog(string.Format("========== 新規クローン構築 ({0}) ==========", folderName));
            var res = await _cmd.GitAsync(_targetDir, false, "clone", "--", cloneUrl, folderName);
            if (!res.Success)
            {
                AppendLog("[エラー] クローンに失敗しました。URLと認証情報を確認してください。");
                return;
            }

            string binPath = Path.Combine(newProjectPath, "bin");
            if (!Directory.Exists(binPath)) Directory.CreateDirectory(binPath);

            // クローン直後の src フォルダにも隠し属性を付与
            ProjectFiles.SetSrcHidden(newProjectPath, true);

            AppendLog("完了: クローンが完了しました！作業対象を新しいフォルダへ切り替えます。");
            _targetDir = newProjectPath;
        }

        private async Task OpenGitignoreDialogAsync()
        {
            string dir = _targetDir;
            string gitignorePath = Path.Combine(dir, ".gitignore");
            if (!File.Exists(gitignorePath))
            {
                File.WriteAllText(gitignorePath, string.Join("\r\n", ProjectFiles.DefaultIgnoreLines) + "\r\n", new UTF8Encoding(false));
            }

            string newText;
            bool deleteTpl;
            string tplPath = Path.Combine(dir, "push_template.bat");

            using (Form dlg = new Form())
            {
                dlg.AutoScaleMode = AutoScaleMode.None;
                dlg.Font = this.Font;
                int fh = this.Font.Height;
                dlg.Text = "監視除外設定（.gitignore の編集 ＆ 監視解除）";
                dlg.ClientSize = new Size(Math.Max(600, fh * 34), Math.Max(460, fh * 26));
                dlg.MinimumSize = new Size(540, 400);
                dlg.StartPosition = FormStartPosition.CenterParent;

                var tlp = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(12) };
                tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                tlp.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                tlp.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
                tlp.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                tlp.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                tlp.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                var lbl = new Label { Text = "現在の .gitignore 内容（1行ずつ自由に編集・追加・削除できます）:", AutoSize = true, Margin = new Padding(0, 0, 0, 6) };
                var txtIgnore = new TextBox
                {
                    Dock = DockStyle.Fill,
                    Multiline = true,
                    ScrollBars = ScrollBars.Vertical,
                    Font = new Font("Consolas", 10f),
                    Text = File.ReadAllText(gitignorePath, Encoding.UTF8)
                };

                var btnAddPreset = new Button
                {
                    Text = "標準除外セットを追加 (*.bat / *.txt / vbac.wsf)",
                    AutoSize = true,
                    Padding = new Padding(8, 3, 8, 3),
                    BackColor = Color.White,
                    Margin = new Padding(0, 8, 0, 4)
                };
                btnAddPreset.Click += (s, e) =>
                {
                    var lines = txtIgnore.Text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None).Select(l => l.Trim()).ToList();
                    foreach (string item in new[] { "*.bat", "*.txt", "vbac.wsf" })
                    {
                        if (!lines.Contains(item)) lines.Add(item);
                    }
                    txtIgnore.Text = string.Join("\r\n", lines.Where(l => !string.IsNullOrEmpty(l)).ToArray()) + "\r\n";
                };

                bool tplExists = File.Exists(tplPath);
                var chkDelPushTpl = new CheckBox
                {
                    Text = "フォルダ内に push_template.bat が残っていたら削除する",
                    AutoSize = true,
                    Checked = tplExists,
                    Enabled = tplExists,
                    Margin = new Padding(2, 4, 0, 8)
                };

                var pnlBtns = new FlowLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    FlowDirection = FlowDirection.RightToLeft,
                    AutoSize = true,
                    Margin = new Padding(0)
                };
                var btnOk = new Button
                {
                    Text = "確定してGit(ローカル/GitHub)から除外反映",
                    AutoSize = true,
                    Padding = new Padding(10, 5, 10, 5),
                    BackColor = BgBlue,
                    ForeColor = FgBlue,
                    Font = new Font("Yu Gothic UI", 9.5f, FontStyle.Bold),
                    DialogResult = DialogResult.OK
                };
                var btnCancel = new Button
                {
                    Text = "キャンセル",
                    AutoSize = true,
                    Padding = new Padding(10, 5, 10, 5),
                    BackColor = Color.White,
                    DialogResult = DialogResult.Cancel,
                    Margin = new Padding(0, 0, 8, 0)
                };
                pnlBtns.Controls.Add(btnOk);
                pnlBtns.Controls.Add(btnCancel);

                tlp.Controls.Add(lbl, 0, 0);
                tlp.Controls.Add(txtIgnore, 0, 1);
                tlp.Controls.Add(btnAddPreset, 0, 2);
                tlp.Controls.Add(chkDelPushTpl, 0, 3);
                tlp.Controls.Add(pnlBtns, 0, 4);

                dlg.Controls.Add(tlp);
                dlg.CancelButton = btnCancel;

                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                newText = txtIgnore.Text;
                deleteTpl = chkDelPushTpl.Checked;
            }

            AppendLog("========== 監視除外設定を実行 ==========");
            File.WriteAllText(gitignorePath, newText.TrimEnd() + "\r\n", new UTF8Encoding(false));

            // backup/ の除外は常に維持する（ブックのバックアップを履歴に入れないため）
            if (ProjectFiles.EnsureBackupIgnored(dir))
            {
                AppendLog("・backup/ の除外設定を維持しました（ブックのバックアップを履歴に入れないため）。");
            }

            if (deleteTpl && File.Exists(tplPath))
            {
                File.Delete(tplPath);
                AppendLog("・不要な push_template.bat を削除しました。");
            }

            var lsRes = await _cmd.GitAsync(dir, true, "ls-files", "-i", "-c", "--exclude-standard");
            if (lsRes.Success)
            {
                var trackedIgnored = lsRes.Output.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string file in trackedIgnored)
                {
                    string f = file.Trim();
                    if (f.Length == 0) continue;
                    await _cmd.GitAsync(dir, true, "rm", "--cached", "-f", "--", f);
                    AppendLog("・監視解除しました: " + f);
                }
            }

            await _cmd.GitAsync(dir, false, "add", ".gitignore");

            bool committed = false;
            if (await HasStagedChangesAsync(dir))
            {
                if (!await EnsureGitIdentityAsync(dir))
                {
                    AppendLog("[案内] 記録者が登録されなかったため、コミットは行いませんでした。");
                }
                else
                {
                    var cm = await _cmd.GitAsync(dir, false, "commit", "-m", "プロジェクト用.gitignore設定および不要ファイルの管理除外");
                    committed = cm.Success;
                    if (!committed) AppendLog("[エラー] コミットに失敗しました。");
                }
            }
            else
            {
                AppendLog("[案内] 変更がないため、コミットはスキップされました。");
            }

            var br = await _cmd.GitAsync(dir, true, "symbolic-ref", "--short", "-q", "HEAD");
            string branch = br.Success ? br.Output.Trim() : "";
            var rm = await _cmd.GitAsync(dir, true, "remote", "get-url", "origin");
            bool hasRemote = rm.Success && !string.IsNullOrWhiteSpace(rm.Output);

            if (committed && hasRemote && branch.Length > 0)
            {
                var push = await _cmd.GitAsync(dir, false, "push", "-u", "origin", branch);
                if (push.Success) AppendLog("完了: .gitignore の更新と GitHub からの管理除外が完了しました！");
                else AppendLog("[エラー] GitHub への送信に失敗しました。後で「Save ＆ GitHub送信」を実行してください。");
            }
            else
            {
                AppendLog("完了: .gitignore を保存し、ローカル履歴を更新しました。");
            }
        }

        /// <summary>1つのタグ（Git上の名前と、一覧に表示する文）。</summary>
        private class TagEntry
        {
            public string Name;
            public string Label;
        }

        private async Task RefreshHistoryListAsync()
        {
            lstHistory.Items.Clear();
            string dir = _targetDir;
            bool tagOnly = chkTagOnly.Checked;

            // 履歴(完全なID) → その履歴に付いているタグの一覧
            Dictionary<string, List<TagEntry>> tagMap = await GetTagMapAsync(dir);

            var args = new List<string> { "log" };
            if (tagOnly)
            {
                // タグが付いた履歴だけを、件数制限なしで古いものまで全部
                args.Add("--no-walk=sorted");
                args.Add("--tags");
            }
            else
            {
                args.Add("-n");
                args.Add("30");
            }
            args.AddRange(new[] { "--date=short", "--no-renames", "--name-status",
                "--pretty=format:%x1e%h%x1f%ad%x1f%d%x1f%s%x1f%p%x1f%H" });

            var res = await _cmd.GitAsync(dir, true, args.ToArray());
            if (res.Success && !string.IsNullOrWhiteSpace(res.Output))
            {
                string[] records = res.Output.Split(new[] { '\u001e' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string rec in records)
                {
                    string[] lines = rec.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
                    string[] p = lines[0].Split('\u001f');
                    if (p.Length < 6 || !Validation.IsValidCommitHash(p[0])) continue;

                    bool isRoot = p[4].Trim().Length == 0;   // 親がない = 最初の記録
                    var statusLines = new List<string>();
                    for (int i = 1; i < lines.Length; i++)
                    {
                        if (lines[i].Trim().Length > 0) statusLines.Add(lines[i]);
                    }

                    string shortText, detail;
                    BuildChangeInfo(statusLines, isRoot, out shortText, out detail);

                    // タグ: 「★ 文」で表示する（Git上のタグ名そのものは一覧に出さない）
                    List<TagEntry> entries;
                    tagMap.TryGetValue(p[5].Trim(), out entries);
                    if (entries == null) entries = new List<TagEntry>();

                    string marks = "";
                    if (entries.Count > 0)
                    {
                        string[] labels = entries.Select(t => t.Label).ToArray();
                        marks = string.Join(" ", labels.Select(l => "★ " + l).ToArray()) + "  ";
                        detail = "タグ: " + string.Join(" / ", labels) + " ｜ " + detail;
                    }

                    string deco = FilterDecoration(p[2]);
                    string display = p[0] + "  " + p[1] + "  " + marks + (deco.Length > 0 ? deco + " " : "") + p[3] + "  " + shortText;
                    lstHistory.Items.Add(new HistoryItem
                    {
                        Hash = p[0],
                        Date = p[1],
                        Subject = p[3],
                        Display = display,
                        Detail = detail,
                        Tags = entries
                    });
                }
            }
            UpdateHistoryDetail();
        }

        /// <summary>
        /// 全タグを調べて「履歴(完全なID) → その履歴に付いているタグ」の対応表を作る。
        /// 本ツールで付けたタグ(tag_～)は日本語の文を、以前からあるタグ(v1.0など)は「メモ（タグ名）」または名前を表示する。
        /// </summary>
        private async Task<Dictionary<string, List<TagEntry>>> GetTagMapAsync(string dir)
        {
            var map = new Dictionary<string, List<TagEntry>>(StringComparer.OrdinalIgnoreCase);
            var r = await _cmd.GitAsync(dir, true, "for-each-ref", "refs/tags",
                "--format=%(refname:short)%1f%(objecttype)%1f%(objectname)%1f%(*objectname)%1f%(contents:subject)");
            if (!r.Success || string.IsNullOrWhiteSpace(r.Output)) return map;

            foreach (string line in r.Output.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries))
            {
                string[] f = line.Split('\u001f');
                if (f.Length < 5) continue;

                string name = f[0].Trim();
                string type = f[1].Trim();        // tag = 注釈付き / commit = 軽量
                string obj = f[2].Trim();
                string peeled = f[3].Trim();      // 注釈付きタグが指す履歴
                string subject = f[4].Trim();

                string commit = (type == "tag") ? peeled : obj;
                if (commit.Length == 0) continue;

                string label;
                if (type == "tag" && subject.Length > 0 && subject != name)
                {
                    label = IsAutoTagName(name) ? subject : subject + "（" + name + "）";
                }
                else
                {
                    label = name;
                }

                List<TagEntry> list;
                if (!map.TryGetValue(commit, out list))
                {
                    list = new List<TagEntry>();
                    map[commit] = list;
                }
                list.Add(new TagEntry { Name = name, Label = label });
            }
            return map;
        }

        /// <summary>本ツールが自動で付けたタグ名か（tag_日時。以前の版の shiori_日時 も含む）。</summary>
        private static bool IsAutoTagName(string name)
        {
            return name.StartsWith("tag_", StringComparison.Ordinal) || name.StartsWith("shiori_", StringComparison.Ordinal);
        }

        /// <summary>git log の「(HEAD -> main, tag: v1.0, origin/main)」から、タグの部分を除く（タグは★で別に表示するため）。</summary>
        private static string FilterDecoration(string raw)
        {
            string t = (raw ?? "").Trim();
            if (t.Length < 2 || t[0] != '(' || t[t.Length - 1] != ')') return t;

            string[] items = t.Substring(1, t.Length - 2).Split(new[] { ", " }, StringSplitOptions.RemoveEmptyEntries);
            string[] keep = items.Where(x => !x.StartsWith("tag: ", StringComparison.Ordinal)).ToArray();
            return keep.Length == 0 ? "" : "(" + string.Join(", ", keep) + ")";
        }

        /// <summary>git log --name-status の行から、src 配下のモジュール単位の変更内容を作る。</summary>
        private static void BuildChangeInfo(List<string> statusLines, bool isRoot, out string shortText, out string detail)
        {
            // モジュール名 → 変更種別 (A=追加 / D=削除 / M=変更)
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string line in statusLines)
            {
                string[] parts = line.Split('\t');
                if (parts.Length < 2 || parts[0].Length == 0) continue;

                string st = parts[0].Substring(0, 1);
                string path = parts[parts.Length - 1].Replace('\\', '/');
                if (!path.StartsWith("src/", StringComparison.OrdinalIgnoreCase)) continue;

                string file = path.Substring(path.LastIndexOf('/') + 1);
                string mod = Path.GetFileNameWithoutExtension(file);   // .frm と .frx は同じ名前なので1つにまとまる
                if (mod.Length == 0) continue;

                if (st != "A" && st != "D") st = "M";

                string cur;
                if (!map.TryGetValue(mod, out cur)) map[mod] = st;
                else if (cur != st) map[mod] = (cur == "A" || st == "A") ? "A" : "M";
            }

            List<string> added = map.Where(kv => kv.Value == "A").Select(kv => kv.Key).OrderBy(x => x).ToList();
            List<string> deleted = map.Where(kv => kv.Value == "D").Select(kv => kv.Key).OrderBy(x => x).ToList();
            List<string> modified = map.Where(kv => kv.Value == "M").Select(kv => kv.Key).OrderBy(x => x).ToList();
            int total = map.Count;

            if (isRoot)
            {
                shortText = total > 0 ? "〔最初の記録・全" + total + "件〕" : "〔最初の記録〕";
                detail = total > 0
                    ? "最初の記録（全" + total + "件）: " + string.Join(", ", map.Keys.OrderBy(x => x).ToArray())
                    : "最初の記録です。";
                return;
            }

            if (total == 0)
            {
                shortText = "〔VBA変更なし〕";
                detail = "VBAコード(src)の変更はありません（設定ファイルなどの変更のみ）。";
                return;
            }

            shortText = "〔" + total + "件〕";
            var parts2 = new List<string>();
            if (modified.Count > 0) parts2.Add("変更: " + string.Join(", ", modified.ToArray()));
            if (added.Count > 0) parts2.Add("追加: " + string.Join(", ", added.ToArray()));
            if (deleted.Count > 0) parts2.Add("削除: " + string.Join(", ", deleted.ToArray()));
            detail = string.Join(" / ", parts2.ToArray());
        }

        private void UpdateHistoryDetail()
        {
            var it = lstHistory.SelectedItem as HistoryItem;
            string text;
            if (it != null) text = it.Detail;
            else if (lstHistory.Items.Count == 0 && chkTagOnly.Checked) text = "タグを付けた履歴はまだありません。";
            else text = "履歴の行を選ぶと、変更されたモジュール名がここに表示されます（ダブルクリックで差分をブラウザ表示）。";
            lblHistDetail.Text = text;
            _tip.SetToolTip(lblHistDetail, text);
        }

        // ---------------------------------------------------------------------
        // Save前のExcel保存確認
        // ---------------------------------------------------------------------
        /// <summary>
        /// Excelに保存していない変更があれば、ツールから上書き保存するか確認する。
        /// Save を続けてよければ true、中止なら false。
        /// </summary>
        private bool PrepareExcelBeforeSave(string dir)
        {
            string binDir = Path.Combine(dir, "bin");
            if (!Directory.Exists(binDir)) return true;

            List<OpenWorkbook> open = null;
            try
            {
                open = ExcelBridge.FindOpenWorkbooks(binDir, AppendLog);

                List<OpenWorkbook> unreadable = open.Where(w => w.Unreadable).ToList();
                List<OpenWorkbook> dirty = open.Where(w => !w.Unreadable && !w.Saved).ToList();

                if (unreadable.Count > 0)
                {
                    string names = string.Join("\n", unreadable.Select(w => " ・" + w.Name).ToArray());
                    var r = MessageBox.Show(
                        "Excelが入力中、またはメッセージを表示中のため、次のブックに保存していない変更があるか確認できません。\n\n" +
                        names + "\n\n" +
                        "Excelに戻り、セルの入力を確定（Enterキー）するか、表示中のメッセージを閉じてから、\n" +
                        "もう一度 Save してください。\n\n" +
                        "確認せずに、このまま Save を続けますか？\n" +
                        "（Excelに保存していない変更があっても、記録されません）\n\n" +
                        "[はい] このまま続ける  [いいえ] 中止してExcelに戻る",
                        "Excelの状態を確認できません",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                    if (r != DialogResult.Yes)
                    {
                        AppendLog("[案内] Save を中止しました。Excelでの操作を終えてから、もう一度 Save してください。");
                        return false;
                    }
                }

                if (dirty.Count > 0)
                {
                    string names = string.Join("\n", dirty.Select(w => " ・" + w.Name).ToArray());
                    var r = MessageBox.Show(
                        "次のExcelブックに、保存していない変更があります。\n\n" + names + "\n\n" +
                        "Save の前に、ツールから上書き保存しますか？\n\n" +
                        "[はい] 保存してから Save を続ける\n" +
                        "[いいえ] 保存せず、今ディスクにある状態で Save を続ける\n" +
                        "[キャンセル] Save を中止する\n\n" +
                        "※試しに書き換えただけの内容が残っている場合は、「いいえ」か「キャンセル」を選んでください。\n" +
                        "※何も編集していないのに表示される場合は、ブック内の再計算される関数（NOW など）が原因のことがあります。",
                        "Excelに保存していない変更があります",
                        MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);

                    if (r == DialogResult.Cancel)
                    {
                        AppendLog("[案内] Save を中止しました。");
                        return false;
                    }

                    if (r == DialogResult.Yes)
                    {
                        foreach (OpenWorkbook w in dirty)
                        {
                            string err;
                            if (!ExcelBridge.TrySave(w, out err))
                            {
                                AppendLog("[エラー] Excelブックを保存できませんでした: " + w.Name + " (" + err + ")");
                                MessageBox.Show(
                                    "Excelブックを保存できませんでした:\n" + w.Name + "\n\n" + err + "\n\n" +
                                    "Save を中止します。Excelで直接保存してから、もう一度 Save してください。",
                                    "保存できません", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                return false;
                            }
                            AppendLog("・Excelブックを保存しました: " + w.Name);
                        }
                    }
                    else
                    {
                        AppendLog("[案内] Excelで保存していない変更は記録されません（ディスク上の状態で Save します）。");
                    }
                }
                else if (open.Count == 0 && Directory.GetFiles(binDir, "~$*").Length > 0)
                {
                    AppendLog("[案内] Excelでブックが開かれています。ツールから保存状態を確認できなかったため、Ctrl+S で上書き保存してあることを確認してください。");
                }

                return true;
            }
            finally
            {
                ExcelBridge.Release(open);
            }
        }

        // ---------------------------------------------------------------------
        // 右クリックメニュー
        // ---------------------------------------------------------------------
        private void UpdateRegButtonText()
        {
            if (ContextMenuRegistrar.IsRegistered())
            {
                btnToggleReg.Text = "右クリックメニュー登録済み (解除する)";
            }
            else
            {
                btnToggleReg.Text = "右クリックメニューに登録する";
            }
            btnToggleReg.BackColor = BgWhite;
            btnToggleReg.ForeColor = FgBlack;
            ApplyResponsiveLayout();
        }

        private void ToggleContextMenuRegistration()
        {
            if (_busy) return;
            try
            {
                if (ContextMenuRegistrar.IsRegistered())
                {
                    ContextMenuRegistrar.Unregister();
                    AppendLog("右クリックメニューから「VBA Git 管理ツール」を解除しました。");
                }
                else
                {
                    ContextMenuRegistrar.Register(Application.ExecutablePath);
                    AppendLog("右クリックメニューに「VBA Git 管理ツールを開く」を登録しました！（管理者権限不要・ユーザー領域）");
                }
                UpdateRegButtonText();
            }
            catch (Exception ex)
            {
                MessageBox.Show("レジストリ操作中にエラーが発生しました:\n" + ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ---------------------------------------------------------------------
        // ヘルパー
        // ---------------------------------------------------------------------
        private void AppendLog(string text)
        {
            if (txtLog == null || txtLog.IsDisposed) return;
            if (txtLog.InvokeRequired)
            {
                try { txtLog.BeginInvoke(new Action<string>(AppendLog), text); } catch { }
                return;
            }
            txtLog.AppendText(text + Environment.NewLine);
        }

        private string PromptInput(string title, string prompt, string defaultVal)
        {
            using (Form f = new Form())
            {
                f.AutoScaleMode = AutoScaleMode.None;
                f.Font = this.Font;
                int fh = this.Font.Height;
                f.Text = title;
                int pw = Math.Max(540, fh * 30);
                int promptH = TextRenderer.MeasureText(prompt, f.Font, new Size(pw - 28, int.MaxValue), TextFormatFlags.WordBreak).Height;
                f.ClientSize = new Size(pw, Math.Max(Math.Max(195, fh * 11), promptH + fh * 6 + 24));
                f.StartPosition = FormStartPosition.CenterParent;
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.MaximizeBox = false;
                f.MinimizeBox = false;

                var tlp = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(14) };
                tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                tlp.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
                tlp.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                tlp.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                var lbl = new Label { Text = prompt, Dock = DockStyle.Fill, AutoSize = true };
                var txt = new TextBox { Text = defaultVal, Dock = DockStyle.Fill, Margin = new Padding(0, 6, 0, 10) };

                var pnlBtns = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Margin = new Padding(0) };
                var cancel = new Button { Text = "キャンセル", AutoSize = true, Padding = new Padding(10, 3, 10, 3), DialogResult = DialogResult.Cancel };
                var ok = new Button { Text = "OK", AutoSize = true, Padding = new Padding(16, 3, 16, 3), DialogResult = DialogResult.OK, Margin = new Padding(0, 0, 8, 0) };
                pnlBtns.Controls.Add(cancel);
                pnlBtns.Controls.Add(ok);

                tlp.Controls.Add(lbl, 0, 0);
                tlp.Controls.Add(txt, 0, 1);
                tlp.Controls.Add(pnlBtns, 0, 2);

                f.Controls.Add(tlp);
                f.AcceptButton = ok;
                f.CancelButton = cancel;

                return f.ShowDialog(this) == DialogResult.OK ? txt.Text : null;
            }
        }
    }

    // =========================================================================
    // ヘルプ
    // =========================================================================
    public class HelpForm : Form
    {
        public HelpForm()
        {
            this.AutoScaleMode = AutoScaleMode.None;
            this.Font = new Font("Yu Gothic UI", 9.5f, FontStyle.Regular);
            int fh = this.Font.Height;

            this.Text = "VBA Git 管理ツール - 使い方ガイド";
            this.ClientSize = new Size(Math.Max(720, fh * 40), Math.Max(560, fh * 31));
            this.MinimumSize = new Size(600, 450);
            this.StartPosition = FormStartPosition.CenterParent;

            var tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(10, 6) };

            tabs.TabPages.Add(CreateTab("1. 日常の開発サイクル", GetDailyGuideText()));
            tabs.TabPages.Add(CreateTab("2. 新規案件の立ち上げ", GetNewProjectGuideText()));
            tabs.TabPages.Add(CreateTab("3. やり直し・復元方法", GetRestoreGuideText()));
            tabs.TabPages.Add(CreateTab("4. ボタン機能一覧", GetReferenceGuideText()));

            var pnlBottom = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                AutoSize = true,
                BackColor = Color.FromArgb(245, 245, 245),
                Padding = new Padding(10, 8, 10, 8)
            };
            var btnClose = new Button { Text = "閉じる", AutoSize = true, Padding = new Padding(14, 4, 14, 4), BackColor = Color.White };
            btnClose.Click += (s, e) => this.Close();
            pnlBottom.Controls.Add(btnClose);

            this.Controls.Add(tabs);
            this.Controls.Add(pnlBottom);
        }

        private TabPage CreateTab(string title, string content)
        {
            var page = new TabPage(title) { Padding = new Padding(8), BackColor = Color.White };
            var txt = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                Font = new Font("Yu Gothic UI", 10f),
                Text = content
            };
            page.Controls.Add(txt);
            return page;
        }

        private string GetDailyGuideText()
        {
            return
                "【日々のコーディング時の基本ステップ】\r\n\r\n" +
                "1. binフォルダ内のExcelでマクロを編集し、上書き保存（Ctrl + S）する\r\n\r\n" +
                "2. 親フォルダ（または bin フォルダ内）を右クリック ＞「VBA Git 管理ツールを開く」\r\n\r\n" +
                "3.「コミットメモ」に修正内容を入力する\r\n" +
                "   ・メモの後ろには、自動で日時が付きます\r\n" +
                "   ・空欄のまま Save すると確認が表示されます（そのまま進むと「作業セーブ (日時)」で記録されます）\r\n\r\n" +
                "4. タイミングに合わせてボタンを押す\r\n" +
                "   ・PC内だけ（ローカル）に保存 → [Save (ローカル保存のみ)]\r\n" +
                "   ・GitHubにも送る（バックアップ） → [Save ＆ GitHub送信 (一括)]\r\n\r\n" +
                "※節目のSaveには、「タグ(任意)」欄に一言入れておくと、あとで探しやすくなります（例: 月次集計の完成）。\r\n" +
                "※初めて Save するときだけ、「記録者の登録」画面が表示されます（お名前を1度登録すれば次回から不要です）。\r\n" +
                "※Excelに保存していない変更が残っているときは、Save の前に「保存してから Save しますか？」と確認が出ます。\r\n" +
                "※抽出されたVBAコードを格納する src フォルダは、誤編集防止のため自動的に「隠しフォルダ」として保護されます。\r\n" +
                "※Save のたびに、binフォルダ内のExcelブック本体が backup フォルダへコピーされます。\r\n" +
                "   名前の末尾に Save の日時が付きます（例: 給油集計表_11.16_0902.xlsm ＝ 11月16日 9:02）。\r\n" +
                "   シートの内容まで昔の状態を取り出したいときに使います（詳しくは「3. やり直し・復元方法」）。\r\n\r\n" +
                "------------------------------------------------------------\r\n" +
                "【別のPCで作業を引き継ぐ時（GitHub利用時）】\r\n\r\n" +
                "1. 必ずExcelブックを閉じた状態にする\r\n" +
                "2. フォルダを右クリックしてツールを開き、[Pull (GitHub最新取得＋Excel反映)] を押す\r\n" +
                "3. GitHubから最新コードを取得し、binフォルダ内のExcelへ自動反映されます。\r\n" +
                "   （実行前に現在の状態が自動で退避されます）";
        }

        private string GetNewProjectGuideText()
        {
            return
                "【新しいVBA案件を始める時のステップ】\r\n\r\n" +
                "■ スタート地点について（ここが大切です）\r\n" +
                "  本ツールの基本の流れは、「まず手元のPCにリポジトリを作る → 必要になったらGitHubへ上げる」です。\r\n" +
                "  何から始めるかで、使うボタンが変わります。\r\n" +
                "  ・手元（ローカル）から始める …… [新規作成 (ローカル専用)] → 必要なら [GitHubに接続 (初回登録)]\r\n" +
                "  ・GitHubから始める（GitHub上にあるものを手元に取り込む）…… [新規クローン (GitHubから)]\r\n" +
                "  違いは「スタート地点が、手元か、GitHubか」だけです。\r\n\r\n" +
                "■ パターンA：手元のPC内だけで管理する（社外秘・単独開発など、最も一般的な使い方）\r\n" +
                "  1. 案件のフォルダを作りたい「親フォルダ」で右クリックして本ツールを開く\r\n" +
                "  2. [新規作成 (ローカル専用)] を押し、フォルダ名を入力する\r\n" +
                "  3. 新しいフォルダが作成され、自動的に切り替わります\r\n" +
                "     （標準の .gitignore と bin/.gitkeep も自動作成されます）\r\n" +
                "  4. 必要なら [監視除外設定 (.gitignore)] で除外設定を編集します\r\n" +
                "  5. 自動作成された bin フォルダにExcelファイルを入れ、[Save] を押せば初期登録完了です！\r\n\r\n" +
                "■ パターンB：手元で始めたものを、あとからGitHubへ上げる（バックアップや共有をしたくなった時）\r\n" +
                "  ※「手元のリポジトリが先にあり、それをGitHubへ上げる」場合です。\r\n" +
                "  1. GitHubで新しいリポジトリを作ります。このとき、次の3つは「すべてオフ（追加しない）」にして、\r\n" +
                "     必ず空のリポジトリを作ってください。\r\n" +
                "       ・Add a README file\r\n" +
                "       ・Add .gitignore\r\n" +
                "       ・Choose a license\r\n" +
                "     （これらを追加すると、GitHub側に履歴ができてしまい、手元の履歴と合わせられなくなります。\r\n" +
                "      READMEが1つあるだけでも「空ではない」と判定され、本ツールは何も変更せずに止めて、\r\n" +
                "      作り直すよう案内します）\r\n" +
                "  2. 作成後に表示されるURL（https://github.com/ユーザー名/リポジトリ名.git）をコピーします\r\n" +
                "  3. 本ツールで対象のフォルダを開き、[GitHubに接続 (初回登録)] を押してURLを貼り付けます\r\n" +
                "     （先に1回以上 [Save] して、履歴を作っておいてください）\r\n" +
                "  4. 確認のあと、手元の履歴がGitHubへ送信されます（初回は、サインイン用のウィンドウが開くことがあります）\r\n" +
                "  5. 以降は、[Save ＆ GitHub送信 (一括)] で、記録とGitHubへの送信を一度に行えます\r\n\r\n" +
                "■ パターンC：GitHubから始める（すでにGitHub上にあるリポジトリを、手元に取り込む）\r\n" +
                "  ※「スタート地点がGitHub」の場合です。こちらは、GitHub側にREADMEなどがあってもかまいません。\r\n" +
                "  1. 親フォルダで本ツールを開き、[新規クローン (GitHubから)] を押します\r\n" +
                "  2. GitHubの「Code」ボタンからコピーしたURLと、ローカルのフォルダ名を入力します\r\n" +
                "  3. フォルダが作成され、自動的に切り替わります\r\n" +
                "  4. 以降はパターンAの 4～5 と同じ手順です。\r\n\r\n" +
                "■ GitHubの接続先を変えたい時（リポジトリ名の変更・別の組織への移動など）\r\n" +
                "  [GitHub接続先変更] を押し、新しいURLを貼り付けます。\r\n" +
                "  ・新しい接続先が、空のリポジトリ、または今の履歴の続きであれば、変更して送信します。\r\n" +
                "  ・別の履歴が入っている場合は、何も変更せずに止めて案内します。\r\n" +
                "  ・古い接続先にあるデータは、そのまま残ります。";
        }

        private string GetRestoreGuideText()
        {
            return
                "【コードを壊してしまった・過去の状態に戻したい時】\r\n\r\n" +
                "※重要：復元系の操作を行う際は、必ず事前にExcelブックを閉じてください。\r\n" +
                "（開いたままだと安全装置が働き、警告ポップアップで自動停止します）\r\n\r\n" +
                "※復元・Pullの実行前に、現在の src と bin の内容が\r\n" +
                "  「backup\\restore_日時」へ自動退避されます（直近10回分を保持）。\r\n" +
                "  万一おかしくなった場合は、そこから手動で戻せます。\r\n\r\n" +
                "■ 過去の履歴で「具体的にどの行を変えたか」を確認したい時（差分表示）\r\n" +
                "  「過去の履歴一覧」の行をダブルクリックすると、そのSaveで変更されたVBAコードの差分が、\r\n" +
                "  左右に並んだ見やすい画面で既定のブラウザに開きます（ローカル専用でも利用できます）。\r\n\r\n" +
                "■ パターンA：昨日や先週など、特定の履歴・タグ時点に戻したい（最も使う復元）\r\n" +
                "  1.「過去の履歴一覧」から戻りたい行をクリックして選択します（タグを付けた行は「★ 文」と表示されます）。\r\n" +
                "     （行を選ぶと、一覧の下に「そのSaveで変わったモジュール」が表示されます。\r\n" +
                "      行末の〔3件〕は、変更されたモジュールの数です）\r\n" +
                "  2. [選択した履歴へ復元 (ローカル)] を押します（GitHub上の履歴を使う場合は [GitHub取得後]）。\r\n" +
                "  3. Excelを開いて動作を確認し、その状態を新しい最新版として確定させる場合は\r\n" +
                "     再度 [Save]（または GitHub送信）を押してください。\r\n\r\n" +
                "■ パターンB：さっきSaveした直前の状態にすぐ戻したい\r\n" +
                "  → [直前のSave状態へ戻す (ローカル)] を押します。\r\n" +
                "     最後に Save した時点のコードがExcelブックへ書き戻されます。\r\n\r\n" +
                "■ パターンC：シートの内容（データ・書式）を昔の状態に戻したい\r\n" +
                "  上記の復元で戻るのは「VBAコード」だけで、シートの内容は今のままです。\r\n" +
                "  シートの内容は、Save のたびに作られるブックのコピーから取り出します。\r\n" +
                "  1. [Excelブックのバックアップを開く] を押します（画面中ほどの「3.」のグループの、右下にあります）。\r\n" +
                "  2.「ブック名_月.日_時分」の名前で保存されたブックから、戻りたい日時のものを開きます。\r\n" +
                "     （例: 給油集計表_11.16_0902.xlsm は、11月16日 9:02 に Save したときのブックです。\r\n" +
                "      「過去の履歴」一覧のメモ末尾の日時 (2026/11/16 09:02) と見比べられます。\r\n" +
                "      ブックごとに最新10回分を保持します）\r\n" +
                "  3. 必要なシートやセルを、今のブックへコピーして貼り付けます。\r\n" +
                "  ※backup内のブックは、直接開いて上書き保存せず、コピーしてから開いてください。\r\n" +
                "  ※取り出したブックを bin に入れて使う場合、名前の末尾の「_月.日_時分」は残したままで構いません\r\n" +
                "    （次の Save のときに、新しい日時へ自動で付け替えられます）。\r\n\r\n" +
                "■ タグ（目印）を付けるタイミングと使い方\r\n" +
                "  日々の細かいSaveではなく、「月次集計の完成」「他部署への配布版」「大きな変更の前」など、\r\n" +
                "  後からすぐに見つけたい節目に、目印として付けます。文章は日本語で自由に書けます。\r\n" +
                "  （GitやGitHubでも「タグ」という同じ名前の機能です。GitHub上では「Tags」に表示されます）\r\n" +
                "  ・Save のときに「タグ(任意)」欄へ入力すると、そのSaveに付きます。\r\n" +
                "  ・後から付けるときは、履歴一覧から行を選び [選択履歴にタグ付与] を押して、文を入力します。\r\n" +
                "  ・タグを付けた履歴は、一覧で「★ 文」と表示されます。\r\n" +
                "  ・一覧の [タグだけ表示] にチェックすると、タグを付けた履歴だけを、古いものも含めて全部表示します。\r\n" +
                "  ・[Save ＆ GitHub送信 (一括)] を押すと、GitHub上にもタグが反映されます。\r\n\r\n" +
                "■ タグを削除したい時\r\n" +
                "  1. 履歴一覧から、タグを削除したい行を選びます。\r\n" +
                "  2. [選択履歴にタグ付与] を押し、表示された入力欄を「空欄のまま」[OK] を押します。\r\n" +
                "  3. 削除するタグの確認が出るので、よければ [はい] を押します。\r\n" +
                "  ※削除されるのは目印のタグだけで、履歴（VBAコードの記録）は消えません。\r\n" +
                "  ※その行に複数のタグが付いているときは、すべて削除されます。\r\n" +
                "  ※GitHubへ送信済みのタグは、GitHub側からも削除されます（通信できないときは確認が出ます）。\r\n\r\n" +
                "■ 古いコードの一部だけ取り出したい時（「この関数だけ昔のものを使いたい」）\r\n" +
                "  本ツールには、モジュールだけを部分的に戻す機能はありません。\r\n" +
                "  （一部だけ古いコードが混ざると、誰も動かしたことのない状態になり、原因が分かりにくくなるためです）\r\n" +
                "  代わりに、次の手順でVBAエディタからコピーします。\r\n" +
                "  1. まず、今の状態を [Save] して記録しておきます。\r\n" +
                "  2. 一覧から欲しいコードがある行を選び、[選択した履歴へ復元 (ローカル)] を押します。\r\n" +
                "  3. Excelを開き、VBAエディタ（Alt + F11）で、欲しいコードをコピーします。\r\n" +
                "  4. Excelを閉じてから、[直前のSave状態へ戻す (ローカル)] を押し、元の状態に戻します。\r\n" +
                "  5. Excelを開いて、コピーしたコードを必要な場所へ貼り付け、動作を確認してから [Save] します。\r\n" +
                "  ※手順1の Save を忘れると、手順4で戻る先がなくなります\r\n" +
                "    （その場合も、backup フォルダの restore_日時 に退避が残っています）。";
        }

        private string GetReferenceGuideText()
        {
            return
                "【各ボタンの機能と安全装置について】\r\n\r\n" +
                "・Save (ローカル保存のみ)\r\n" +
                "  bin内のExcelからVBAコードを抽出し、手元のPC（ローカルGit）に履歴を記録します。\r\n" +
                "  記録と同時に、Excelブック本体を backup フォルダへコピーします。\r\n\r\n" +
                "・Save ＆ GitHub送信 (一括)\r\n" +
                "  上のSaveに加えて、GitHubへの送信までを一度に行います。記録する変更がないときも、\r\n" +
                "  後から付けたタグなどを含めて、GitHubへ送信します。\r\n\r\n" +
                "・選択した履歴へ復元 (ローカル) / 直前のSave状態へ戻す (ローカル)\r\n" +
                "  手元のPCに記録された履歴から、指定時点（または直前）のVBAコードをExcelへ書き戻します。\r\n\r\n" +
                "・Pull / 選択した履歴へ復元 (GitHub取得後)\r\n" +
                "  GitHub上の最新変更や過去履歴を取得してExcelへ反映します。\r\n\r\n" +
                "・選択履歴にタグ付与 / タグだけ表示\r\n" +
                "  重要な節目の履歴に、日本語の文で目印（タグ）を付けます。一覧では「★ 文」と表示されます。\r\n" +
                "  [タグだけ表示] にチェックすると、タグを付けた履歴だけを、古いものも含めて全部表示します。\r\n" +
                "  タグを削除するときは、[選択履歴にタグ付与] を押して、入力欄を空欄のまま [OK] を押します。\r\n\r\n" +
                "・履歴一覧のダブルクリック（差分表示）\r\n" +
                "  行をダブルクリックすると、そのSaveで変更されたVBAコードの差分を左右並列（Split表示）で\r\n" +
                "  既定のブラウザに開きます（ローカル専用でも利用できます）。\r\n\r\n" +
                "・Excelブックのバックアップを開く\r\n" +
                "  Save時のブック本体のコピー（ブック名_月.日_時分.xlsm など）と、復元・Pull前の退避\r\n" +
                "  （restore_日時 フォルダ）を保存した backup フォルダを開きます。\r\n" +
                "  ※VBAコードの保存先（src フォルダ）ではありません。\r\n" +
                "  ブック本体はブックごとに最新10回分、退避は最新10回分を保持します。\r\n\r\n" +
                "・GitHubに接続 (初回登録)\r\n" +
                "  手元で作ったリポジトリを、GitHubへ初めて送信します（GitHub未接続のときだけ使えます）。\r\n" +
                "  GitHubで、README・.gitignore・ライセンスを追加しない「空のリポジトリ」を作り、そのURLを貼り付けます。\r\n" +
                "  （GitHubから始める [新規クローン] のときは、READMEなどがあってもかまいません）\r\n" +
                "  GitHub側にREADMEなどがあって空でない場合は、何も変更せずに止めて案内します。\r\n" +
                "  接続すると、[Save ＆ GitHub送信 (一括)] が使えるようになります。\r\n\r\n" +
                "・GitHub接続先変更\r\n" +
                "  GitHubの接続先URLを、別のリポジトリへ変更します（GitHub接続済みのときだけ使えます）。\r\n" +
                "  新しい接続先が、空のリポジトリ、または今の履歴の続きであるときだけ変更します。\r\n\r\n" +
                "・監視除外設定 (.gitignore)\r\n" +
                "  Gitの管理から外すファイルの設定（.gitignore）を、あとから追加・変更します。\r\n" +
                "  すでに管理対象になっているファイルを、管理から外すこともできます。\r\n\r\n" +
                "・Save前のExcel保存確認\r\n" +
                "  Excelに保存していない変更があるとき、Save の前に「保存してから Save しますか？」と確認します。\r\n" +
                "  Excelがセル入力中などで状態を確認できないときは、その旨を案内します\r\n" +
                "  （Enterキーで入力を確定してから、もう一度 Save してください）。\r\n\r\n" +
                "・履歴一覧の〔N件〕と、変更モジュールの表示\r\n" +
                "  各履歴で変更されたモジュール（標準モジュール・クラス・フォーム・シートなど）の数です。\r\n" +
                "  行を選ぶと、一覧の下に「変更／追加／削除」されたモジュール名が表示されます。\r\n\r\n" +
                "・親フォルダ自動補正 ＆ srcフォルダ隠し属性保護\r\n" +
                "  bin フォルダ内で起動しても1階層上の親フォルダを自動認識し、src フォルダは隠し属性で保護します。\r\n\r\n" +
                "・Excel使用中警告 ＆ 自動退避（安全装置）\r\n" +
                "  Excelが開いたままの復元を防止し、実行直前に backup フォルダへ自動バックアップします。";
        }
    }
}