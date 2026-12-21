using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class OfficeConverter
    {
        private readonly string source, target, temp, processName;
        private readonly bool word;
        private readonly object gate = new object();
        private readonly TaskCompletionSource<string> result =
            new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        private bool started;
        private volatile string stopped;
        private Timer watchdog;
        private Process owned;
        private DateTime ownedStart;

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);

        public static string Target(string source)
        {
            bool doc = Path.GetExtension(source).Equals(".doc", StringComparison.OrdinalIgnoreCase);
            return Path.ChangeExtension(source, doc ? ".docx" : ".xlsx");
        }

        public OfficeConverter(string path)
        {
            source = Path.GetFullPath(path);
            target = Target(source);
            word = Path.GetExtension(target) == ".docx";
            processName = word ? "WINWORD" : "EXCEL";
            temp = Path.Combine(Path.GetDirectoryName(source), "~$QL-" + Guid.NewGuid().ToString("N") + Path.GetExtension(target));
        }

        public Task<string> Start()
        {
            lock (gate)
            {
                if (started || result.Task.IsCompleted) return result.Task;
                started = true;
                try
                {
                    var thread = new Thread(Run) { IsBackground = true, Name = "PatentDocxViewer Office conversion" };
                    thread.SetApartmentState(ApartmentState.STA);
                    watchdog = new Timer(s => Stop("转换超过 30 秒，已取消。"), null, 30000, Timeout.Infinite);
                    thread.Start();
                }
                catch (Exception ex)
                {
                    if (watchdog != null) watchdog.Dispose();
                    result.TrySetException(ex);
                }
                return result.Task;
            }
        }

        public void Cancel() { Stop("已取消转换。"); }

        private void Stop(string reason)
        {
            lock (gate)
            {
                if (result.Task.IsCompleted) return;
                stopped = reason;
                result.TrySetException(new OperationCanceledException(reason));
            }
            ThreadPool.QueueUserWorkItem(delegate { KillOwned(); });
        }

        private void Check()
        {
            if (stopped != null) throw new OperationCanceledException(stopped);
        }

        private void Identify(int hwnd, HashSet<int> existed, DateTime before)
        {
            int pid;
            if (GetWindowThreadProcessId(new IntPtr(hwnd), out pid) == 0 || pid <= 0 || existed.Contains(pid))
                throw new InvalidOperationException("无法确认 Office 实例归属。");

            var process = Process.GetProcessById(pid);
            try
            {
                DateTime created = process.StartTime.ToUniversalTime();
                if (created < before || !process.ProcessName.Equals(processName, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("无法确认 Office 实例归属。");
                lock (gate)
                {
                    owned = process;
                    ownedStart = created;
                }
            }
            catch { process.Dispose(); throw; }

            try { Check(); }
            catch (OperationCanceledException) { KillOwned(); throw; }
        }

        private void KillOwned()
        {
            lock (gate)
            {
                try
                {
                    if (owned != null && !owned.HasExited && owned.StartTime.ToUniversalTime() == ownedStart &&
                        owned.ProcessName.Equals(processName, StringComparison.OrdinalIgnoreCase))
                        owned.Kill();
                }
                catch { }
            }
        }

        private void DisposeOwned()
        {
            Process process;
            lock (gate) { process = owned; }
            if (process == null) return;
            try { if (!process.WaitForExit(1500)) KillOwned(); }
            catch { }
            finally
            {
                lock (gate)
                {
                    owned = null;
                    process.Dispose();
                }
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }

        private void ConvertViaCom()
        {
            Check();
            var existed = new HashSet<int>();
            foreach (var process in Process.GetProcessesByName(processName))
                using (process) existed.Add(process.Id);

            var before = DateTime.UtcNow;
            dynamic app = null, collection = null, file = null, probe = null;
            string phase = "启动专用 Office 实例";
            try
            {
                var type = Type.GetTypeFromProgID(word ? "Word.Application" : "Excel.Application", true);
                Check();
                app = Activator.CreateInstance(type);
                if (word)
                {
                    collection = app.Documents;
                    if (collection.Count != 0 || (bool)app.Visible)
                        throw new InvalidOperationException("Word 实例已有窗口或文档。");
                    phase = "识别专用 Word 窗口";
                    probe = collection.Add();
                    dynamic windows = probe.Windows, window = null;
                    try
                    {
                        window = windows[1];
                        Identify((int)window.Hwnd, existed, before);
                    }
                    finally { Release((object)window); Release((object)windows); }
                }
                else
                {
                    Identify((int)app.Hwnd, existed, before);
                    collection = app.Workbooks;
                }

                phase = "设置只读转换环境";
                app.AutomationSecurity = 3;
                app.Visible = false;
                Check();
                string noPassword = Guid.NewGuid().ToString("N").Substring(0, 15);
                if (word)
                {
                    app.DisplayAlerts = 0;
                    phase = "只读打开 Word 文档";
                    file = collection.Open(FileName: source, ConfirmConversions: false, ReadOnly: true,
                        AddToRecentFiles: false, PasswordDocument: noPassword, WritePasswordDocument: noPassword,
                        Visible: false, OpenAndRepair: false, NoEncodingDialog: true);
                    Check();
                    phase = "保存 DOCX";
                    file.SaveAs2(FileName: temp, FileFormat: 12, AddToRecentFiles: false);
                }
                else
                {
                    app.DisplayAlerts = false;
                    app.EnableEvents = false;
                    app.AskToUpdateLinks = false;
                    phase = "只读打开 XLS";
                    file = collection.Open(Filename: source, UpdateLinks: 0, ReadOnly: true, Password: noPassword,
                        WriteResPassword: noPassword, IgnoreReadOnlyRecommended: true, Notify: false,
                        AddToMru: false, CorruptLoad: 0);
                    Check();
                    phase = "保存 XLSX";
                    file.SaveAs(Filename: temp, FileFormat: 51, AddToMru: false);
                }
            }
            catch (COMException ex) { throw new InvalidOperationException(phase + "失败：" + ex.Message, ex); }
            finally
            {
                try { if ((object)file != null) { if (word) file.Close(0); else file.Close(false); } }
                catch { }
                try { if ((object)probe != null) probe.Close(0); }
                catch { }
                try { if ((object)app != null && owned != null) { if (word) app.Quit(0); else app.Quit(); } }
                catch { }
                Release((object)file);
                Release((object)probe);
                Release((object)collection);
                Release((object)app);
            }
        }

        private static IEnumerable<string> Candidates(string target)
        {
            yield return target;
            string dir = Path.GetDirectoryName(target);
            string stem = Path.GetFileNameWithoutExtension(target) + "_已转换";
            string ext = Path.GetExtension(target);
            yield return Path.Combine(dir, stem + ext);
            for (int i = 2; ; i++) yield return Path.Combine(dir, stem + " (" + i + ")" + ext);
        }

        private static bool TryMove(string temp, string path)
        {
            try { File.Move(temp, path); return true; }
            catch (IOException ex)
            {
                int code = ex.HResult & 65535;
                if (code != 80 && code != 183) throw;
                return false;
            }
        }

        private void Publish()
        {
            foreach (string path in Candidates(target))
            {
                lock (gate)
                {
                    Check();
                    if (!TryMove(temp, path)) continue;
                    result.TrySetResult(path);
                    return;
                }
            }
            throw new IOException("无法生成可用的目标文件名。");
        }

        private void Run()
        {
            try
            {
                Check();
                if (new FileInfo(source).Length == 0) throw new InvalidDataException("源文件为空。");
                ConvertViaCom();
                Check();
                Publish();
            }
            catch (Exception ex) { lock (gate) result.TrySetException(ex); }
            finally
            {
                watchdog.Dispose();
                DisposeOwned();
                DeleteTemp();
            }
        }

        private void DeleteTemp()
        {
            for (int i = 0; i < 4; i++)
            {
                try
                {
                    if (File.Exists(temp)) File.Delete(temp);
                    return;
                }
                catch (IOException) { Thread.Sleep(100); }
                catch (UnauthorizedAccessException) { return; }
            }
        }
    }
}
