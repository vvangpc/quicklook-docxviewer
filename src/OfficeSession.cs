using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // COM objects stay on the conversion STA. Only the verified process is shared with cancellation.
    internal sealed class OfficeSession : IDisposable
    {
        private readonly bool word;
        private readonly string processName;
        private readonly Action check;
        private readonly object gate = new object();
        private Process owned;
        private DateTime start;

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);

        internal OfficeSession(bool word, Action check)
        {
            this.word = word;
            this.check = check;
            processName = word ? "WINWORD" : "EXCEL";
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
                    start = created;
                }
            }
            catch { process.Dispose(); throw; }

            // Cancellation may have run before Office returned a window handle.
            try { check(); }
            catch (OperationCanceledException) { KillOwned(); throw; }
        }

        internal void KillOwned()
        {
            lock (gate)
            {
                try
                {
                    if (owned != null && !owned.HasExited && owned.StartTime.ToUniversalTime() == start &&
                        owned.ProcessName.Equals(processName, StringComparison.OrdinalIgnoreCase))
                        owned.Kill();
                }
                catch (Exception ex) { Trace.WriteLine(ex.Message); }
            }
        }

        public void Dispose()
        {
            Process process;
            lock (gate) { process = owned; }
            if (process == null) return;
            try { if (!process.WaitForExit(1500)) KillOwned(); }
            catch (InvalidOperationException) { }
            catch (System.ComponentModel.Win32Exception ex) { Trace.WriteLine(ex.Message); }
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

        internal void Convert(string source, string temp, Action beginSave)
        {
            check();
            var existed = new HashSet<int>();
            foreach (var process in Process.GetProcessesByName(processName))
                using (process) existed.Add(process.Id);

            var before = DateTime.UtcNow;
            dynamic app = null, collection = null, file = null, probe = null;
            string phase = "启动专用 Office 实例";
            try
            {
                var type = Type.GetTypeFromProgID(word ? "Word.Application" : "Excel.Application", true);
                check();
                app = Activator.CreateInstance(type);
                if (word)
                {
                    collection = app.Documents;
                    if (collection.Count != 0 || (bool)app.Visible)
                        throw new InvalidOperationException("Word 实例已有窗口或文档。");
                    // Word needs a blank document to expose HWND. Add(Visible:false) creates no window.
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
                check();
                string noPassword = Guid.NewGuid().ToString("N").Substring(0, 15);
                if (word)
                {
                    app.DisplayAlerts = 0;
                    phase = "只读打开 Word 文档";
                    file = collection.Open(FileName: source, ConfirmConversions: false, ReadOnly: true,
                        AddToRecentFiles: false, PasswordDocument: noPassword, WritePasswordDocument: noPassword,
                        Visible: false, OpenAndRepair: false, NoEncodingDialog: true);
                    beginSave();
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
                    beginSave();
                    phase = "保存 XLSX";
                    file.SaveAs(Filename: temp, FileFormat: 51, AddToMru: false);
                }
            }
            catch (COMException ex) { throw new InvalidOperationException(phase + "失败：" + ex.Message, ex); }
            finally
            {
                try { if ((object)file != null) { if (word) file.Close(0); else file.Close(false); } }
                catch (COMException) { }
                try { if ((object)probe != null) probe.Close(0); }
                catch (COMException) { }
                try { if ((object)app != null && owned != null) { if (word) app.Quit(0); else app.Quit(); } }
                catch (COMException) { }
                Release((object)file);
                Release((object)probe);
                Release((object)collection);
                Release((object)app);
            }
        }
    }
}
