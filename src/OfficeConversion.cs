using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class OfficeConversion
    {
        private readonly string source, target, temp;
        private readonly bool word;
        private readonly OfficeSession session;
        private readonly object gate = new object();
        private readonly TaskCompletionSource<string> result =
            new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        private bool started;
        private enum Stage { None, Reserved, Saving }
        private Stage stage;
        private volatile string stopped;
        private Timer watchdog;

        public static string Target(string source)
        {
            bool doc = Path.GetExtension(source).Equals(".doc", StringComparison.OrdinalIgnoreCase);
            return Path.ChangeExtension(source, doc ? ".docx" : ".xlsx");
        }

        public OfficeConversion(string path)
        {
            source = Path.GetFullPath(path);
            target = Target(source);
            word = Path.GetExtension(target) == ".docx";
            temp = Path.Combine(Path.GetDirectoryName(source), "~$QL-" + Guid.NewGuid().ToString("N") + Path.GetExtension(target));
            session = new OfficeSession(word, Check);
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
            // Process queries, COM teardown and file cleanup stay off the UI thread.
            ThreadPool.QueueUserWorkItem(delegate
            {
                session.KillOwned();
                ReleaseStage(reservedOnly: true);
            });
        }

        private void Check()
        {
            if (stopped != null) throw new OperationCanceledException(stopped);
        }

        private static void Validate(string path, bool word)
        {
            using (var pkg = new Package(path))
            {
                var xml = pkg.Xml(word ? "word/document.xml" : "xl/workbook.xml", true);
                if (word ? xml.Name != Package.W + "document" || xml.Element(Package.W + "body") == null :
                    xml.Name != "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}workbook" ||
                    !xml.Descendants().Any(x => x.Name.LocalName == "sheet"))
                    throw new InvalidDataException("Office 输出的文档部件不完整。");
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

        private string Publish()
        {
            foreach (string path in Candidates(target))
            {
                // A successful move and its completion win together against cancellation.
                lock (gate)
                {
                    Check();
                    if (!TryMove(temp, path)) continue;
                    stage = Stage.None;
                    result.TrySetResult(path);
                    return path;
                }
            }
            throw new IOException("无法生成可用的目标文件名。");
        }

        private void BeginSave()
        {
            lock (gate)
            {
                Check();
                stage = Stage.Saving;
            }
        }

        private void ReleaseStage(bool reservedOnly)
        {
            lock (gate)
            {
                if (stage == Stage.None || (reservedOnly && stage != Stage.Reserved)) return;
                stage = Stage.None;
            }
            DeleteStage();
        }

        private void Run()
        {
            try
            {
                Check();
                StorageInfo.ValidateLegacyContainer(source, word);
                Check();
                using (File.Open(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    lock (gate) stage = Stage.Reserved;
                }
                // Cancellation can remove a placeholder even if COM activation hangs.
                // Once SaveAs starts, only this thread may remove the staged document.
                session.Convert(source, temp, BeginSave);
                Check();
                Validate(temp, word);
                Publish();
            }
            catch (Exception ex) { lock (gate) result.TrySetException(ex); }
            finally
            {
                watchdog.Dispose();
                try { session.Dispose(); }
                finally { ReleaseStage(reservedOnly: false); }
            }
        }

        private void DeleteStage()
        {
            for (int i = 0; i < 8; i++)
            {
                try { File.Delete(temp); return; }
                catch (IOException) { Thread.Sleep(125); }
                catch (UnauthorizedAccessException) { return; }
            }
        }
    }
}
