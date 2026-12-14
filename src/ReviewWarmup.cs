using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // Shared across the host's viewer instances. Never wait for speculative work.
    internal sealed class ReviewWarmup
    {
        private readonly CancellationTokenSource stop = new CancellationTokenSource();
        private int scheduled;

        internal void Schedule(Dispatcher dispatcher)
        {
            if (stop.IsCancellationRequested || Interlocked.Exchange(ref scheduled, 1) != 0) return;
            dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() =>
            {
                if (!stop.IsCancellationRequested) Task.Run((Action)Run, stop.Token);
            }));
        }

        internal void Cancel()
        {
            if (!stop.IsCancellationRequested) stop.Cancel();
        }

        private void Run()
        {
            try
            {
                PreviewTiming.Mark("warm-start");
                using (var book = ReadSample(stop.Token))
                {
                    if (!stop.IsCancellationRequested) new ReviewFilter().Apply(book);
                }
                PreviewTiming.Mark("warm-finished");
            }
            catch (OperationCanceledException) { }
            catch (Exception error)
            {
                // A host with no usable compression support must still load other viewers.
                Trace.TraceWarning("DOCX preview warm-up: {0}", error.Message);
            }
        }

        // Exercise the real probe, comments and edits without opening a file or creating WPF controls.
        internal static ReviewManuscript ReadSample(CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            using (var buffer = new MemoryStream())
            {
                using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, true))
                {
                    Write(zip, Package.MainPart, "<w:document xmlns:w='" + Package.W + "'><w:body><w:p>" +
                        "<w:commentRangeStart w:id='1'/><w:r><w:t>A</w:t></w:r><w:commentRangeEnd w:id='1'/>" +
                        "<w:del><w:r><w:delText>B</w:delText></w:r></w:del><w:ins><w:r><w:t>C</w:t></w:r></w:ins>" +
                        "</w:p></w:body></w:document>");
                    Write(zip, "word/comments.xml", "<w:comments xmlns:w='" + Package.W + "'>" +
                        "<w:comment w:id='1'><w:p><w:r><w:t>D</w:t></w:r></w:p></w:comment></w:comments>");
                }
                token.ThrowIfCancellationRequested();
                buffer.Position = 0;
                using (var package = new Package(buffer))
                {
                    if (!ReviewProbe.HasReviews(package)) throw new InvalidDataException("Missing sample review");
                    return ReviewReader.ReadPackage(package, null, token);
                }
            }
        }

        private static void Write(ZipArchive zip, string name, string text)
        {
            using (var writer = new StreamWriter(zip.CreateEntry(name).Open())) writer.Write(text);
        }
    }
}
