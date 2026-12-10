using System;
using System.IO;
using System.IO.Compression;
using System.Threading;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed class ReviewImage
    {
        private readonly ReviewMediaStore media;
        private readonly ZipArchiveEntry entry;
        internal ReviewImage(ReviewMediaStore media, ZipArchiveEntry entry)
        {
            this.media = media;
            this.entry = entry;
        }

        public byte[] Read() { return media.Read(entry); }
    }

    // Entries share the original read handle. Word may still write or replace the
    // source; an image is never retrieved by reopening the path as a new package.
    internal sealed class ReviewMediaStore : IDisposable
    {
        private readonly Package package;
        private readonly string path;
        private readonly long length;
        private readonly DateTime writeTime;
        private readonly object gate = new object();
        private int closed;

        internal ReviewMediaStore(string path, long length, DateTime writeTime, Package package)
        {
            this.path = path;
            this.length = length;
            this.writeTime = writeTime;
            this.package = package;
        }

        private bool SameFileVersion()
        {
            var info = new FileInfo(path);
            return info.Exists && info.Length == length && info.LastWriteTimeUtc == writeTime;
        }

        internal byte[] Read(ZipArchiveEntry entry)
        {
            lock (gate)
            {
                if (Volatile.Read(ref closed) != 0) return null;
                try
                {
                    if (!SameFileVersion()) return null;
                    byte[] bytes = new byte[(int)entry.Length];
                    using (var source = entry.Open())
                    {
                        int offset = 0;
                        while (offset < bytes.Length)
                        {
                            if (Volatile.Read(ref closed) != 0) return null;
                            int n = source.Read(bytes, offset, Math.Min(65536, bytes.Length - offset));
                            if (n == 0) return null;
                            offset += n;
                        }
                    }
                    return Volatile.Read(ref closed) == 0 && SameFileVersion() ? bytes : null;
                }
                catch (InvalidDataException) { return null; }
                catch (IOException) { return null; }
                catch (UnauthorizedAccessException) { return null; }
            }
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref closed, 1) != 0) return;
            if (Monitor.TryEnter(gate))
            {
                try { package.Dispose(); } finally { Monitor.Exit(gate); }
            }
            else
            {
                // A background image read will stop at the next chunk. Never wait
                // for a slow file read on the QuickLook window's UI thread.
                ThreadPool.QueueUserWorkItem(_ => { lock (gate) package.Dispose(); });
            }
        }
    }
}
