using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Windows.Media.Imaging;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // Queue, subscribers and weak cache live on the WPF dispatcher. A worker receives
    // only the image source. Unloading a frame detaches it even during a slow read.
    internal sealed class ReviewImageLoader
    {
        private const int WorkerLimit = 2;
        private readonly Dictionary<ReviewImage, WeakReference> cache = new Dictionary<ReviewImage, WeakReference>();
        private readonly Dictionary<ReviewImage, Request> requests = new Dictionary<ReviewImage, Request>();
        private readonly LinkedList<Request> queue = new LinkedList<Request>();
        private int workers;

        private sealed class Request
        {
            internal ReviewImage Source;
            internal LinkedListNode<Request> Node;
            internal Action<BitmapSource> Ready;
        }

        internal Action Subscribe(ReviewImage source, Action<BitmapSource> ready)
        {
            WeakReference reference;
            if (cache.TryGetValue(source, out reference))
            {
                var image = reference.Target as BitmapSource;
                if (image != null)
                {
                    ready(image);
                    return null;
                }
                cache.Remove(source);
            }

            Request request;
            if (!requests.TryGetValue(source, out request))
            {
                request = new Request { Source = source };
                requests.Add(source, request);
                request.Node = queue.AddLast(request);
            }
            request.Ready += ready;
            if (workers < WorkerLimit && queue.Count > 0) ProcessQueue();
            return () =>
            {
                request.Ready -= ready;
                if (request.Ready != null || request.Node == null) return;
                queue.Remove(request.Node);
                request.Node = null;
                requests.Remove(source);
            };
        }

        private async void ProcessQueue()
        {
            workers++;
            try
            {
                while (queue.Count > 0)
                {
                    var request = queue.First.Value;
                    queue.RemoveFirst();
                    request.Node = null;
                    var source = request.Source;
                    BitmapSource image = null;
                    try { image = await Task.Run(() => ReviewBitmap.Decode(source.Read())); }
                    catch (Exception) { /* Keep the inline fallback and continue with the next image. */ }
                    requests.Remove(source);
                    var ready = request.Ready;
                    request.Ready = null;
                    if (image == null || ready == null) continue;
                    cache[source] = new WeakReference(image);
                    ready(image);
                }
            }
            finally { workers--; }
        }
    }
}
