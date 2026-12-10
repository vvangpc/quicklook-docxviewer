using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Windows.Media.Imaging;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class ReviewBitmap
    {
        private static bool IsMetafile(byte[] data)
        {
            if (data.Length < 18) return false;
            if (BitConverter.ToUInt32(data, 0) == 0x9ac6cdd7) return true; // Placeable WMF
            if ((data[0] == 1 || data[0] == 2) && data[1] == 0 && BitConverter.ToUInt16(data, 2) == 9)
                return true; // Standard WMF
            return data.Length >= 44 && BitConverter.ToUInt32(data, 0) == 1 && BitConverter.ToUInt32(data, 40) == 0x464d4520;
        }

        internal static BitmapSource Decode(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0) return null;
            using (var stream = new MemoryStream(bytes, false))
            {
                if (!IsMetafile(bytes)) return Load(stream);
                using (var source = new Metafile(stream))
                {
                    double scale = Math.Min(2.0, Math.Min(1000.0 / Math.Max(1, source.Width), 1000.0 / Math.Max(1, source.Height)));
                    int width = Math.Max(1, (int)(source.Width * scale));
                    int height = Math.Max(1, (int)(source.Height * scale));
                    using (var bitmap = new Bitmap(width, height))
                    using (var encoded = new MemoryStream())
                    {
                        using (var graphics = Graphics.FromImage(bitmap))
                        {
                            graphics.Clear(Color.White);
                            graphics.DrawImage(source, 0, 0, width, height);
                        }
                        bitmap.Save(encoded, ImageFormat.Png);
                        encoded.Position = 0;
                        return Load(encoded);
                    }
                }
            }
        }

        private static BitmapSource Load(Stream stream)
        {
            var decoder = BitmapDecoder.Create(stream, BitmapCreateOptions.DelayCreation, BitmapCacheOption.None);
            var frame = decoder.Frames[0];
            int width = frame.PixelWidth;
            int height = frame.PixelHeight;
            stream.Position = 0;
            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            if (width >= height && width > 1000) bitmap.DecodePixelWidth = 1000;
            else if (height > 1000) bitmap.DecodePixelHeight = 1000;
            bitmap.StreamSource = stream;
            bitmap.EndInit();
            bitmap.Freeze();
            return bitmap;
        }
    }
}
