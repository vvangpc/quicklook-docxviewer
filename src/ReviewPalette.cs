using System.Windows.Media;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal static class ReviewPalette
    {
        internal static readonly Brush Ink = ColorBrush(36, 43, 49);
        internal static readonly Brush Muted = ColorBrush(80, 93, 106);
        internal static readonly Brush Blue = ColorBrush(20, 77, 132);
        internal static readonly Brush Edit = ColorBrush(219, 237, 253);
        internal static readonly Brush Comment = ColorBrush(255, 240, 193);
        internal static readonly Brush Gold = ColorBrush(113, 78, 16);
        internal static readonly Brush Active = ColorBrush(29, 88, 146);
        internal static readonly Brush Line = ColorBrush(218, 223, 229);
        internal static readonly Brush Sidebar = ColorBrush(248, 249, 251);
        internal static readonly Brush Hover = ColorBrush(237, 240, 244);

        private static Brush ColorBrush(byte r, byte g, byte b)
        {
            var brush = new SolidColorBrush(Color.FromRgb(r, g, b));
            brush.Freeze();
            return brush;
        }
    }
}
