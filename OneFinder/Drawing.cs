using System;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace OneFinder
{
    /// <summary>系统图标字体（Windows 10 和 11 都自带）中用到的图标</summary>
    internal static class Glyphs
    {
        public const string FontName = "Segoe MDL2 Assets";
        public const string Page = "\uE7C3";
        public const string History = "\uE81C";
        public const string Close = "\uE711";
        public const string Pin = "\uE718";
        public const string Pinned = "\uE842";
        public const string Minimize = "\uE921";
        public const string Maximize = "\uE922";
        public const string Restore = "\uE923";
        public const string CloseWindow = "\uE8BB";
    }

    internal static class RoundedGraphics
    {
        public static GraphicsPath RoundedPath(RectangleF rect, float radius)
        {
            var path = new GraphicsPath();
            float d = Math.Min(radius * 2, Math.Min(rect.Width, rect.Height));
            if (d <= 0) { path.AddRectangle(rect); return path; }
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        public static void FillRounded(this Graphics g, Color color, RectangleF rect, float radius)
        {
            var (smoothing, offset) = (g.SmoothingMode, g.PixelOffsetMode);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half; // 直边落在整像素上，不发虚
            using (var path = RoundedPath(rect, radius))
            using (var brush = new SolidBrush(color))
                g.FillPath(brush, path);
            (g.SmoothingMode, g.PixelOffsetMode) = (smoothing, offset);
        }
    }
}
