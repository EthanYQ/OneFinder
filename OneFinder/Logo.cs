using System;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace OneFinder
{
    /// <summary>
    /// 标志：紫色圆角方块里一个白色放大镜，镜片中的黄线是“找到的那一处”，和结果列表的高亮同色。
    /// app.ico 也由这里画出（见 dev-note 的 tools/icon），改了样子要重新生成。
    /// </summary>
    internal static class LogoMark
    {
        /// <summary>专用强调色，只用于标志（镜片里的线、名称中的 Finder），见 specs/colors.md</summary>
        public static readonly Color Amber = Color.FromArgb(255, 214, 102);

        /// <param name="tile">标题栏本身就是紫色，不画方块，只把放大镜放大到占满</param>
        /// <param name="ink">画之前调整颜色，窗口不在前台时用来变淡</param>
        public static void Draw(Graphics g, RectangleF box, bool tile = true, Func<Color, Color>? ink = null)
        {
            var state = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.TranslateTransform(box.X, box.Y);
            float s = box.Width;
            Color Ink(Color color) => ink?.Invoke(color) ?? color;
            if (!tile)
            {
                s /= 0.70f;
                g.TranslateTransform(-s * 0.15f, -s * 0.15f);
            }

            if (tile)
            {
                using var shape = RoundedGraphics.RoundedPath(new RectangleF(0, 0, s, s), s * 0.235f);
                using var fill = new LinearGradientBrush(new RectangleF(-1, -1, s + 2, s + 2),
                    Color.FromArgb(158, 78, 152), Color.FromArgb(106, 42, 102), 60f);
                g.FillPath(fill, shape);
            }

            // 小图标里线条要相对粗一些，镜片里的文字太细看不清就不画
            bool small = s < 28;
            float stroke = s * (small ? 0.105f : 0.08f);
            float radius = s * (small ? 0.24f : 0.25f);
            float cx = s * 0.44f, cy = s * 0.44f;
            float edge = (radius + stroke * 0.3f) * 0.7071f;

            using (var handle = new Pen(Ink(Color.White), stroke * 1.45f) { StartCap = LineCap.Flat, EndCap = LineCap.Round })
                g.DrawLine(handle, cx + edge, cy + edge, s * 0.775f, s * 0.775f);
            using (var ring = new Pen(Ink(Color.White), stroke))
                g.DrawEllipse(ring, cx - radius, cy - radius, radius * 2, radius * 2);

            if (!small)
            {
                // 两行文字，左对齐，长短不一：只画一条会像“缩小”按钮上的减号
                float h = s * 0.068f, left = cx - s * 0.125f;
                Line(g, Ink(Amber), left, cy - h * 1.35f, s * 0.25f, h);
                Line(g, Color.FromArgb(190, Ink(Color.White)), left, cy + h * 0.55f, s * 0.15f, h);
            }
            g.Restore(state);
        }

        private static void Line(Graphics g, Color color, float x, float y, float width, float height)
        {
            if (height < 6) // 小图标：对齐到整像素，不发虚
                (x, y, width, height) = (MathF.Round(x), MathF.Round(y), MathF.Round(width), MathF.Max(2, MathF.Round(height)));
            using var path = RoundedGraphics.RoundedPath(new RectangleF(x, y, width, height), height > 2 ? height / 2 : 0);
            using var brush = new SolidBrush(color);
            g.FillPath(brush, path);
        }
    }
}
