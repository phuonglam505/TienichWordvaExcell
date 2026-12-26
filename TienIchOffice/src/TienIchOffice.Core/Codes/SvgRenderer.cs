using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using System.Xml;

namespace TienIchOffice.Core.Codes
{
    /// <summary>
    /// Lightweight, zero-dependency GDI+ SVG renderer supporting the validated SVG subset
    /// returned by VietQR (svg, g, rect, path [all commands incl. A/Q/C], circle, ellipse, line, polyline, polygon, text, embedded base64 image).
    /// </summary>
    public static class SvgRenderer
    {
        public static Bitmap RenderToBitmap(byte[] svgBytes, float scale = 1f)
        {
            if (scale <= 0f) scale = 1f;
            var doc = new XmlDocument { XmlResolver = null };
            using (var ms = new MemoryStream(svgBytes))
            using (var reader = XmlReader.Create(ms, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = 10000000
            }))
            {
                doc.Load(reader);
            }

            XmlElement root = doc.DocumentElement;
            if (root == null) throw new IOException("SVG trống.");

            float width = ParseLength(root.GetAttribute("width"), 540f);
            float height = ParseLength(root.GetAttribute("height"), 540f);
            float vbX = 0, vbY = 0, vbW = width, vbH = height;

            string viewBox = root.GetAttribute("viewBox");
            if (!string.IsNullOrWhiteSpace(viewBox))
            {
                var nums = ParseNumbers(viewBox);
                if (nums.Count == 4 && nums[2] > 0 && nums[3] > 0)
                {
                    vbX = nums[0]; vbY = nums[1]; vbW = nums[2]; vbH = nums[3];
                }
            }

            int bmpW = Math.Max(1, Math.Min(4096, (int)Math.Round(width * scale)));
            int bmpH = Math.Max(1, Math.Min(4096, (int)Math.Round(height * scale)));

            var bmp = new Bitmap(bmpW, bmpH, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

                g.ScaleTransform(bmpW / vbW, bmpH / vbH);
                if (vbX != 0 || vbY != 0) g.TranslateTransform(-vbX, -vbY);

                var rootStyle = new RenderStyle
                {
                    Fill = "#000000",
                    Stroke = "none",
                    StrokeWidth = 1f,
                    FontFamily = "Arial",
                    FontSize = 16f,
                    FontWeight = "normal",
                    TextAnchor = "start"
                };

                RenderElement(g, root, rootStyle);
            }
            return bmp;
        }

        public static byte[] RenderToPngBytes(byte[] svgBytes, float scale = 2f)
        {
            using (var bmp = RenderToBitmap(svgBytes, scale))
            using (var ms = new MemoryStream())
            {
                bmp.Save(ms, ImageFormat.Png);
                return ms.ToArray();
            }
        }

        sealed class RenderStyle
        {
            public string Fill;
            public string Stroke;
            public float StrokeWidth;
            public string FontFamily;
            public float FontSize;
            public string FontWeight;
            public string TextAnchor;

            public RenderStyle Inherit(XmlElement el)
            {
                var s = (RenderStyle)MemberwiseClone();
                string styleAttr = el.GetAttribute("style");
                if (!string.IsNullOrWhiteSpace(styleAttr))
                {
                    foreach (string part in styleAttr.Split(';'))
                    {
                        int colon = part.IndexOf(':');
                        if (colon <= 0) continue;
                        string k = part.Substring(0, colon).Trim().ToLowerInvariant();
                        string v = part.Substring(colon + 1).Trim();
                        ApplyProp(s, k, v);
                    }
                }
                ApplyProp(s, "fill", el.GetAttribute("fill"));
                ApplyProp(s, "stroke", el.GetAttribute("stroke"));
                ApplyProp(s, "stroke-width", el.GetAttribute("stroke-width"));
                ApplyProp(s, "font-family", el.GetAttribute("font-family"));
                ApplyProp(s, "font-size", el.GetAttribute("font-size"));
                ApplyProp(s, "font-weight", el.GetAttribute("font-weight"));
                ApplyProp(s, "text-anchor", el.GetAttribute("text-anchor"));
                return s;
            }

            static void ApplyProp(RenderStyle s, string key, string val)
            {
                if (string.IsNullOrWhiteSpace(val)) return;
                switch (key)
                {
                    case "fill": s.Fill = val; break;
                    case "stroke": s.Stroke = val; break;
                    case "stroke-width": s.StrokeWidth = ParseLength(val, s.StrokeWidth); break;
                    case "font-family": s.FontFamily = val.Split(',')[0].Trim(' ', '\'', '"'); break;
                    case "font-size": s.FontSize = ParseLength(val, s.FontSize); break;
                    case "font-weight": s.FontWeight = val.ToLowerInvariant(); break;
                    case "text-anchor": s.TextAnchor = val.ToLowerInvariant(); break;
                }
            }
        }

        static void RenderElement(Graphics g, XmlElement el, RenderStyle parentStyle)
        {
            string tag = el.LocalName;
            if (tag == "defs" || tag == "title" || tag == "desc" || tag == "clipPath") return;

            var style = parentStyle.Inherit(el);
            var saved = g.Save();
            try
            {
                string transform = el.GetAttribute("transform");
                if (!string.IsNullOrWhiteSpace(transform))
                    ApplyTransforms(g, transform);

                string shapeRendering = el.GetAttribute("shape-rendering");
                if (string.Equals(shapeRendering, "crispEdges", StringComparison.OrdinalIgnoreCase))
                    g.SmoothingMode = SmoothingMode.None;

                switch (tag)
                {
                    case "svg":
                    case "g":
                        foreach (XmlNode child in el.ChildNodes)
                            if (child is XmlElement childEl) RenderElement(g, childEl, style);
                        break;

                    case "rect":
                        DrawRect(g, el, style);
                        break;

                    case "circle":
                        DrawCircle(g, el, style);
                        break;

                    case "ellipse":
                        DrawEllipse(g, el, style);
                        break;

                    case "line":
                        DrawLine(g, el, style);
                        break;

                    case "polyline":
                    case "polygon":
                        DrawPoly(g, el, style, closed: tag == "polygon");
                        break;

                    case "path":
                        DrawPath(g, el, style);
                        break;

                    case "text":
                        DrawText(g, el, style);
                        break;

                    case "image":
                        DrawEmbeddedImage(g, el);
                        break;
                }
            }
            finally
            {
                g.Restore(saved);
            }
        }

        static void DrawRect(Graphics g, XmlElement el, RenderStyle style)
        {
            float x = ParseLength(el.GetAttribute("x"), 0f);
            float y = ParseLength(el.GetAttribute("y"), 0f);
            float w = ParseLength(el.GetAttribute("width"), 0f);
            float h = ParseLength(el.GetAttribute("height"), 0f);
            if (w <= 0 || h <= 0) return;

            if (TryParseColor(style.Fill, out Color fill))
                using (var brush = new SolidBrush(fill)) g.FillRectangle(brush, x, y, w, h);
            if (TryParseColor(style.Stroke, out Color stroke))
                using (var pen = new Pen(stroke, style.StrokeWidth)) g.DrawRectangle(pen, x, y, w, h);
        }

        static void DrawCircle(Graphics g, XmlElement el, RenderStyle style)
        {
            float cx = ParseLength(el.GetAttribute("cx"), 0f);
            float cy = ParseLength(el.GetAttribute("cy"), 0f);
            float r = ParseLength(el.GetAttribute("r"), 0f);
            if (r <= 0) return;
            if (TryParseColor(style.Fill, out Color fill))
                using (var brush = new SolidBrush(fill)) g.FillEllipse(brush, cx - r, cy - r, r * 2, r * 2);
            if (TryParseColor(style.Stroke, out Color stroke))
                using (var pen = new Pen(stroke, style.StrokeWidth)) g.DrawEllipse(pen, cx - r, cy - r, r * 2, r * 2);
        }

        static void DrawEllipse(Graphics g, XmlElement el, RenderStyle style)
        {
            float cx = ParseLength(el.GetAttribute("cx"), 0f);
            float cy = ParseLength(el.GetAttribute("cy"), 0f);
            float rx = ParseLength(el.GetAttribute("rx"), 0f);
            float ry = ParseLength(el.GetAttribute("ry"), 0f);
            if (rx <= 0 || ry <= 0) return;
            if (TryParseColor(style.Fill, out Color fill))
                using (var brush = new SolidBrush(fill)) g.FillEllipse(brush, cx - rx, cy - ry, rx * 2, ry * 2);
            if (TryParseColor(style.Stroke, out Color stroke))
                using (var pen = new Pen(stroke, style.StrokeWidth)) g.DrawEllipse(pen, cx - rx, cy - ry, rx * 2, ry * 2);
        }

        static void DrawLine(Graphics g, XmlElement el, RenderStyle style)
        {
            float x1 = ParseLength(el.GetAttribute("x1"), 0f);
            float y1 = ParseLength(el.GetAttribute("y1"), 0f);
            float x2 = ParseLength(el.GetAttribute("x2"), 0f);
            float y2 = ParseLength(el.GetAttribute("y2"), 0f);
            if (TryParseColor(style.Stroke, out Color stroke))
                using (var pen = new Pen(stroke, style.StrokeWidth)) g.DrawLine(pen, x1, y1, x2, y2);
        }

        static void DrawPoly(Graphics g, XmlElement el, RenderStyle style, bool closed)
        {
            var nums = ParseNumbers(el.GetAttribute("points"));
            if (nums.Count < 4) return;
            var pts = new PointF[nums.Count / 2];
            for (int i = 0; i < pts.Length; i++) pts[i] = new PointF(nums[i * 2], nums[i * 2 + 1]);

            using (var path = new GraphicsPath())
            {
                if (closed) path.AddPolygon(pts);
                else path.AddLines(pts);
                PaintPath(g, path, style);
            }
        }

        static void DrawPath(Graphics g, XmlElement el, RenderStyle style)
        {
            string d = el.GetAttribute("d");
            if (string.IsNullOrWhiteSpace(d)) return;

            var fillMode = string.Equals(el.GetAttribute("fill-rule"), "evenodd", StringComparison.OrdinalIgnoreCase)
                ? FillMode.Alternate : FillMode.Winding;

            using (var path = ParseSvgPath(d, fillMode))
            {
                PaintPath(g, path, style);
            }
        }

        static void PaintPath(Graphics g, GraphicsPath path, RenderStyle style)
        {
            if (path.PointCount == 0) return;
            if (TryParseColor(style.Fill, out Color fill))
                using (var brush = new SolidBrush(fill)) g.FillPath(brush, path);
            if (TryParseColor(style.Stroke, out Color stroke))
                using (var pen = new Pen(stroke, style.StrokeWidth)) g.DrawPath(pen, path);
        }

        static void DrawText(Graphics g, XmlElement el, RenderStyle style)
        {
            string text = el.InnerText;
            if (string.IsNullOrEmpty(text)) return;
            if (!TryParseColor(style.Fill, out Color fill)) return;

            float x = ParseLength(el.GetAttribute("x"), 0f);
            float y = ParseLength(el.GetAttribute("y"), 0f);
            var fontStyle = (style.FontWeight == "bold" || style.FontWeight == "700" || style.FontWeight == "600")
                ? FontStyle.Bold : FontStyle.Regular;

            using (var font = new Font(string.IsNullOrEmpty(style.FontFamily) ? "Arial" : style.FontFamily, Math.Max(4f, style.FontSize), fontStyle, GraphicsUnit.Pixel))
            using (var brush = new SolidBrush(fill))
            using (var sf = new StringFormat(StringFormat.GenericTypographic))
            {
                sf.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces;
                float ascent = font.FontFamily.GetCellAscent(fontStyle) * font.Size / font.FontFamily.GetEmHeight(fontStyle);
                SizeF size = g.MeasureString(text, font, PointF.Empty, sf);
                float drawX = x;
                if (style.TextAnchor == "middle") drawX -= size.Width / 2f;
                else if (style.TextAnchor == "end") drawX -= size.Width;
                g.DrawString(text, font, brush, drawX, y - ascent, sf);
            }
        }

        static void DrawEmbeddedImage(Graphics g, XmlElement el)
        {
            string href = el.GetAttribute("href");
            if (string.IsNullOrEmpty(href)) href = el.GetAttribute("href", "http://www.w3.org/1999/xlink");
            if (string.IsNullOrEmpty(href)) return;
            int comma = href.IndexOf(',');
            if (comma < 0) return;
            byte[] raw = Convert.FromBase64String(href.Substring(comma + 1));
            float x = ParseLength(el.GetAttribute("x"), 0f);
            float y = ParseLength(el.GetAttribute("y"), 0f);
            float w = ParseLength(el.GetAttribute("width"), 0f);
            float h = ParseLength(el.GetAttribute("height"), 0f);
            using (var ms = new MemoryStream(raw))
            using (var img = Image.FromStream(ms))
            {
                if (w <= 0) w = img.Width;
                if (h <= 0) h = img.Height;
                g.DrawImage(img, x, y, w, h);
            }
        }

        static void ApplyTransforms(Graphics g, string transform)
        {
            foreach (Match m in Regex.Matches(transform, @"([a-zA-Z]+)\s*\(([^)]*)\)"))
            {
                string fn = m.Groups[1].Value.ToLowerInvariant();
                var n = ParseNumbers(m.Groups[2].Value);
                if (fn == "translate" && n.Count >= 1)
                {
                    g.TranslateTransform(n[0], n.Count >= 2 ? n[1] : 0f);
                }
                else if (fn == "scale" && n.Count >= 1)
                {
                    g.ScaleTransform(n[0], n.Count >= 2 ? n[1] : n[0]);
                }
                else if (fn == "rotate" && n.Count >= 1)
                {
                    if (n.Count >= 3)
                    {
                        g.TranslateTransform(n[1], n[2]);
                        g.RotateTransform(n[0]);
                        g.TranslateTransform(-n[1], -n[2]);
                    }
                    else g.RotateTransform(n[0]);
                }
                else if (fn == "matrix" && n.Count == 6)
                {
                    using (var mat = new Matrix(n[0], n[1], n[2], n[3], n[4], n[5]))
                        g.MultiplyTransform(mat);
                }
            }
        }

        static GraphicsPath ParseSvgPath(string d, FillMode fillMode)
        {
            var path = new GraphicsPath(fillMode);
            int i = 0, len = d.Length;
            char cmd = '\0';
            float cx = 0, cy = 0, sx = 0, sy = 0;
            float lastCtrlX = 0, lastCtrlY = 0;
            char lastCmd = '\0';

            while (i < len)
            {
                SkipSeparators(d, ref i);
                if (i >= len) break;

                if (char.IsLetter(d[i]))
                {
                    cmd = d[i++];
                }
                else if (cmd == '\0')
                {
                    break;
                }

                switch (cmd)
                {
                    case 'M':
                    case 'm':
                    {
                        float x = ReadFloat(d, ref i);
                        float y = ReadFloat(d, ref i);
                        if (cmd == 'm') { x += cx; y += cy; }
                        path.StartFigure();
                        cx = sx = x; cy = sy = y;
                        lastCmd = cmd;
                        cmd = cmd == 'M' ? 'L' : 'l';
                        break;
                    }
                    case 'L':
                    case 'l':
                    {
                        float x = ReadFloat(d, ref i);
                        float y = ReadFloat(d, ref i);
                        if (cmd == 'l') { x += cx; y += cy; }
                        path.AddLine(cx, cy, x, y);
                        cx = x; cy = y;
                        lastCmd = cmd;
                        break;
                    }
                    case 'H':
                    case 'h':
                    {
                        float x = ReadFloat(d, ref i);
                        if (cmd == 'h') x += cx;
                        path.AddLine(cx, cy, x, cy);
                        cx = x;
                        lastCmd = cmd;
                        break;
                    }
                    case 'V':
                    case 'v':
                    {
                        float y = ReadFloat(d, ref i);
                        if (cmd == 'v') y += cy;
                        path.AddLine(cx, cy, cx, y);
                        cy = y;
                        lastCmd = cmd;
                        break;
                    }
                    case 'C':
                    case 'c':
                    {
                        float x1 = ReadFloat(d, ref i), y1 = ReadFloat(d, ref i);
                        float x2 = ReadFloat(d, ref i), y2 = ReadFloat(d, ref i);
                        float x = ReadFloat(d, ref i), y = ReadFloat(d, ref i);
                        if (cmd == 'c') { x1 += cx; y1 += cy; x2 += cx; y2 += cy; x += cx; y += cy; }
                        path.AddBezier(cx, cy, x1, y1, x2, y2, x, y);
                        lastCtrlX = x2; lastCtrlY = y2;
                        cx = x; cy = y;
                        lastCmd = cmd;
                        break;
                    }
                    case 'S':
                    case 's':
                    {
                        float x1 = (lastCmd == 'C' || lastCmd == 'c' || lastCmd == 'S' || lastCmd == 's') ? 2 * cx - lastCtrlX : cx;
                        float y1 = (lastCmd == 'C' || lastCmd == 'c' || lastCmd == 'S' || lastCmd == 's') ? 2 * cy - lastCtrlY : cy;
                        float x2 = ReadFloat(d, ref i), y2 = ReadFloat(d, ref i);
                        float x = ReadFloat(d, ref i), y = ReadFloat(d, ref i);
                        if (cmd == 's') { x2 += cx; y2 += cy; x += cx; y += cy; }
                        path.AddBezier(cx, cy, x1, y1, x2, y2, x, y);
                        lastCtrlX = x2; lastCtrlY = y2;
                        cx = x; cy = y;
                        lastCmd = cmd;
                        break;
                    }
                    case 'Q':
                    case 'q':
                    {
                        float qx = ReadFloat(d, ref i), qy = ReadFloat(d, ref i);
                        float x = ReadFloat(d, ref i), y = ReadFloat(d, ref i);
                        if (cmd == 'q') { qx += cx; qy += cy; x += cx; y += cy; }
                        float c1x = cx + (2f / 3f) * (qx - cx), c1y = cy + (2f / 3f) * (qy - cy);
                        float c2x = x + (2f / 3f) * (qx - x), c2y = y + (2f / 3f) * (qy - y);
                        path.AddBezier(cx, cy, c1x, c1y, c2x, c2y, x, y);
                        lastCtrlX = qx; lastCtrlY = qy;
                        cx = x; cy = y;
                        lastCmd = cmd;
                        break;
                    }
                    case 'T':
                    case 't':
                    {
                        float qx = (lastCmd == 'Q' || lastCmd == 'q' || lastCmd == 'T' || lastCmd == 't') ? 2 * cx - lastCtrlX : cx;
                        float qy = (lastCmd == 'Q' || lastCmd == 'q' || lastCmd == 'T' || lastCmd == 't') ? 2 * cy - lastCtrlY : cy;
                        float x = ReadFloat(d, ref i), y = ReadFloat(d, ref i);
                        if (cmd == 't') { x += cx; y += cy; }
                        float c1x = cx + (2f / 3f) * (qx - cx), c1y = cy + (2f / 3f) * (qy - cy);
                        float c2x = x + (2f / 3f) * (qx - x), c2y = y + (2f / 3f) * (qy - y);
                        path.AddBezier(cx, cy, c1x, c1y, c2x, c2y, x, y);
                        lastCtrlX = qx; lastCtrlY = qy;
                        cx = x; cy = y;
                        lastCmd = cmd;
                        break;
                    }
                    case 'A':
                    case 'a':
                    {
                        float rx = ReadFloat(d, ref i), ry = ReadFloat(d, ref i);
                        float xAxisRot = ReadFloat(d, ref i);
                        bool largeArc = ReadFlag(d, ref i);
                        bool sweep = ReadFlag(d, ref i);
                        float x = ReadFloat(d, ref i), y = ReadFloat(d, ref i);
                        if (cmd == 'a') { x += cx; y += cy; }
                        AddEllipticalArc(path, cx, cy, rx, ry, xAxisRot, largeArc, sweep, x, y);
                        cx = x; cy = y;
                        lastCmd = cmd;
                        break;
                    }
                    case 'Z':
                    case 'z':
                    {
                        path.CloseFigure();
                        cx = sx; cy = sy;
                        lastCmd = cmd;
                        cmd = '\0';
                        break;
                    }
                    default:
                        i++;
                        break;
                }
            }
            return path;
        }

        static void AddEllipticalArc(GraphicsPath path, double x0, double y0, double rx, double ry, double angleDeg, bool largeArc, bool sweep, double x, double y)
        {
            if (Math.Abs(x0 - x) < 1e-6 && Math.Abs(y0 - y) < 1e-6) return;
            rx = Math.Abs(rx); ry = Math.Abs(ry);
            if (rx < 1e-6 || ry < 1e-6) { path.AddLine((float)x0, (float)y0, (float)x, (float)y); return; }

            double phi = angleDeg * Math.PI / 180.0;
            double cosPhi = Math.Cos(phi), sinPhi = Math.Sin(phi);
            double dx2 = (x0 - x) / 2.0, dy2 = (y0 - y) / 2.0;
            double x1p = cosPhi * dx2 + sinPhi * dy2;
            double y1p = -sinPhi * dx2 + cosPhi * dy2;

            double rxSq = rx * rx, rySq = ry * ry, x1pSq = x1p * x1p, y1pSq = y1p * y1p;
            double lambda = x1pSq / rxSq + y1pSq / rySq;
            if (lambda > 1.0)
            {
                double s = Math.Sqrt(lambda);
                rx *= s; ry *= s; rxSq = rx * rx; rySq = ry * ry;
            }

            double num = Math.Max(0.0, rxSq * rySq - rxSq * y1pSq - rySq * x1pSq);
            double den = rxSq * y1pSq + rySq * x1pSq;
            double coef = (largeArc == sweep ? -1.0 : 1.0) * (den > 1e-12 ? Math.Sqrt(num / den) : 0.0);
            double cxp = coef * (rx * y1p / ry);
            double cyp = coef * (-ry * x1p / rx);

            double cx = cosPhi * cxp - sinPhi * cyp + (x0 + x) / 2.0;
            double cy = sinPhi * cxp + cosPhi * cyp + (y0 + y) / 2.0;

            double ux = (x1p - cxp) / rx, uy = (y1p - cyp) / ry;
            double vx = (-x1p - cxp) / rx, vy = (-y1p - cyp) / ry;

            double theta1 = VectorAngle(1, 0, ux, uy);
            double dTheta = VectorAngle(ux, uy, vx, vy);
            if (!sweep && dTheta > 0) dTheta -= 2 * Math.PI;
            else if (sweep && dTheta < 0) dTheta += 2 * Math.PI;

            int segs = Math.Max(1, (int)Math.Ceiling(Math.Abs(dTheta) / (Math.PI / 2.0)));
            double delta = dTheta / segs;
            double alpha = Math.Sin(delta) * (Math.Sqrt(4.0 + 3.0 * Math.Pow(Math.Tan(delta / 2.0), 2)) - 1.0) / 3.0;

            double t1 = theta1;
            double cosT1 = Math.Cos(t1), sinT1 = Math.Sin(t1);
            double p1x = cx + rx * cosPhi * cosT1 - ry * sinPhi * sinT1;
            double p1y = cy + rx * sinPhi * cosT1 + ry * cosPhi * sinT1;

            for (int k = 0; k < segs; k++)
            {
                double t2 = t1 + delta;
                double cosT2 = Math.Cos(t2), sinT2 = Math.Sin(t2);
                double p2x = cx + rx * cosPhi * cosT2 - ry * sinPhi * sinT2;
                double p2y = cy + rx * sinPhi * cosT2 + ry * cosPhi * sinT2;

                double d1x = -rx * cosPhi * sinT1 - ry * sinPhi * cosT1;
                double d1y = -rx * sinPhi * sinT1 + ry * cosPhi * cosT1;
                double d2x = -rx * cosPhi * sinT2 - ry * sinPhi * cosT2;
                double d2y = -rx * sinPhi * sinT2 + ry * cosPhi * cosT2;

                path.AddBezier(
                    (float)p1x, (float)p1y,
                    (float)(p1x + alpha * d1x), (float)(p1y + alpha * d1y),
                    (float)(p2x - alpha * d2x), (float)(p2y - alpha * d2y),
                    (float)p2x, (float)p2y);

                t1 = t2; cosT1 = cosT2; sinT1 = sinT2; p1x = p2x; p1y = p2y;
            }
        }

        static double VectorAngle(double ux, double uy, double vx, double vy)
        {
            double dot = ux * vx + uy * vy;
            double mag = Math.Sqrt(ux * ux + uy * uy) * Math.Sqrt(vx * vx + vy * vy);
            double cos = mag > 1e-12 ? Math.Max(-1.0, Math.Min(1.0, dot / mag)) : 1.0;
            double angle = Math.Acos(cos);
            return (ux * vy - uy * vx) < 0 ? -angle : angle;
        }

        static void SkipSeparators(string s, ref int i)
        {
            while (i < s.Length && (char.IsWhiteSpace(s[i]) || s[i] == ',')) i++;
        }

        static bool ReadFlag(string s, ref int i)
        {
            SkipSeparators(s, ref i);
            if (i >= s.Length) return false;
            return s[i++] == '1';
        }

        static float ReadFloat(string s, ref int i)
        {
            SkipSeparators(s, ref i);
            int start = i;
            if (i < s.Length && (s[i] == '+' || s[i] == '-')) i++;
            bool seenDot = false;
            while (i < s.Length)
            {
                char c = s[i];
                if (c >= '0' && c <= '9') { i++; continue; }
                if (c == '.' && !seenDot) { seenDot = true; i++; continue; }
                if ((c == 'e' || c == 'E') && i > start)
                {
                    i++;
                    if (i < s.Length && (s[i] == '+' || s[i] == '-')) i++;
                    continue;
                }
                break;
            }
            if (i == start) return 0f;
            return float.TryParse(s.Substring(start, i - start), NumberStyles.Float, CultureInfo.InvariantCulture, out float val) ? val : 0f;
        }

        static List<float> ParseNumbers(string s)
        {
            var list = new List<float>();
            if (string.IsNullOrWhiteSpace(s)) return list;
            foreach (Match m in Regex.Matches(s, @"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?"))
                if (float.TryParse(m.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out float v)) list.Add(v);
            return list;
        }

        static float ParseLength(string raw, float fallback)
        {
            if (string.IsNullOrWhiteSpace(raw)) return fallback;
            string cleaned = Regex.Replace(raw.Trim(), @"(px|pt|em|rem|%)$", "", RegexOptions.IgnoreCase);
            return float.TryParse(cleaned, NumberStyles.Float, CultureInfo.InvariantCulture, out float v) ? v : fallback;
        }

        static bool TryParseColor(string value, out Color color)
        {
            color = Color.Empty;
            if (string.IsNullOrWhiteSpace(value)) return false;
            string v = value.Trim();
            if (v.Equals("none", StringComparison.OrdinalIgnoreCase) || v.Equals("transparent", StringComparison.OrdinalIgnoreCase))
                return false;
            if (v.StartsWith("#"))
            {
                try
                {
                    if (v.Length == 4)
                    {
                        int r = Convert.ToInt32(new string(v[1], 2), 16);
                        int g = Convert.ToInt32(new string(v[2], 2), 16);
                        int b = Convert.ToInt32(new string(v[3], 2), 16);
                        color = Color.FromArgb(r, g, b);
                        return true;
                    }
                    color = ColorTranslator.FromHtml(v);
                    return true;
                }
                catch { return false; }
            }
            var rgb = Regex.Match(v, @"^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([0-9.]+))?\s*\)$", RegexOptions.IgnoreCase);
            if (rgb.Success)
            {
                int r = Math.Min(255, int.Parse(rgb.Groups[1].Value));
                int g = Math.Min(255, int.Parse(rgb.Groups[2].Value));
                int b = Math.Min(255, int.Parse(rgb.Groups[3].Value));
                int a = rgb.Groups[4].Success
                    ? Math.Max(0, Math.Min(255, (int)Math.Round(double.Parse(rgb.Groups[4].Value, CultureInfo.InvariantCulture) * 255)))
                    : 255;
                color = Color.FromArgb(a, r, g, b);
                return true;
            }
            try
            {
                color = Color.FromName(v);
                return color.IsKnownColor;
            }
            catch { return false; }
        }
    }
}
