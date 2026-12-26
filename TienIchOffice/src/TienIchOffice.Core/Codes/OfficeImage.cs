using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;

namespace TienIchOffice.Core.Codes
{
    public sealed class OfficeImage
    {
        public bool IsSvg { get; set; }
        public int Width { get; set; }
        public int Height { get; set; }

        public string Extension => IsSvg ? ".svg" : ".png";

        /// <summary>
        /// Creates a standalone GDI+ Bitmap (safe after stream disposal) for both PNG and SVG images.
        /// </summary>
        public static Bitmap ToBitmap(byte[] bytes, OfficeImage info, float svgScale = 1f)
        {
            if (info != null && info.IsSvg)
                return SvgRenderer.RenderToBitmap(bytes, svgScale);

            using (var ms = new MemoryStream(bytes))
            using (var temp = Image.FromStream(ms))
            {
                return new Bitmap(temp);
            }
        }

        public static byte[] EnsurePngBytes(byte[] bytes, OfficeImage info, float svgScale = 2f)
        {
            if (info != null && info.IsSvg)
                return SvgRenderer.RenderToPngBytes(bytes, svgScale);
            return bytes;
        }

        public static OfficeImage Read(byte[] bytes, bool allowSvg)
        {
            if (bytes == null || bytes.Length < 24 || bytes.Length > 10 * 1024 * 1024)
                throw new IOException("Dữ liệu ảnh không hợp lệ.");

            if (bytes[0] == 137 && bytes[1] == 80 && bytes[2] == 78 && bytes[3] == 71)
            {
                using (var ms = new MemoryStream(bytes))
                using (var img = Image.FromStream(ms))
                {
                    return new OfficeImage { IsSvg = false, Width = img.Width, Height = img.Height };
                }
            }

            if (!allowSvg)
                throw new IOException("Dịch vụ không trả về ảnh PNG hợp lệ.");

            var doc = new XmlDocument { XmlResolver = null };
            using (var ms = new MemoryStream(bytes))
            using (var reader = XmlReader.Create(ms, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = 10000000
            }))
            {
                doc.Load(reader);
            }

            if (doc.DocumentElement == null ||
                doc.DocumentElement.LocalName != "svg" ||
                doc.DocumentElement.NamespaceURI != "http://www.w3.org/2000/svg")
            {
                throw new IOException("Dịch vụ không trả về ảnh VietQR hợp lệ.");
            }

            string[] allowed =
            {
                "svg", "title", "desc", "rect", "g", "path", "image", "text", "tspan",
                "defs", "linearGradient", "stop", "clipPath", "circle", "ellipse",
                "line", "polyline", "polygon"
            };
            var nodes = doc.SelectNodes("//*");
            if (nodes != null)
            {
                foreach (XmlElement e in nodes)
                {
                    if (e.NamespaceURI != "http://www.w3.org/2000/svg" || !allowed.Contains(e.LocalName))
                        throw new IOException("Ảnh SVG có thành phần không hỗ trợ.");
                    foreach (XmlAttribute a in e.Attributes)
                    {
                        if (a.LocalName.StartsWith("on", StringComparison.OrdinalIgnoreCase) ||
                            a.Value.IndexOf("url(", StringComparison.OrdinalIgnoreCase) >= 0)
                            throw new IOException("Ảnh SVG có nội dung không hỗ trợ.");
                        if (a.LocalName == "href" &&
                            !a.Value.StartsWith("data:image/png;base64,", StringComparison.OrdinalIgnoreCase) &&
                            !a.Value.StartsWith("data:image/jpeg;base64,", StringComparison.OrdinalIgnoreCase))
                            throw new IOException("Không tải tài nguyên bên ngoài từ SVG.");
                    }
                }
            }

            int w = ParseDimension(doc.DocumentElement.GetAttribute("width"));
            int h = ParseDimension(doc.DocumentElement.GetAttribute("height"));
            if (w < 1 || h < 1 || w > 8192 || h > 8192)
                throw new IOException("Kích thước SVG không hợp lệ.");

            return new OfficeImage { IsSvg = true, Width = w, Height = h };
        }

        static int ParseDimension(string value)
        {
            if (!Regex.IsMatch(value ?? "", @"^[0-9]+(?:px)?$"))
                throw new IOException("Kích thước SVG không hỗ trợ.");
            return int.Parse(value.Replace("px", ""));
        }
    }
}
