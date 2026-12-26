using System;
using System.IO;
using System.Net;

namespace TienIchOffice.Core.Codes
{
    public static class HttpHelper
    {
        static HttpHelper()
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
        }

        public static byte[] GetBytes(string url, int timeoutMs = 15000, int maxBytes = 10 * 1024 * 1024)
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var req = (HttpWebRequest)WebRequest.Create(url);
            req.Timeout = timeoutMs;
            req.ReadWriteTimeout = timeoutMs;
            req.UserAgent = "TienIchOffice/" + AppInfo.Version;
            req.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;

            using (var response = (HttpWebResponse)req.GetResponse())
            using (var stream = response.GetResponseStream())
            using (var ms = new MemoryStream())
            {
                var buffer = new byte[8192];
                int n;
                while ((n = stream.Read(buffer, 0, buffer.Length)) > 0)
                {
                    ms.Write(buffer, 0, n);
                    if (ms.Length > maxBytes)
                        throw new IOException("Phản hồi máy chủ quá lớn.");
                }
                return ms.ToArray();
            }
        }
    }
}
