using System;
using System.IO;
using TienIchOffice.Core.Settings;

namespace TienIchOffice.Core.Reliability
{
    public static class HealthLogger
    {
        public static string LogPath(OfficeHostKind host)
        {
            return Path.Combine(AppPreferences.BaseFolder(host), "health.log");
        }

        public static void LogError(OfficeHostKind host, Exception ex)
        {
            if (ex == null) return;
            try
            {
                string folder = AppPreferences.BaseFolder(host);
                Directory.CreateDirectory(folder);
                string path = LogPath(host);
                if (File.Exists(path) && new FileInfo(path).Length > 1048576)
                    File.Move(path, path + "." + DateTime.Now.Ticks + ".old");

                string line = string.Format(
                    "{0:s} {1} {2} {3} HRESULT={4:X8}{5}",
                    DateTime.Now,
                    host,
                    AppInfo.Version,
                    ex.GetType().Name,
                    ex.HResult,
                    Environment.NewLine);
                File.AppendAllText(path, line);
            }
            catch { }
        }

        public static string BuildReport(OfficeHostKind host, string diagnosticsSummary)
        {
            string path = LogPath(host);
            return diagnosticsSummary + Environment.NewLine
                 + "Phiên bản: " + AppInfo.DisplayVersion + " (" + AppInfo.Version + ")" + Environment.NewLine
                 + "Kiến trúc tiến trình: " + (Environment.Is64BitProcess ? "64-bit" : "32-bit") + Environment.NewLine
                 + "CLR: " + Environment.Version + Environment.NewLine
                 + "Nhật ký chỉ lưu mã lỗi kỹ thuật, không lưu nội dung tài liệu." + Environment.NewLine
                 + new string('-', 56) + Environment.NewLine
                 + (File.Exists(path) ? File.ReadAllText(path) : "Chưa có bản ghi lỗi nào.");
        }
    }
}
