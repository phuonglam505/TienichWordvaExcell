using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Xml.Linq;
using Microsoft.Win32;

namespace TienIchOffice.WebSetup
{
    internal enum WebSetupTarget
    {
        OnlyOffice,
        Wps
    }

    internal static class WebAddinInstaller
    {
        public const string VersionCode = "202701.01";
        public const string DisplayVersion = "2027.01.01";
        public const string OnlyOfficeGuid = "{8BA3C1D5-61D8-4E7E-8F44-6C5F2F2131A9}";
        public const string WpsAddonName = "TienIchExcelVN";

        public static WebSetupTarget Target =>
#if WEBSETUP_WPS
            WebSetupTarget.Wps;
#else
            WebSetupTarget.OnlyOffice;
#endif

        public static string ProductTitle => Target == WebSetupTarget.Wps
            ? "TIỆN ÍCH EXCEL CHO WPS SPREADSHEETS"
            : "TIỆN ÍCH EXCEL CHO ONLYOFFICE";

        public static string HostAppName => Target == WebSetupTarget.Wps
            ? "WPS Office (Spreadsheets)"
            : "ONLYOFFICE Desktop Editors";

        public static string OnlyOfficePluginDir => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "ONLYOFFICE", "DesktopEditors", "data", "sdkjs-plugins", OnlyOfficeGuid);

        public static string OnlyOfficeBackupPluginPath => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "TienIchOffice", "OnlyOffice", $"TienIchExcel-OnlyOffice-v{VersionCode}.plugin");

        public static string WpsAddonsRoot => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "kingsoft", "wps", "jsaddons");

        public static string WpsAddonFolderName => $"{WpsAddonName}_{VersionCode}";
        public static string WpsAddonDir => Path.Combine(WpsAddonsRoot, WpsAddonFolderName);

        public static bool IsHostRunning()
        {
            string[] names = Target == WebSetupTarget.Wps
                ? new[] { "et", "wps" }
                : new[] { "DesktopEditors" };

            foreach (string name in names)
            {
                try
                {
                    if (Process.GetProcessesByName(name).Length > 0)
                        return true;
                }
                catch { }
            }
            return false;
        }

        public static string DetectEnvironmentSummary()
        {
            if (Target == WebSetupTarget.OnlyOffice)
            {
                string[] candidates =
                {
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "ONLYOFFICE", "DesktopEditors", "DesktopEditors.exe"),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "ONLYOFFICE", "DesktopEditors", "DesktopEditors.exe"),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "ONLYOFFICE", "DesktopEditors", "DesktopEditors.exe")
                };
                bool appFound = candidates.Any(File.Exists);
                bool pluginInstalled = File.Exists(Path.Combine(OnlyOfficePluginDir, "config.json"));
                string appText = appFound ? "Đã phát hiện ONLYOFFICE Desktop Editors" : "Chưa tìm thấy ONLYOFFICE ở đường dẫn mặc định (vẫn có thể cài sẵn plugin)";
                return appText + " • " + (pluginInstalled ? "Plugin đã cài sẵn (sẽ cập nhật)" : "Chưa cài plugin");
            }
            else
            {
                bool wpsDetected = false;
                try
                {
                    using (var key = Registry.CurrentUser.OpenSubKey(@"Software\Kingsoft\Office\6.0\Common"))
                        wpsDetected = key != null;
                }
                catch { }
                if (!wpsDetected)
                {
                    string localKs = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Kingsoft", "WPS Office");
                    wpsDetected = Directory.Exists(localKs);
                }
                bool addonInstalled = Directory.Exists(WpsAddonsRoot) &&
                    Directory.GetDirectories(WpsAddonsRoot, WpsAddonName + "_*").Length > 0;
                string appText = wpsDetected ? "Đã phát hiện WPS Office trên máy" : "Chưa thấy WPS Office (vẫn cài sẵn vào thư mục jsaddons chuẩn)";
                return appText + " • " + (addonInstalled ? "Add-in đã cài (sẽ cập nhật)" : "Chưa cài add-in");
            }
        }

        public static string Install()
        {
            if (IsHostRunning())
            {
                throw new InvalidOperationException(
                    $"Vui lòng lưu tài liệu và đóng hẳn {HostAppName} trước khi cài đặt.");
            }

            if (Target == WebSetupTarget.OnlyOffice)
                return InstallOnlyOffice();

            return InstallWps();
        }

        public static string Uninstall()
        {
            if (IsHostRunning())
            {
                throw new InvalidOperationException(
                    $"Vui lòng lưu tài liệu và đóng hẳn {HostAppName} trước khi gỡ cài đặt.");
            }

            if (Target == WebSetupTarget.OnlyOffice)
                return UninstallOnlyOffice();

            return UninstallWps();
        }

        private static Stream OpenEmbeddedPayload()
        {
            var asm = Assembly.GetExecutingAssembly();
            var stream = asm.GetManifestResourceStream("Payload.Package.zip");
            if (stream == null)
                throw new InvalidOperationException("Không tìm thấy gói dữ liệu nhúng (Payload.Package.zip) trong bộ cài.");
            return stream;
        }

        private static void ExtractZipSafe(Stream zipStream, string targetDir)
        {
            if (Directory.Exists(targetDir))
                Directory.Delete(targetDir, true);
            Directory.CreateDirectory(targetDir);

            string fullRoot = Path.GetFullPath(targetDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            using (var archive = new ZipArchive(zipStream, ZipArchiveMode.Read, leaveOpen: true))
            {
                foreach (var entry in archive.Entries)
                {
                    if (string.IsNullOrEmpty(entry.Name) && (entry.FullName.EndsWith("/") || entry.FullName.EndsWith("\\")))
                        continue;

                    string rel = entry.FullName.Replace('/', Path.DirectorySeparatorChar).TrimStart(Path.DirectorySeparatorChar);
                    string destPath = Path.GetFullPath(Path.Combine(targetDir, rel));
                    if (!destPath.StartsWith(fullRoot, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("Đường dẫn tệp nén không hợp lệ: " + entry.FullName);

                    string parent = Path.GetDirectoryName(destPath);
                    if (!string.IsNullOrEmpty(parent))
                        Directory.CreateDirectory(parent);

                    entry.ExtractToFile(destPath, overwrite: true);
                }
            }
        }

        private static string InstallOnlyOffice()
        {
            using (var payload = OpenEmbeddedPayload())
            {
                using (var ms = new MemoryStream())
                {
                    payload.CopyTo(ms);
                    byte[] bytes = ms.ToArray();

                    // Save a copy of the .plugin package for manual import if ever needed
                    string backupDir = Path.GetDirectoryName(OnlyOfficeBackupPluginPath);
                    if (!string.IsNullOrEmpty(backupDir))
                        Directory.CreateDirectory(backupDir);
                    File.WriteAllBytes(OnlyOfficeBackupPluginPath, bytes);

                    using (var zipStream = new MemoryStream(bytes))
                        ExtractZipSafe(zipStream, OnlyOfficePluginDir);
                }
            }

            return $"Cài đặt thành công cho ONLYOFFICE Spreadsheets (v{DisplayVersion}).\n" +
                   $"Thư mục plugin: {OnlyOfficePluginDir}\n" +
                   "Hãy mở lại ONLYOFFICE Spreadsheets để dùng tab \"Tiện ích Excel\" và 13 công thức UDF.";
        }

        private static string UninstallOnlyOffice()
        {
            if (Directory.Exists(OnlyOfficePluginDir))
                Directory.Delete(OnlyOfficePluginDir, true);
            return "Đã gỡ hoàn toàn plugin Tiện ích Excel khỏi ONLYOFFICE Desktop Editors.";
        }

        private static string InstallWps()
        {
            Directory.CreateDirectory(WpsAddonsRoot);

            // Remove older versions of TienIchExcelVN_*
            foreach (string oldDir in Directory.GetDirectories(WpsAddonsRoot, WpsAddonName + "_*"))
            {
                try { Directory.Delete(oldDir, true); } catch { }
            }

            using (var payload = OpenEmbeddedPayload())
            {
                ExtractZipSafe(payload, WpsAddonDir);
            }

            UpsertWpsXmlEntry(Path.Combine(WpsAddonsRoot, "jsplugins.xml"), "enable");
            UpsertWpsXmlEntry(Path.Combine(WpsAddonsRoot, "publish.xml"), "enable_dev");
            ResetWpsAuthCache();

            string xllNote = TryPatchExistingExcelXllForWps();

            return $"Cài đặt thành công cho WPS Spreadsheets (v{DisplayVersion}).\n" +
                   $"Thư mục add-in: {WpsAddonDir}\n" +
                   xllNote +
                   "Hãy mở lại WPS Spreadsheets để sử dụng tab \"Tiện ích\".";
        }

        /// <summary>
        /// If the user also has Microsoft Excel's TienIchExcel XLL installed, WPS loads it automatically
        /// from HKCU\Software\Microsoft\Office\16.0\Excel\Options. Replace older XLL copies with the
        /// WPS-safe XLL so WPS never pops up the Excel-DNA COM Diagnostic Display dialog while keeping
        /// all 15 UDF formulas active.
        /// </summary>
        private static string TryPatchExistingExcelXllForWps()
        {
            string addinDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "TienIchExcel", "Addin");
            if (!Directory.Exists(addinDir)) return string.Empty;

            var xlls = Directory.GetFiles(addinDir, "TienIchExcel-*.xll");
            if (xlls.Length == 0) return string.Empty;

            var asm = Assembly.GetExecutingAssembly();
            int patched = 0;
            bool excelLocked = false;
            foreach (string xllPath in xlls)
            {
                bool is64 = xllPath.IndexOf("x64", StringComparison.OrdinalIgnoreCase) >= 0
                         || xllPath.IndexOf("64", StringComparison.OrdinalIgnoreCase) >= 0;
                string resName = is64 ? "Payload.TienIchExcel64.xll" : "Payload.TienIchExcel32.xll";
                using (var s = asm.GetManifestResourceStream(resName))
                {
                    if (s == null) continue;
                    try
                    {
                        using (var fs = File.Create(xllPath))
                            s.CopyTo(fs);
                        patched++;
                    }
                    catch
                    {
                        excelLocked = true;
                    }
                }
            }

            if (patched > 0)
                return "Đã đồng bộ tệp .xll tương thích WPS (tắt hẳn hộp thoại lỗi Diagnostic Display).\n";
            if (excelLocked)
                return "Lưu ý: Hãy đóng cả Microsoft Excel và WPS rồi chạy lại bộ cài để cập nhật tệp .xll hết lỗi hộp thoại.\n";
            return string.Empty;
        }

        private static string UninstallWps()
        {
            if (Directory.Exists(WpsAddonsRoot))
            {
                foreach (string dir in Directory.GetDirectories(WpsAddonsRoot, WpsAddonName + "_*"))
                {
                    try { Directory.Delete(dir, true); } catch { }
                }
                RemoveWpsXmlEntry(Path.Combine(WpsAddonsRoot, "jsplugins.xml"));
                RemoveWpsXmlEntry(Path.Combine(WpsAddonsRoot, "publish.xml"));
                ResetWpsAuthCache();
            }
            return "Đã gỡ hoàn toàn Tiện ích Excel khỏi WPS Spreadsheets (giữ nguyên các add-in khác).";
        }

        /// <summary>
        /// WPS Office 12 caches per-folder MD5 hashes and an integrity signature in authaddin.json.
        /// When an add-in is updated or reinstalled, a stale authaddin.json causes MD5 mismatch and
        /// locks "enable": false even after clicking Allow. Clearing authaddin.json while WPS is
        /// closed lets WPS regenerate a clean authorization entry on next launch.
        /// </summary>
        private static void ResetWpsAuthCache()
        {
            foreach (string file in new[] { "authaddin.json", "authaddin.json.bak" })
            {
                string path = Path.Combine(WpsAddonsRoot, file);
                try { if (File.Exists(path)) File.Delete(path); } catch { }
            }
        }

        private static void UpsertWpsXmlEntry(string xmlPath, string enableValue)
        {
            XDocument doc;
            if (File.Exists(xmlPath))
            {
                try
                {
                    doc = XDocument.Load(xmlPath);
                    if (doc.Root == null || !string.Equals(doc.Root.Name.LocalName, "jsplugins", StringComparison.OrdinalIgnoreCase))
                        doc = new XDocument(new XElement("jsplugins"));
                }
                catch
                {
                    doc = new XDocument(new XElement("jsplugins"));
                }
            }
            else
            {
                doc = new XDocument(new XElement("jsplugins"));
            }

            // Remove existing entries for this addon name
            var existing = doc.Root.Elements()
                .Where(el => string.Equals((string)el.Attribute("name"), WpsAddonName, StringComparison.OrdinalIgnoreCase))
                .ToList();
            foreach (var el in existing)
                el.Remove();

            doc.Root.Add(new XElement("jsplugin",
                new XAttribute("name", WpsAddonName),
                new XAttribute("type", "et"),
                new XAttribute("enable", enableValue),
                new XAttribute("url", "file://"),
                new XAttribute("version", VersionCode)));

            doc.Save(xmlPath);
        }

        private static void RemoveWpsXmlEntry(string xmlPath)
        {
            if (!File.Exists(xmlPath)) return;
            try
            {
                var doc = XDocument.Load(xmlPath);
                if (doc.Root == null) return;
                var matches = doc.Root.Elements()
                    .Where(el => string.Equals((string)el.Attribute("name"), WpsAddonName, StringComparison.OrdinalIgnoreCase))
                    .ToList();
                foreach (var el in matches)
                    el.Remove();
                doc.Save(xmlPath);
            }
            catch { }
        }
    }
}
