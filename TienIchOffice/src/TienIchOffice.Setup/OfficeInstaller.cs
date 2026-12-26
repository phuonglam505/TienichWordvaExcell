using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using Microsoft.Win32;

namespace TienIchOffice.Setup
{
    public enum SetupPackageMode { Word, Excel, Suite }

    internal static class OfficeInstaller
    {
        public const string Version = "202701.01";
        public const string DisplayVersion = "2027.01.01";
        public const string AssemblyVer = "4.0.0.0";
        public const string WordProgId = "HoPhuongLam.WordUtilities";
        public const string WordClsid = "{FFB307E9-CC8F-4C5F-9E72-948BE78B018A}";

        public static SetupPackageMode CurrentMode
        {
            get
            {
#if SETUP_WORD
                return SetupPackageMode.Word;
#elif SETUP_EXCEL
                return SetupPackageMode.Excel;
#else
                return SetupPackageMode.Suite;
#endif
            }
        }

        static RegistryView[] Views => Environment.Is64BitOperatingSystem
            ? new[] { RegistryView.Registry32, RegistryView.Registry64 }
            : new[] { RegistryView.Registry32 };

        public static string WordRoot => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TienIchWord");
        public static string WordAddinDir => Path.Combine(WordRoot, "Addin");
        public static string ExcelRoot => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TienIchExcel");
        public static string ExcelAddinDir => Path.Combine(ExcelRoot, "Addin");

        public static bool IsWordRunning() => Process.GetProcessesByName("WINWORD").Length > 0;
        public static bool IsExcelRunning() => Process.GetProcessesByName("EXCEL").Length > 0;

        public static string DetectInstalledSummary(SetupPackageMode mode)
        {
            var parts = new System.Collections.Generic.List<string>();
            if (mode == SetupPackageMode.Word || mode == SetupPackageMode.Suite)
            {
                bool wordInstalled = File.Exists(Path.Combine(WordAddinDir, "TienIchWord.dll"));
                parts.Add("Word: " + (wordInstalled ? "đã cài (sẽ cập nhật)" : "chưa cài"));
            }
            if (mode == SetupPackageMode.Excel || mode == SetupPackageMode.Suite)
            {
                bool hasXll = Directory.Exists(ExcelAddinDir) && Directory.GetFiles(ExcelAddinDir, "TienIchExcel*.xll").Length > 0;
                bool hasLegacyXlam = Directory.Exists(ExcelAddinDir) && Directory.GetFiles(ExcelAddinDir, "TienIchExcel*.xlam").Length > 0;
                string excelState = hasXll ? "đã cài bản .xll (sẽ cập nhật)"
                    : hasLegacyXlam ? "phát hiện bản cũ .xlam (sẽ tự nâng cấp sang .xll)"
                    : "chưa cài";
                parts.Add("Excel: " + excelState);
            }
            return string.Join("  •  ", parts);
        }

        public static bool DetectOffice64Bit()
        {
            try
            {
                foreach (var view in Views)
                {
                    using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (var ctr = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"))
                    {
                        string platform = ctr?.GetValue("Platform") as string;
                        if (!string.IsNullOrEmpty(platform))
                            return platform.IndexOf("64", StringComparison.OrdinalIgnoreCase) >= 0;
                    }
                    using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (var outlook = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Office\16.0\Outlook"))
                    {
                        string bitness = outlook?.GetValue("Bitness") as string;
                        if (!string.IsNullOrEmpty(bitness))
                            return bitness.IndexOf("64", StringComparison.OrdinalIgnoreCase) >= 0;
                    }
                }
            }
            catch { }
            return Environment.Is64BitOperatingSystem;
        }

        public static bool HasResource(string logicalName)
        {
            return Assembly.GetExecutingAssembly().GetManifestResourceInfo(logicalName) != null;
        }

        static void ExtractResource(string logicalName, string destination)
        {
            using (Stream input = Assembly.GetExecutingAssembly().GetManifestResourceStream(logicalName))
            {
                if (input == null)
                    throw new InvalidOperationException("Bộ cài thiếu thành phần nhúng: " + logicalName);
                Directory.CreateDirectory(Path.GetDirectoryName(destination));
                string temp = destination + ".tmp";
                using (var output = new FileStream(temp, FileMode.Create, FileAccess.Write, FileShare.None))
                    input.CopyTo(output);
                if (File.Exists(destination)) File.Replace(temp, destination, null);
                else File.Move(temp, destination);
            }
        }

        public static void InstallWord()
        {
            if (IsWordRunning())
                throw new InvalidOperationException("Hãy lưu tài liệu và đóng hẳn Microsoft Word (kể cả tiến trình WINWORD.EXE chạy nền) rồi thử lại.");

            Directory.CreateDirectory(WordAddinDir);
            string wordDll = Path.Combine(WordAddinDir, "TienIchWord.dll");
            string coreDll = Path.Combine(WordAddinDir, "TienIchOffice.Core.dll");
            ExtractResource("Payload.TienIchWord.dll", wordDll);
            ExtractResource("Payload.TienIchOffice.Core.dll", coreDll);
            if (HasResource("Payload.UpdateHelper.exe"))
                ExtractResource("Payload.UpdateHelper.exe", Path.Combine(WordRoot, "UpdateHelper.exe"));

            string identity = AssemblyName.GetAssemblyName(wordDll).FullName;
            foreach (var view in Views)
            {
                using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                {
                    using (var cls = root.CreateSubKey(@"Software\Classes\CLSID\" + WordClsid))
                    {
                        cls.SetValue("", "TienIchWord.Connect");
                        using (var pid = cls.CreateSubKey("ProgId")) pid.SetValue("", WordProgId);
                        cls.CreateSubKey("Programmable").Close();
                        using (var srv = cls.CreateSubKey("InprocServer32"))
                        {
                            srv.SetValue("", "mscoree.dll");
                            srv.SetValue("ThreadingModel", "Both");
                            SetManaged(srv, identity, wordDll);
                            using (var ver = srv.CreateSubKey(AssemblyVer))
                                SetManaged(ver, identity, wordDll);
                        }
                        cls.CreateSubKey(@"Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}").Close();
                    }
                    using (var prog = root.CreateSubKey(@"Software\Classes\" + WordProgId))
                    {
                        prog.SetValue("", "Tiện ích Word Việt Nam");
                        using (var cls = prog.CreateSubKey("CLSID")) cls.SetValue("", WordClsid);
                    }
                    using (var addin = root.CreateSubKey(@"Software\Microsoft\Office\Word\Addins\" + WordProgId))
                    {
                        addin.SetValue("FriendlyName", "Tiện ích Word Việt Nam");
                        addin.SetValue("Description", "Đổi số, văn bản, UniKey, VietQR, mã vạch/QR, dịch ngôn ngữ");
                        addin.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                        addin.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
                    }
                    RestoreDisabledItems(root, "Word", new[] { "TienIchWord", WordProgId });
                }
            }
        }

        public static void UninstallWord()
        {
            if (IsWordRunning())
                throw new InvalidOperationException("Hãy lưu tài liệu và đóng hẳn Microsoft Word trước khi gỡ.");

            foreach (var view in Views)
            {
                using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                {
                    root.DeleteSubKeyTree(@"Software\Microsoft\Office\Word\Addins\" + WordProgId, false);
                    root.DeleteSubKeyTree(@"Software\Classes\" + WordProgId, false);
                    root.DeleteSubKeyTree(@"Software\Classes\CLSID\" + WordClsid, false);
                }
            }
        }

        public static void InstallExcel()
        {
            if (IsExcelRunning())
                throw new InvalidOperationException("Hãy lưu sổ tính và đóng hẳn Microsoft Excel (kể cả tiến trình EXCEL.EXE chạy nền) rồi thử lại.");

            Directory.CreateDirectory(ExcelAddinDir);
            bool is64 = DetectOffice64Bit();
            string resName = is64 ? "Payload.TienIchExcel64.xll" : "Payload.TienIchExcel32.xll";
            string xllName = "TienIchExcel-v" + Version + (is64 ? "-x64.xll" : "-x86.xll");
            string xllPath = Path.Combine(ExcelAddinDir, xllName);

            ExtractResource(resName, xllPath);
            if (HasResource("Payload.UpdateHelper.exe"))
                ExtractResource("Payload.UpdateHelper.exe", Path.Combine(ExcelRoot, "UpdateHelper.exe"));

            // Clean old .xll/.xlam copies in AddinDir (keep current)
            foreach (string file in Directory.GetFiles(ExcelAddinDir, "TienIchExcel-*.*"))
            {
                if (!string.Equals(file, xllPath, StringComparison.OrdinalIgnoreCase))
                {
                    try { File.Delete(file); } catch { }
                }
            }

            foreach (var view in Views)
            {
                using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                {
                    RemoveOldExcelReferences(root);
                    RegisterExcelXll(root, xllPath);
                    RestoreDisabledItems(root, "Excel", new[] { "TienIchExcel" });
                }
            }
        }

        public static void UninstallExcel()
        {
            if (IsExcelRunning())
                throw new InvalidOperationException("Hãy lưu sổ tính và đóng hẳn Microsoft Excel trước khi gỡ.");

            foreach (var view in Views)
            {
                using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                    RemoveOldExcelReferences(root);
            }

            if (Directory.Exists(ExcelAddinDir))
            {
                foreach (string file in Directory.GetFiles(ExcelAddinDir, "TienIchExcel*.*"))
                {
                    try { File.Delete(file); } catch { }
                }
            }
        }

        static void SetManaged(RegistryKey key, string identity, string path)
        {
            key.SetValue("Class", "TienIchWord.Connect");
            key.SetValue("Assembly", identity);
            key.SetValue("RuntimeVersion", "v4.0.30319");
            key.SetValue("CodeBase", new Uri(path).AbsoluteUri);
        }

        static bool IsManagedExcelRef(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            return text.IndexOf("TienIchExcel", StringComparison.OrdinalIgnoreCase) >= 0
                && (text.IndexOf(".xlam", StringComparison.OrdinalIgnoreCase) >= 0
                 || text.IndexOf(".xll", StringComparison.OrdinalIgnoreCase) >= 0);
        }

        static void RemoveOldExcelReferences(RegistryKey root)
        {
            using (var office = root.OpenSubKey(@"Software\Microsoft\Office"))
            {
                if (office == null) return;
                foreach (string version in office.GetSubKeyNames())
                {
                    if (!System.Version.TryParse(version, out _)) continue;
                    using (var mgr = root.OpenSubKey(@"Software\Microsoft\Office\" + version + @"\Excel\Add-in Manager", true))
                    {
                        if (mgr != null)
                        {
                            foreach (string name in mgr.GetValueNames())
                                if (IsManagedExcelRef(name) || IsManagedExcelRef(mgr.GetValue(name) as string))
                                    mgr.DeleteValue(name, false);
                        }
                    }
                    using (var opt = root.OpenSubKey(@"Software\Microsoft\Office\" + version + @"\Excel\Options", true))
                    {
                        if (opt != null)
                        {
                            foreach (string name in opt.GetValueNames())
                                if (name.StartsWith("OPEN", StringComparison.OrdinalIgnoreCase) && IsManagedExcelRef(opt.GetValue(name) as string))
                                    opt.DeleteValue(name, false);
                        }
                    }
                }
            }
        }

        static void RegisterExcelXll(RegistryKey root, string xllPath)
        {
            using (var office = root.OpenSubKey(@"Software\Microsoft\Office"))
            {
                if (office == null) return;
                bool registered = false;
                foreach (string version in office.GetSubKeyNames())
                {
                    if (!System.Version.TryParse(version, out _)) continue;
                    using (var opt = root.CreateSubKey(@"Software\Microsoft\Office\" + version + @"\Excel\Options"))
                    {
                        if (opt == null) continue;
                        string slot = opt.GetValue("OPEN") == null ? "OPEN" : null;
                        if (slot == null)
                        {
                            for (int i = 1; i < 100; i++)
                                if (opt.GetValue("OPEN" + i) == null) { slot = "OPEN" + i; break; }
                        }
                        if (slot != null)
                        {
                            opt.SetValue(slot, "\"" + xllPath + "\"", RegistryValueKind.String);
                            registered = true;
                        }
                    }
                }
                if (!registered)
                {
                    using (var opt = root.CreateSubKey(@"Software\Microsoft\Office\16.0\Excel\Options"))
                        opt?.SetValue("OPEN", "\"" + xllPath + "\"", RegistryValueKind.String);
                }
            }
        }

        static void RestoreDisabledItems(RegistryKey root, string appName, string[] needles)
        {
            try
            {
                using (var office = root.OpenSubKey(@"Software\Microsoft\Office"))
                {
                    if (office == null) return;
                    foreach (string version in office.GetSubKeyNames())
                    {
                        if (!System.Version.TryParse(version, out _)) continue;
                        using (var disabled = root.OpenSubKey(@"Software\Microsoft\Office\" + version + @"\" + appName + @"\Resiliency\DisabledItems", true))
                        {
                            if (disabled == null) continue;
                            foreach (string valName in disabled.GetValueNames())
                            {
                                byte[] raw = disabled.GetValue(valName) as byte[];
                                if (raw == null || raw.Length == 0) continue;
                                string text = Encoding.Unicode.GetString(raw);
                                foreach (string needle in needles)
                                {
                                    if (text.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        disabled.DeleteValue(valName, false);
                                        break;
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch { }
        }
    }
}
