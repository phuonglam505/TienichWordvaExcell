using System;
using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.IntelliSense;
using ExcelDna.Logging;
using TienIchOffice.Core;
using TienIchOffice.Core.Settings;
using TienIchOffice.Core.UI;
using TienIchOffice.Core.Updates;

[assembly: ComVisible(false)]
[assembly: AssemblyTitle("Tien Ich Excel Viet Nam")]
[assembly: AssemblyDescription("Excel-DNA Add-in Tien ich Excel Viet Nam (C# .NET 4.8)")]
[assembly: AssemblyCompany("Ho Phuong Lam")]
[assembly: AssemblyProduct("Tien Ich Excel Viet Nam")]
[assembly: AssemblyVersion("4.0.0.0")]
[assembly: AssemblyFileVersion("4.0.0.0")]

namespace TienIchExcel
{
    public sealed class ExcelAddIn : IExcelAddIn
    {
        public static AppPreferences Preferences { get; private set; } = AppPreferences.Load(OfficeHostKind.Excel);
        public static bool HasNewUpdate { get; private set; }
        public static event Action UpdateBadgeChanged;

        public static bool IsWpsHost()
        {
            try
            {
                string proc = Process.GetCurrentProcess().ProcessName;
                return string.Equals(proc, "et", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(proc, "wps", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        public static void ReloadPreferences()
        {
            Preferences = AppPreferences.Load(OfficeHostKind.Excel);
        }

        public static IWin32Window ExcelOwner()
        {
            try { return new OwnerWindow(ExcelDnaUtil.WindowHandle); }
            catch { return null; }
        }

        public void AutoOpen()
        {
            Preferences = AppPreferences.Load(OfficeHostKind.Excel);

            if (IsWpsHost())
            {
                // WPS Spreadsheets loads Excel's XLL registry entries for UDFs (=DOCSO, =DIACHIMOI, ...)
                // but does not support Excel-DNA's COM Ribbon helper. Keep UDFs active silently and let
                // the dedicated WPS JS Add-in provide the Ribbon & TaskPane without any error dialog.
                try { LogDisplay.Clear(); LogDisplay.Hide(); } catch { }
                return;
            }

            try { ExcelComAddInHelper.LoadComAddIn(new ExcelRibbonController(true)); } catch { }
            try { IntelliSenseServer.Install(); } catch { }

            // Quiet, throttled (24h) background update check
            try
            {
                if (Preferences.ShouldAutoCheckUpdateNow())
                {
                    Task.Run(() =>
                    {
                        try
                        {
                            var manifest = UpdateClient.FetchManifest(OfficeHostKind.Excel);
                            Preferences.LastUpdateCheckUtc = DateTime.UtcNow.ToString("o");
                            Preferences.Save(OfficeHostKind.Excel);
                            if (UpdateClient.IsNewerAvailable(manifest.LatestVersion, AppInfo.Version))
                            {
                                HasNewUpdate = true;
                                UpdateBadgeChanged?.Invoke();
                            }
                        }
                        catch { }
                    });
                }
            }
            catch { }
        }

        public void AutoClose()
        {
            if (IsWpsHost()) return;
            try { IntelliSenseServer.Uninstall(); } catch { }
        }
    }
}
