using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.IntelliSense;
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
            try { IntelliSenseServer.Uninstall(); } catch { }
        }
    }
}
