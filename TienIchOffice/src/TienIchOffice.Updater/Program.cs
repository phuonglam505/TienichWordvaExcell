using System;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using TienIchOffice.Core;
using TienIchOffice.Core.UI;

[assembly: AssemblyTitle("Tien Ich Office Update")]
[assembly: AssemblyDescription("Kiem tra va tai ban cap nhat tu GitHub Releases")]
[assembly: AssemblyCompany("Ho Phuong Lam")]
[assembly: AssemblyProduct("Tien Ich Office Viet Nam")]
[assembly: AssemblyVersion("4.0.0.0")]
[assembly: AssemblyFileVersion("4.0.0.0")]

namespace TienIchOffice.Updater
{
    internal static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            AppDomain.CurrentDomain.AssemblyResolve += ResolveEmbedded;
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            return Run(args);
        }

        static Assembly ResolveEmbedded(object sender, ResolveEventArgs args)
        {
            try
            {
                string simpleName = new AssemblyName(args.Name).Name;
                string resName = "Embedded." + simpleName + ".dll";
                using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(resName))
                {
                    if (s == null) return null;
                    using (var ms = new MemoryStream())
                    {
                        s.CopyTo(ms);
                        return Assembly.Load(ms.ToArray());
                    }
                }
            }
            catch { return null; }
        }

        static int Run(string[] args)
        {
            try
            {
                if (args == null || args.Length < 1)
                {
                    MessageBox.Show("Cách dùng: UpdateHelper.exe <word|excel> [phien_ban_hien_tai]", "Kiểm tra cập nhật", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return 1;
                }
                string product = (args[0] ?? "").Trim().ToLowerInvariant();
                if (product != "word" && product != "excel")
                {
                    MessageBox.Show("Tham số sản phẩm phải là 'word' hoặc 'excel'.", "Kiểm tra cập nhật", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return 1;
                }
                string current = args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]) ? args[1].Trim() : AppInfo.Version;
                var host = product == "excel" ? OfficeHostKind.Excel : OfficeHostKind.Word;
                using (var dlg = new UpdateDialog(host, current))
                {
                    dlg.StartPosition = FormStartPosition.CenterScreen;
                    dlg.ShowInTaskbar = true;
                    dlg.ShowDialog();
                }
                return 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Kiểm tra cập nhật", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return 1;
            }
        }
    }
}
