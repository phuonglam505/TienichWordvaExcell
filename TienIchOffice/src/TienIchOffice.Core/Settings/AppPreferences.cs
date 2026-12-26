using System;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

namespace TienIchOffice.Core.Settings
{
    public sealed class AppPreferences
    {
        public bool WarnLargeSelection { get; set; } = true;
        public int SelectionWarningLimit { get; set; } = 1000;
        public string NumberUnit { get; set; } = "dong";
        public string BankBin { get; set; } = "970422";
        public string BankAccount { get; set; } = "";
        public string BankAccountName { get; set; } = "";
        public string TranslateSource { get; set; } = "vi";
        public string TranslateTarget { get; set; } = "en";
        public string TranslateProvider { get; set; } = "auto";
        public string TranslateEmail { get; set; } = "";
        public bool AutoCheckUpdates { get; set; } = true;
        public string LastUpdateCheckUtc { get; set; } = "";

        public bool ShouldWarn(int count)
        {
            return WarnLargeSelection && count > Math.Max(100, Math.Min(100000, SelectionWarningLimit));
        }

        public bool ShouldAutoCheckUpdateNow()
        {
            if (!AutoCheckUpdates) return false;
            if (string.IsNullOrWhiteSpace(LastUpdateCheckUtc)) return true;
            if (!DateTime.TryParse(LastUpdateCheckUtc, null, System.Globalization.DateTimeStyles.RoundtripKind, out DateTime last))
                return true;
            return (DateTime.UtcNow - last.ToUniversalTime()).TotalHours >= 24;
        }

        public static string BaseFolder(OfficeHostKind host)
        {
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(local, host == OfficeHostKind.Excel ? "TienIchExcel" : "TienIchWord");
        }

        public static string SettingsPath(OfficeHostKind host)
        {
            return Path.Combine(BaseFolder(host), "settings-v4.json");
        }

        public static AppPreferences Load(OfficeHostKind host)
        {
            try
            {
                string path = SettingsPath(host);
                if (File.Exists(path))
                {
                    var loaded = new JavaScriptSerializer().Deserialize<AppPreferences>(File.ReadAllText(path, Encoding.UTF8));
                    if (loaded != null) return Sanitize(loaded);
                }
                // Seamless migration from v202611.05 Word settings.json
                string legacy = Path.Combine(BaseFolder(host), "settings.json");
                if (File.Exists(legacy))
                {
                    var dict = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(File.ReadAllText(legacy, Encoding.UTF8));
                    if (dict != null)
                    {
                        var prefs = new AppPreferences();
                        if (dict.TryGetValue("Unit", out object u) && u != null) prefs.NumberUnit = Convert.ToString(u);
                        if (dict.TryGetValue("Bank", out object b) && b != null) prefs.BankBin = Convert.ToString(b);
                        if (dict.TryGetValue("Account", out object a) && a != null) prefs.BankAccount = Convert.ToString(a);
                        if (dict.TryGetValue("Source", out object s) && s != null) prefs.TranslateSource = Convert.ToString(s);
                        if (dict.TryGetValue("Target", out object t) && t != null) prefs.TranslateTarget = Convert.ToString(t);
                        if (dict.TryGetValue("Provider", out object p) && p != null) prefs.TranslateProvider = Convert.ToString(p);
                        if (dict.TryGetValue("Email", out object e) && e != null) prefs.TranslateEmail = Convert.ToString(e);
                        if (dict.TryGetValue("WarnLargeSelection", out object w) && w != null) prefs.WarnLargeSelection = Convert.ToBoolean(w);
                        if (dict.TryGetValue("SelectionWarningLimit", out object l) && l != null) prefs.SelectionWarningLimit = Convert.ToInt32(l);
                        return Sanitize(prefs);
                    }
                }
            }
            catch { }
            return new AppPreferences();
        }

        public void Save(OfficeHostKind host)
        {
            Sanitize(this);
            string folder = BaseFolder(host);
            Directory.CreateDirectory(folder);
            string path = SettingsPath(host);
            string temp = path + ".tmp";
            File.WriteAllText(temp, new JavaScriptSerializer().Serialize(this), new UTF8Encoding(false));
            if (File.Exists(path)) File.Replace(temp, path, null);
            else File.Move(temp, path);
        }

        static AppPreferences Sanitize(AppPreferences p)
        {
            p.SelectionWarningLimit = Math.Max(100, Math.Min(100000, p.SelectionWarningLimit));
            if (p.NumberUnit != "number" && p.NumberUnit != "dong" && p.NumberUnit != "usd") p.NumberUnit = "dong";
            if (p.TranslateProvider != "auto" && p.TranslateProvider != "mymemory" && p.TranslateProvider != "googleweb") p.TranslateProvider = "auto";
            if (string.IsNullOrWhiteSpace(p.TranslateSource)) p.TranslateSource = "vi";
            if (string.IsNullOrWhiteSpace(p.TranslateTarget)) p.TranslateTarget = "en";
            if (string.IsNullOrWhiteSpace(p.BankBin)) p.BankBin = "970422";
            p.BankAccount = (p.BankAccount ?? "").Trim();
            p.BankAccountName = (p.BankAccountName ?? "").Trim();
            p.TranslateEmail = (p.TranslateEmail ?? "").Trim();
            return p;
        }
    }
}
