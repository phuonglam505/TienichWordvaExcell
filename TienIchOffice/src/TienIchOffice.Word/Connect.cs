using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using TienIchOffice.Core;
using TienIchOffice.Core.Reliability;
using TienIchOffice.Core.Settings;
using TienIchOffice.Core.Translation;
using TienIchOffice.Core.UI;
using TienIchOffice.Core.Updates;

[assembly: ComVisible(false)]
[assembly: AssemblyTitle("Tien Ich Word Viet Nam")]
[assembly: AssemblyDescription("COM Add-in Tien ich Word Viet Nam (C# .NET 4.8)")]
[assembly: AssemblyCompany("Ho Phuong Lam")]
[assembly: AssemblyProduct("Tien Ich Word Viet Nam")]
[assembly: AssemblyVersion("4.0.0.0")]
[assembly: AssemblyFileVersion("4.0.0.0")]

namespace TienIchWord
{
    [ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode, [In, MarshalAs(UnmanagedType.IDispatch)] object addin, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int removeMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComVisible(true)]
    [Guid("FFB307E9-CC8F-4C5F-9E72-948BE78B018A")]
    [ProgId("HoPhuongLam.WordUtilities")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        static Connect()
        {
            AppDomain.CurrentDomain.AssemblyResolve += ResolveSiblingAssembly;
        }

        static Assembly ResolveSiblingAssembly(object sender, ResolveEventArgs args)
        {
            try
            {
                string folder = Path.GetDirectoryName(typeof(Connect).Assembly.Location);
                if (string.IsNullOrEmpty(folder)) return null;
                string name = new AssemblyName(args.Name).Name + ".dll";
                string candidate = Path.Combine(folder, name);
                if (File.Exists(candidate)) return Assembly.LoadFrom(candidate);
            }
            catch { }
            return null;
        }

        object _app;
        dynamic _ribbon;
        AppPreferences _prefs;
        bool _hasNewUpdate;

        public void OnConnection(object application, int connectMode, object addin, ref Array custom)
        {
            _app = application;
            InitializeCore();
            try { ((dynamic)addin).Object = this; } catch { }
        }

        void InitializeCore()
        {
            _prefs = AppPreferences.Load(OfficeHostKind.Word);
        }

        public void OnDisconnection(int removeMode, ref Array custom)
        {
            _ribbon = null;
            _app = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom)
        {
            // Quiet, throttled (once per 24h) background update check
            try
            {
                if (_prefs != null && _prefs.ShouldAutoCheckUpdateNow())
                {
                    Task.Run(() =>
                    {
                        try
                        {
                            var manifest = UpdateClient.FetchManifest(OfficeHostKind.Word);
                            _prefs.LastUpdateCheckUtc = DateTime.UtcNow.ToString("o");
                            _prefs.Save(OfficeHostKind.Word);
                            if (UpdateClient.IsNewerAvailable(manifest.LatestVersion, AppInfo.Version))
                            {
                                _hasNewUpdate = true;
                                try { _ribbon?.InvalidateControl("btnCheckUpdates"); } catch { }
                            }
                        }
                        catch { }
                    });
                }
            }
            catch { }
        }

        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonId)
        {
            using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("TienIchWord.ribbon.xml"))
            using (var reader = new StreamReader(stream, Encoding.UTF8))
                return reader.ReadToEnd();
        }

        public void OnRibbonLoad(object ui) => _ribbon = ui;

        public object LoadRibbonImage(string imageId)
        {
            try { return RibbonImages.Load(imageId); }
            catch { return null; }
        }

        public string Diagnostics() => "TienIchWord " + AppInfo.DisplayVersion + " | Word connected=" + (_app != null);

        WordEngine CreateEngine() => new WordEngine(_app);

        IWin32Window Owner() => CreateEngine().OwnerWindow();

        object CheckedSelection(WordEngine engine, bool requireText)
        {
            object range = engine.EditableSelection(requireText);
            string text = (string)((dynamic)range).Text ?? "";
            if (_prefs != null && _prefs.ShouldWarn(text.Length))
            {
                string msg = "Vùng chọn có " + text.Length.ToString("N0") + " ký tự (vượt ngưỡng cảnh báo "
                           + _prefs.SelectionWarningLimit.ToString("N0") + "). Tiếp tục thực hiện?";
                if (MessageBox.Show(Owner(), msg, "Xác nhận vùng chọn lớn", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                    throw new OperationCanceledException();
            }
            return range;
        }

        void Run(Action action)
        {
            try
            {
                if (_prefs == null) _prefs = AppPreferences.Load(OfficeHostKind.Word);
                action();
            }
            catch (OperationCanceledException) { }
            catch (Exception ex)
            {
                HealthLogger.LogError(OfficeHostKind.Word, ex);
                MessageBox.Show(Owner(), ex.Message, AppInfo.ProductTitle(OfficeHostKind.Word), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public string GetUpdateLabel(object control) => _hasNewUpdate ? "Có bản mới!" : "Kiểm tra cập nhật";

        public bool GetUnitPressed(object control)
        {
            try { return _prefs != null && _prefs.NumberUnit == (string)((dynamic)control).Tag; }
            catch { return false; }
        }

        public void OnUnit(object control, bool pressed)
        {
            Run(() =>
            {
                _prefs.NumberUnit = (string)((dynamic)control).Tag;
                _prefs.Save(OfficeHostKind.Word);
                if (_ribbon != null) _ribbon.Invalidate();
            });
        }

        public void OnNumber(object control)
        {
            Run(() =>
            {
                var engine = CreateEngine();
                engine.NumberToWords(CheckedSelection(engine, true), (string)((dynamic)control).Tag == "en", _prefs.NumberUnit);
            });
        }

        public void OnText(object control)
        {
            Run(() =>
            {
                var engine = CreateEngine();
                engine.Transform(CheckedSelection(engine, true), (string)((dynamic)control).Tag);
            });
        }

        public void OnNormalize(object control)
        {
            Run(() =>
            {
                var engine = CreateEngine();
                using (var form = new NormalizeEncodingForm(engine, CheckedSelection(engine, true), encodingMode: false))
                    form.ShowDialog(Owner());
            });
        }

        public void OnEncoding(object control)
        {
            Run(() =>
            {
                var engine = CreateEngine();
                using (var form = new NormalizeEncodingForm(engine, CheckedSelection(engine, true), encodingMode: true))
                    form.ShowDialog(Owner());
            });
        }

        public void OnDocumentFormat(object control)
        {
            Run(() =>
            {
                var engine = CreateEngine();
                using (var form = new DocumentFormatForm(engine, engine.SelectionRange()))
                    form.ShowDialog(Owner());
            });
        }

        public void OnVietQR(object control)
        {
            Run(() =>
            {
                var engine = CreateEngine();
                object range = CheckedSelection(engine, false);
                using (var form = new VietQrForm(OfficeHostKind.Word, _prefs, (bytes, info) => engine.InsertPicture(range, bytes, info, "vietqr")))
                    form.ShowDialog(Owner());
            });
        }

        public void OnCode(object control)
        {
            Run(() =>
            {
                var engine = CreateEngine();
                object range = CheckedSelection(engine, false);
                string initialText = ((string)((dynamic)range).Text ?? "").Trim();
                string tag = (string)((dynamic)control).Tag;
                using (var form = new BarcodeQrForm(OfficeHostKind.Word, tag, initialText, (kind, bytes, info) => engine.InsertPicture(range, bytes, info, kind)))
                    form.ShowDialog(Owner());
            });
        }

        public void OnTranslationSettings(object control)
        {
            Run(() =>
            {
                using (var form = new TranslationSettingsForm(OfficeHostKind.Word, _prefs))
                    form.ShowDialog(Owner());
            });
        }

        public void OnTranslate(object control)
        {
            Run(() =>
            {
                var engine = CreateEngine();
                object range = CheckedSelection(engine, true);
                string original = (string)((dynamic)range).Text ?? "";
                if (original.Length > 20000)
                    throw new InvalidOperationException("Chỉ dịch tối đa 20.000 ký tự mỗi lần.");

                string providerLabel = _prefs.TranslateProvider == "googleweb" ? "Google web"
                    : _prefs.TranslateProvider == "mymemory" ? "MyMemory"
                    : "Tự động (MyMemory → Google web)";
                string confirm = string.Format("Gửi {0:N0} ký tự để dịch ({1} → {2}) qua {3}?\nBản dịch sẽ được chèn ngay bên dưới đoạn gốc.",
                    original.Length, _prefs.TranslateSource, _prefs.TranslateTarget, providerLabel);
                if (MessageBox.Show(Owner(), confirm, "Dịch vùng chọn", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                    return;

                string translated = null;
                using (var progress = new ProgressDialog(OfficeHostKind.Word, "Đang dịch văn bản", "Đang gửi yêu cầu dịch..."))
                {
                    progress.RunAsyncModal(Owner(), async dlg =>
                    {
                        await Task.Yield();
                        translated = TranslationService.Translate(
                            original,
                            _prefs.TranslateSource,
                            _prefs.TranslateTarget,
                            _prefs.TranslateProvider,
                            _prefs.TranslateEmail,
                            maxChars: 20000,
                            isCancelled: () => dlg.Cancelled,
                            onProgress: (done, total) => dlg.ReportProgress(done, total, "Đang dịch phần " + done + " / " + total + " (chưa sửa tài liệu)..."));
                    });
                }

                if (!string.IsNullOrEmpty(translated))
                    engine.AppendTranslation(range, original, translated);
            });
        }

        public void OnHealth(object control)
        {
            Run(() =>
            {
                using (var form = new HealthForm(OfficeHostKind.Word, Diagnostics()))
                    form.ShowDialog(Owner());
            });
        }

        public void OnGeneralSettings(object control)
        {
            Run(() =>
            {
                using (var form = new GeneralSettingsForm(OfficeHostKind.Word, _prefs))
                    form.ShowDialog(Owner());
            });
        }

        public void OnCheckUpdates(object control)
        {
            Run(() =>
            {
                using (var form = new UpdateDialog(OfficeHostKind.Word, AppInfo.Version))
                    form.ShowDialog(Owner());
            });
        }

        public void OnAbout(object control)
        {
            Run(() =>
            {
                using (var form = new AboutForm(OfficeHostKind.Word, () => OnCheckUpdates(null)))
                    form.ShowDialog(Owner());
            });
        }
    }
}
