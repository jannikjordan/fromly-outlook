using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Fromly.Core;
using Fromly.Interop;
using Fromly.Outlook;
using Fromly.UI;
using Ol = Microsoft.Office.Interop.Outlook;

namespace Fromly
{
    /// <summary>
    /// COM entry point Outlook loads (ProgID Fromly.Connect). Startup only wires
    /// events; mailbox discovery waits until the dialog opens, so Outlook starts fast.
    /// </summary>
    [ComVisible(true)]
    [Guid(ClassId)]
    [ProgId(ProgIdName)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        public const string ClassId = "DA7AF085-808F-4F67-A2E9-26DB9DD36609";
        public const string ProgIdName = "Fromly.Connect";

        private Ol.Application _app;
        private OutlookProfile _profile;
        private ComposeWatcher _watcher;
        private Localizer _text = Localizer.For(CultureInfo.CurrentUICulture);
        private readonly SettingsStore _store = new SettingsStore();
        private ProfileSettings _settings = new ProfileSettings();

        public void OnConnection(object application, ConnectMode connectMode, object addInInst, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom)
        {
            try
            {
                _app = (Ol.Application)application;
                _text = Localizer.For(OutlookUiCulture(application), CultureInfo.CurrentUICulture);
                Log.Info($"Loaded {Assembly.GetExecutingAssembly().GetName().Version}, Outlook {_app.Version}, language {_text.Language}");
                // When enabled from the add-ins dialog, OnStartupComplete does not fire.
                if (connectMode == ConnectMode.AfterStartup)
                {
                    Start();
                }
            }
            catch (Exception ex)
            {
                Log.Error("OnConnection failed", ex);
            }
        }

        public void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom)
        {
            Start();
        }

        public void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom)
        {
            Stop();
        }

        public void OnDisconnection(DisconnectMode removeMode, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom)
        {
            Stop();
            _app = null;
        }

        public void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom)
        {
        }

        public string GetCustomUI(string ribbonId)
        {
            if (ribbonId != "Microsoft.Outlook.Mail.Compose")
            {
                return null;
            }
            using (var stream = typeof(Connect).Assembly.GetManifestResourceStream("Fromly.Ribbon.xml"))
            using (var reader = new StreamReader(stream))
            {
                return reader.ReadToEnd();
            }
        }

        // Ribbon callbacks, called by name through IDispatch.

        public string GetLabel(IRibbonControl control) =>
            control.Id == "OpenDefaultSender" ? _text["ribbon.button"] : _text["ribbon.group"];

        public string GetSupertip(IRibbonControl control) => _text["ribbon.supertip"];

        public void OnOpenSettings(IRibbonControl control)
        {
            try
            {
                using (var form = new SettingsForm(_text, _settings, () => _profile.Discover(),
                           anonymize => DiagnosticsReport.Run(_app, _profile, _settings, anonymize),
                           () => new SignatureStore(_app.Version, _profile.ProfileName).Names()))
                {
                    if (form.ShowDialog(new OutlookWindow(_app)) != DialogResult.OK)
                    {
                        return;
                    }
                    _store.Save(_profile.ProfileName, form.Result);
                    _settings = form.Result;
                    Log.Info("Settings saved");
                }
            }
            catch (Exception ex)
            {
                Log.Error("Settings dialog failed", ex);
                MessageBox.Show(_text["error.settings"], _text["error.title"], MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void Start()
        {
            if (_watcher != null || _app == null)
            {
                return;
            }
            try
            {
                _profile = new OutlookProfile(_app);
                _settings = _store.Load(_profile.ProfileName);
                _watcher = new ComposeWatcher(_app, _profile, () => _settings);
            }
            catch (Exception ex)
            {
                Log.Error("Start failed", ex);
            }
        }

        private void Stop()
        {
            try
            {
                _watcher?.Dispose();
            }
            catch (Exception ex)
            {
                Log.Error("Stop failed", ex);
            }
            _watcher = null;
        }

        // Outlook's UI language (Application.LanguageSettings.LanguageID(msoLanguageIDUI = 2)), late bound
        // because LanguageSettings lives in office.dll, which this add-in does not reference.
        private static CultureInfo OutlookUiCulture(object application)
        {
            try
            {
                var settings = application.GetType().InvokeMember("LanguageSettings", BindingFlags.GetProperty, null, application, null);
                var lcid = (int)settings.GetType().InvokeMember("LanguageID", BindingFlags.GetProperty, null, settings, new object[] { 2 });
                return new CultureInfo(lcid);
            }
            catch (Exception ex)
            {
                Log.Info("Outlook UI language unknown: " + ex.Message);
                return null;
            }
        }

        /// <summary>Parent window for dialogs: Outlook's active window.</summary>
        private sealed class OutlookWindow : IWin32Window
        {
            internal OutlookWindow(Ol.Application app)
            {
                try
                {
                    var window = app.ActiveWindow();
                    Handle = window == null ? IntPtr.Zero : GetHandle(window);
                }
                catch
                {
                    Handle = IntPtr.Zero;
                }
            }

            public IntPtr Handle { get; }

            [ComImport]
            [Guid("00000114-0000-0000-C000-000000000046")]
            [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
            private interface IOleWindow
            {
                void GetWindow(out IntPtr hwnd);

                void ContextSensitiveHelp(bool enterMode);
            }

            private static IntPtr GetHandle(object window)
            {
                if (window is IOleWindow ole)
                {
                    ole.GetWindow(out var hwnd);
                    return hwnd;
                }
                return IntPtr.Zero;
            }
        }
    }
}
