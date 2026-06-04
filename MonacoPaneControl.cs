using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Microsoft.Win32;

namespace WordxMonaco
{
    /// <summary>
    /// The WinForms control hosted inside the Word task pane. It embeds a
    /// WebView2 that runs the offline Monaco editor from the local web\ folder
    /// (mapped to https://wordxmonaco.local/). Office instantiates this control
    /// by its ProgID, so it must be a COM-visible ActiveX control.
    /// </summary>
    [ComVisible(true)]
    [Guid("b07cf345-22a5-4d4e-b3f1-10311a1dd7e5")]
    [ProgId(AddIn.PaneProgId)]
    [ClassInterface(ClassInterfaceType.None)]
    public class MonacoPaneControl : UserControl
    {
        private const string VirtualHost = "wordxmonaco.local";

        private readonly WebView2 _web;
        private bool _ready;
        private readonly Queue<string> _pending = new Queue<string>();
        private Bridge _bridge;

        public MonacoPaneControl()
        {
            _web = new WebView2 { Dock = DockStyle.Fill };
            Controls.Add(_web);
            BeginInit();
        }

        internal void AttachBridge(Bridge bridge) => _bridge = bridge;

        private async void BeginInit()
        {
            try
            {
                string userData = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "WordxMonaco", "WebView2");
                Directory.CreateDirectory(userData);

                var env = await CoreWebView2Environment.CreateAsync(null, userData);
                await _web.EnsureCoreWebView2Async(env);

                string webRoot = Path.Combine(AssemblyDir, "web");
                _web.CoreWebView2.SetVirtualHostNameToFolderMapping(
                    VirtualHost, webRoot, CoreWebView2HostResourceAccessKind.Allow);

                _web.CoreWebView2.WebMessageReceived += OnWebMessage;

#if DEBUG
                _web.CoreWebView2.Settings.AreDevToolsEnabled = true;
#else
                _web.CoreWebView2.Settings.AreDevToolsEnabled = false;
#endif
                _web.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;

                _web.CoreWebView2.Navigate($"https://{VirtualHost}/editor.html");
            }
            catch (Exception ex)
            {
                Log.Error("WebView2 init failed", ex);
            }
        }

        private void OnWebMessage(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                string json = e.WebMessageAsJson;
                if (json == "\"editor-ready\"" || json == "\"ready\"")
                {
                    FlushPending();
                    return;
                }
                _bridge?.OnEditorMessage(json);
            }
            catch (Exception ex)
            {
                Log.Error("OnWebMessage failed", ex);
            }
        }

        /// <summary>Send a JSON message to the Monaco editor (queued until ready).</summary>
        public void PostToEditor(string json)
        {
            if (InvokeRequired) { BeginInvoke(new Action(() => PostToEditor(json))); return; }

            if (!_ready || _web.CoreWebView2 == null)
            {
                _pending.Enqueue(json);
                return;
            }
            _web.CoreWebView2.PostWebMessageAsJson(json);
        }

        private void FlushPending()
        {
            _ready = true;
            while (_pending.Count > 0)
                _web.CoreWebView2.PostWebMessageAsJson(_pending.Dequeue());
        }

        private static string AssemblyDir =>
            Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);

        // ----- ActiveX control registration ------------------------------
        // Office's CTP factory hosts us as an ActiveX control, so the CLSID
        // must advertise the "Control" component category and a Control subkey.

        private static readonly Guid ControlCategory =
            new Guid("40FC6ED4-2438-11CF-A3DB-080036F12502");

        [ComRegisterFunction]
        public static void RegisterControl(Type t)
        {
            string clsid = "CLSID\\" + t.GUID.ToString("B");
            using (RegistryKey ctrl = Registry.ClassesRoot.CreateSubKey(clsid + "\\Control")) { }
            using (RegistryKey cat = Registry.ClassesRoot.CreateSubKey(
                clsid + "\\Implemented Categories\\" + ControlCategory.ToString("B"))) { }
            using (RegistryKey misc = Registry.ClassesRoot.CreateSubKey(clsid + "\\MiscStatus"))
            {
                misc.SetValue("", "131473");
            }
        }

        [ComUnregisterFunction]
        public static void UnregisterControl(Type t)
        {
            try
            {
                string clsid = "CLSID\\" + t.GUID.ToString("B");
                Registry.ClassesRoot.DeleteSubKeyTree(clsid + "\\Control", false);
                Registry.ClassesRoot.DeleteSubKeyTree(clsid + "\\Implemented Categories", false);
                Registry.ClassesRoot.DeleteSubKeyTree(clsid + "\\MiscStatus", false);
            }
            catch { /* ignore */ }
        }
    }
}
