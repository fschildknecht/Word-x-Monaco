using System;
using System.Runtime.InteropServices;
using Microsoft.Win32;
using Word = NetOffice.WordApi;
using Office = NetOffice.OfficeApi;
using NetOffice.OfficeApi.Enums;

namespace WordxMonaco
{
    /// <summary>
    /// Entry point of the COM add-in. Implements the Office connection
    /// interfaces, owns the Word.Application wrapper, creates the Monaco task
    /// pane, and wires the selection-change handling that opens the editor when
    /// the caret enters a Monaco code block.
    /// </summary>
    [ComVisible(true)]
    [Guid("6bf0fa99-6257-490c-94ac-a4eb3e7200c5")]
    [ProgId("WordxMonaco.Connect")]
    [ClassInterface(ClassInterfaceType.None)]
    public class AddIn : IDTExtensibility2, ICustomTaskPaneConsumer
    {
        // ProgID of the ActiveX UserControl that Office hosts inside the pane.
        internal const string PaneProgId = "WordxMonaco.MonacoPane";

        private Word.Application _word;
        private object _ctp;                  // _CustomTaskPane (late-bound)
        private MonacoPaneControl _pane;      // the hosted control instance
        private Bridge _bridge;
        private Office.CommandBarButton _insertButton; // keep alive for its event

        // ----- IDTExtensibility2 -----------------------------------------

        public void OnConnection(object Application, ext_ConnectMode ConnectMode,
                                 object AddInInst, ref Array custom)
        {
            try
            {
                _word = new Word.Application(null, Application);
                _word.WindowSelectionChangeEvent += OnSelectionChange;
            }
            catch (Exception ex)
            {
                Log.Error("OnConnection failed", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                if (_word != null)
                {
                    _word.WindowSelectionChangeEvent -= OnSelectionChange;
                    _word.Dispose();
                    _word = null;
                }
                _ctp = null;
                _pane = null;
                _bridge = null;
            }
            catch (Exception ex)
            {
                Log.Error("OnDisconnection failed", ex);
            }
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom)
        {
            CreateInsertButton();
        }

        public void OnBeginShutdown(ref Array custom) { }

        /// <summary>
        /// Adds an "Insert Code" button to the (legacy) command bar. It shows up
        /// under Word's "Add-ins" ribbon tab.
        /// </summary>
        private void CreateInsertButton()
        {
            try
            {
                var bars = _word.CommandBars;
                var bar = bars["Standard"];
                object miss = System.Type.Missing;
                _insertButton = (Office.CommandBarButton)bar.Controls.Add(
                    MsoControlType.msoControlButton, miss, miss, miss, true);
                _insertButton.Caption = "Insert Code";
                _insertButton.Style = MsoButtonStyle.msoButtonCaption;
                _insertButton.Tag = "WordxMonaco.InsertCode";
                _insertButton.ClickEvent += OnInsertButtonClick;
            }
            catch (Exception ex)
            {
                Log.Error("CreateInsertButton failed", ex);
            }
        }

        private void OnInsertButtonClick(Office.CommandBarButton ctrl, ref bool cancelDefault)
        {
            if (_bridge == null)
            {
                Log.Error("Insert clicked but bridge not ready (task pane not initialized yet).");
                return;
            }
            _bridge.InsertNewBlock();
        }

        // ----- ICustomTaskPaneConsumer -----------------------------------

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            try
            {
                if (CTPFactoryInst == null) return;

                _ctp = CTPFactoryInst.CreateCTP(PaneProgId, "Monaco Editor", Type.Missing);

                dynamic pane = _ctp;
                pane.Width = 480;
                pane.Visible = false;

                // The hosted UserControl instance lives behind ContentControl.
                _pane = pane.ContentControl as MonacoPaneControl;

                if (_pane != null)
                {
                    _bridge = new Bridge(_word, _pane, () => ShowPane(true));
                    _pane.AttachBridge(_bridge);
                }
            }
            catch (Exception ex)
            {
                Log.Error("CTPFactoryAvailable failed", ex);
            }
        }

        // ----- Word events ------------------------------------------------

        private void OnSelectionChange(Word.Selection sel)
        {
            try
            {
                _bridge?.OnSelectionChanged(sel);
            }
            catch (Exception ex)
            {
                Log.Error("OnSelectionChange failed", ex);
            }
        }

        // ----- Pane helpers ----------------------------------------------

        internal void ShowPane(bool visible)
        {
            if (_ctp == null) return;
            try { ((dynamic)_ctp).Visible = visible; }
            catch (Exception ex) { Log.Error("ShowPane failed", ex); }
        }

        // ----- COM (un)registration --------------------------------------
        // Adds the HKCU Office add-in key so Word loads us on startup.

        private const string AddinKey =
            @"Software\Microsoft\Office\Word\Addins\WordxMonaco.Connect";

        [ComRegisterFunction]
        public static void RegisterFunction(Type t)
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(AddinKey))
            {
                key.SetValue("FriendlyName", "Word x Monaco");
                key.SetValue("Description", "Monaco code blocks for Word");
                key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                key.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
            }
        }

        [ComUnregisterFunction]
        public static void UnregisterFunction(Type t)
        {
            try { Registry.CurrentUser.DeleteSubKey(AddinKey, false); }
            catch { /* ignore */ }
        }
    }
}
