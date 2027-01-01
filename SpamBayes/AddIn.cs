using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

[assembly: AssemblyTitle("SpamBayes for Outlook 2021 (64-bit)")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.5.2.0")]
[assembly: ComVisible(false)]

namespace SpamBayes
{
    [ComVisible(true), Guid("6CEF4C99-4455-4BC2-BC3E-017BF06FC2E8")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCommands
    {
        [DispId(1)]
        void RunCommand(Office.IRibbonControl control);
        [DispId(2)]
        void RibbonLoaded(Office.IRibbonUI ribbon);
        [DispId(3)]
        string SettingsLabel(Office.IRibbonControl control);
    }

    [ComVisible(true), Guid("DA39067B-C085-473A-B782-49ECEC64E1D7")]
    [ProgId(AddIn.ProgramId), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonCommands))]
    public sealed class AddIn : IDTExtensibility2, Office.IRibbonExtensibility, IRibbonCommands
    {
        internal const string ProgramId = Settings.ProfileRoot;
        private Outlook.Application application;
        private MailSession session;
        private Office.IRibbonUI ribbon;
        private bool busy, quitting, subscribed;
        private Exception startupError;

        public void RibbonLoaded(Office.IRibbonUI value) { ribbon = value; }

        public string SettingsLabel(Office.IRibbonControl control)
        {
            return startupError != null || (session != null && session.NeedsAttention)
                ? "Settings (!)" : "Settings";
        }

        private void RefreshLabel()
        {
            try { if (!quitting && ribbon != null) ribbon.InvalidateControl("SbSettings"); }
            catch (COMException ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
        }

        public string GetCustomUI(string ribbonId)
        {
            if (ribbonId != "Microsoft.Outlook.Explorer") return null;
            using (var stream = typeof(AddIn).Assembly.GetManifestResourceStream("SpamBayes.Ribbon.xml"))
            using (var reader = new StreamReader(stream)) return reader.ReadToEnd();
        }

        public void OnConnection(object applicationObject, ext_ConnectMode mode, object addIn, ref Array custom)
        {
            application = (Outlook.Application)applicationObject;
            quitting = false;
            try
            {
                ((Outlook.ApplicationEvents_11_Event)application).Quit += OnQuit;
                subscribed = true;
            }
            catch (COMException ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
            if (mode != ext_ConnectMode.ext_cm_Startup) Start();
        }

        public void OnStartupComplete(ref Array custom) { Start(); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Stop(); }
        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) { Stop(); }

        // Fast shutdown can skip both IDTExtensibility2 callbacks. Pending
        // actions are logged as observed. Do no COM or disk work here.
        private void OnQuit()
        {
            quitting = true;
            if (session != null) session.BeginQuit();
        }

        private void Start()
        {
            if (application == null || session != null || quitting) return;
            var elapsed = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                session = new MailSession(application, notify: RefreshLabel);
                session.StartupMilliseconds = elapsed.ElapsedMilliseconds;
                startupError = null;
            }
            catch (Exception ex) { startupError = ex; }
            System.Diagnostics.Trace.WriteLine("SpamBayes startup (ms) " + elapsed.ElapsedMilliseconds);
            RefreshLabel();
        }

        private void Stop()
        {
            try
            {
                if (subscribed && !quitting)
                {
                    try { ((Outlook.ApplicationEvents_11_Event)application).Quit -= OnQuit; }
                    catch (COMException ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
                }
                if (session != null) session.Dispose();
            }
            catch (Exception ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
            finally { subscribed = false; session = null; ribbon = null; application = null; }
        }

        public void RunCommand(Office.IRibbonControl control)
        {
            if (busy || quitting) return;
            busy = true;
            object context = null;
            try
            {
                Start();
                if (startupError != null) { Error("Cannot open the profile. Filtering is off.", startupError); return; }
                if (session != null)
                {
                    context = control.Context;
                    session.Run(control.Id, context as Outlook.Explorer);
                }
            }
            catch (Exception ex) { Error("Could not complete the command.", ex); }
            finally { busy = false; Mail.Release(context); }
        }

        internal static void Error(string message, Exception error)
        {
            MessageBox.Show(DialogOwner.For(null), message + "\r\n\r\n" + error.Message, "SpamBayes",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }
}
