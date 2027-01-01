using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Com = System.Runtime.InteropServices.ComTypes;
using Outlook = Microsoft.Office.Interop.Outlook;

internal static class OutlookTests
{
    public static void HostChecks()
    {
        Tests.Check(OutlookHost.IsSupported("HomeBusiness2021Retail", "x64", 16), "Outlook 2021 retail");
        Tests.Check(OutlookHost.IsSupported("VisioPro2021Volume, ProPlus2021Volume", "x64", 16), "Office LTSC");
        Tests.Check(!OutlookHost.IsSupported("HomeBusiness2021Retail", "x86", 16), "Wrong architecture");
        Tests.Check(!OutlookHost.IsSupported("HomeBusiness2021Retail", "x64", 15), "Wrong executable");
        Tests.Check(!OutlookHost.IsSupported("HomeBusiness2019Retail,VisioPro2021Retail", "x64", 16),
                    "Unrelated Office product");
        Tests.Check(!OutlookHost.IsSupported("O365ProPlusRetail", "x64", 16), "Different edition");
    }

    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, PreserveSig = false)]
    private static extern void LoadTypeLibEx(string fileName, int registration, out Com.ITypeLib library);

    public static void InstalledOffice(Assembly addin)
    {
        string executable = OutlookHost.Verify();
        Console.WriteLine("Detected x64 Outlook 2021 build " + FileVersionInfo.GetVersionInfo(executable).FileVersion);
        string directory = Path.GetDirectoryName(executable);
        CheckLibrary(addin, "Microsoft.Office.Interop.Outlook", Path.Combine(directory, "MSOUTL.OLB"));
        CheckLibrary(addin, "Microsoft.Office.Core", Path.Combine(Path.GetDirectoryName(directory),
            @"vfs\ProgramFilesCommonX64\Microsoft Shared\Office16\MSO.DLL"));
    }

    // Match the interfaces actually embedded in the shipping DLL to the type
    // libraries that came with the installed copy of Office. Never register them.
    private static void CheckLibrary(Assembly addin, string ns, string path)
    {
        const int RegKindNone = 2;
        Com.ITypeLib library;
        LoadTypeLibEx(path, RegKindNone, out library);
        int checkedMembers = 0;
        try
        {
            foreach (var type in addin.GetTypes().Where(t => t.Namespace == ns && t.IsInterface && t.IsImport))
            {
                var methods = type.GetMethods();
                // The managed event adapter has no native interface. The source
                // interface (ItemsEvents) is checked alongside the other types.
                if (methods.Length == 0 || type.IsDefined(typeof(ComEventInterfaceAttribute), false)) continue;
                Guid guid = type.GUID;
                Com.ITypeInfo info;
                library.GetTypeInfoOfGuid(ref guid, out info);
                try
                {
                    foreach (var method in methods)
                    {
                        string name = method.IsSpecialName ? method.Name.Substring(4) : method.Name;
                        var member = method.IsSpecialName ? (MemberInfo)type.GetProperty(name) : method;
                        var expected = method.GetCustomAttribute<DispIdAttribute>() ??
                                       member.GetCustomAttribute<DispIdAttribute>();
                        if (expected == null) throw new Exception("No dispatch ID for " + type.Name + "." + name);
                        var ids = new int[1];
                        try { info.GetIDsOfNames(new[] { name }, 1, ids); }
                        catch (COMException ex) { throw new Exception("Missing " + type.Name + "." + name, ex); }
                        if (method.Name == "get_Item" && expected.Value == 0)
                            VerifyIndexer(info, method, ids[0]);
                        else
                            Tests.Check(ids[0] == expected.Value, "Unexpected dispatch ID for " + type.Name + "." + name);
                        checkedMembers++;
                    }
                }
                finally { Marshal.ReleaseComObject(info); }
            }
        }
        finally { Marshal.ReleaseComObject(library); }
        Tests.Check(checkedMembers > 0, "No interfaces checked in " + path);
        Console.WriteLine("Matched {0} COM members in {1}.", checkedMembers, Path.GetFileName(path));
    }

    private static void VerifyIndexer(Com.ITypeInfo info, MethodInfo method, int nativeId)
    {
        // The PIA exposes Selection.Item and Attachments.Item as default
        // indexers (DISPID 0). Outlook calls the named Item method (DISPID 81)
        // through the dual interface. Verify the actual x64 vtable slot.
        int slot = Marshal.GetComSlotForMethodInfo(method);
        IntPtr pointer;
        info.GetFuncDesc(slot, out pointer);
        try
        {
            var desc = (Com.FUNCDESC)Marshal.PtrToStructure(pointer, typeof(Com.FUNCDESC));
            Tests.Check(desc.oVft == slot * IntPtr.Size && desc.memid == nativeId && nativeId == 81 &&
                desc.cParams == method.GetParameters().Length, "Unexpected indexer for " + method.DeclaringType.Name);
        }
        finally { info.ReleaseFuncDesc(pointer); }
    }

    // Outlook is single-instance. Its automation class can return the running
    // application even when it is absent from the Running Object Table.
    private static Outlook.Application RunningApplication()
    {
        try { return (Outlook.Application)Marshal.GetActiveObject("Outlook.Application"); }
        catch (COMException ex)
        {
            const int Unavailable = unchecked((int)0x800401E3);
            if (ex.ErrorCode != Unavailable) throw;
            int sessionId = Process.GetCurrentProcess().SessionId;
            if (!Process.GetProcessesByName("OUTLOOK").Any(p => p.SessionId == sessionId && !p.HasExited))
                throw new InvalidOperationException("Open Outlook before running the live test.");
            return new Outlook.Application();
        }
    }

    // No messages are enumerated, no filtering is started and no add-in data is written.
    public static void Live()
    {
        var app = RunningApplication();
        Outlook.NameSpace session = null;
        Outlook.MAPIFolder inbox = null;
        try
        {
            Tests.Check(new Version(app.Version).Major == 16, "Unexpected running Outlook version");
            session = app.Session;
            inbox = session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
            Tests.Check(inbox.DefaultItemType == Outlook.OlItemType.olMailItem, "Inbox type");
            var events = new SpamBayes.FolderEvents();
            var removeMoves = events.Moves(inbox, delegate(object item, Outlook.MAPIFolder to, ref bool cancel) { });
            try
            {
                var removeArrivals = events.Arrivals(inbox, delegate(object item) { });
                removeArrivals();
            }
            finally { removeMoves(); }
            Console.WriteLine("Connected to Outlook and verified BeforeItemMove and ItemAdd subscription and removal.");
        }
        finally
        {
            SpamBayes.Mail.Release(inbox);
            SpamBayes.Mail.Release(session);
            SpamBayes.Mail.Release(app);
        }
    }
}
