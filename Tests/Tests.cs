using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml.Linq;
using SpamBayes;

internal static class Tests
{
    private static int checks;
    public static void Check(bool pass, string label)
    {
        if (!pass) throw new Exception(label);
        checks++;
    }

    internal static void Fails<T>(Action action) where T : Exception
    {
        try { action(); }
        catch (T) { checks++; return; }
        throw new Exception("Expected " + typeof(T).Name);
    }

    private static void Near(double actual, double expected)
    {
        Check(Math.Abs(actual - expected) < 1e-12, actual + " != " + expected);
    }

    [STAThread]
    public static int Main(string[] args)
    {
        string root = Path.Combine(Path.GetTempPath(), "SpamBayesTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            ClassifierTests();
            HeaderTests.Run();
            CoverageTests.Run(root);
            StoreTests(root);
            RetentionTests.Run(root);
            SettingsTests(root);
            DialogTests(root);
            MoveAlertTests(root);
            var addin = ComTests(Path.GetFullPath(args[0]));
            MailboxTests.Run(root);
            OutlookTests.HostChecks();
            if (args.Contains("/outlook")) OutlookTests.InstalledOffice(addin);
            if (args.Contains("/live")) OutlookTests.Live();
            Console.WriteLine("PASS: {0} checks ({1}-bit)", checks, IntPtr.Size * 8);
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
        finally { Directory.Delete(root, true); }
    }

    private static void ClassifierTests()
    {
        var model = new Classifier();
        var tokens = Tokenizer.Extract("Try CASH!!", "CASH cash https://foo.example/offer hi",
            "A@Company.COM", "Ada", new[] { "quote.PDF" });
        foreach (string token in new[] { "subject:CASH", "subject:!!", "from:addr:company.com",
                                         "from:name:ada", "proto:https", "url:example", "attachment:.pdf" })
            Check(tokens.Contains(token), "Missing " + token);
        Check(tokens.Count(t => t == "cash") == 1 && !tokens.Contains("hi"), "Deduplication");
        Near(model.Evaluate(tokens).Probability, 0.5);
        model.Learn(new Example("1", true, new[] { "cash", "cash", "prize", "common" }));
        Check(!model.Ready, "One class");
        model.Learn(new Example("2", false, new[] { "agenda", "report", "common" }));
        Check(model.Ready, "Two classes");
        Near(model.Evaluate(new[] { "common" }).Probability, 0.5);
        double p = 1.225 / 1.45;
        Near(model.Evaluate(new[] { "cash", "cash" }).Probability, p);
        Near(model.Evaluate(new[] { "agenda" }).Probability, 1 - p);
        Near(model.Evaluate(new[] { "cash", "agenda" }).Probability, 0.5);
        // Closed form for two equally strong clues, df=4.
        double h = p * p, s = (1 - p) * (1 - p);
        Near(model.Evaluate(new[] { "cash", "prize" }).Probability,
            (1 + h * (1 - Math.Log(h)) - s * (1 - Math.Log(s))) / 2);
        model.Learn(new Example("1", true, new[] { "cash" }));
        Check(model.Spam == 1 && model.Evaluate(new[] { "prize" }).Clues.Length == 0, "Retrain replaces");
        model.Learn(new Example("1", false, new[] { "cash" }));
        Check(model.Good == 2 && model.Spam == 0 && model.Label("1") == false, "Correction");
        var many = Enumerable.Range(1, 1000).Select(i => "tok" + i).ToArray();
        model.Learn(new Example("3", true, many));
        var score = model.Evaluate(many);
        Check(score.Clues.Length == 150 && score.Probability > 0.999 && score.Probability <= 1, "Strong clues");
        model.Learn(new Example("4", false, new[] { "tok1" }));
        Near(model.Evaluate(new[] { "tok1" }).Probability, (0.225 + 2 * 0.75) / 2.45);
        Check(Tokenizer.Extract("", string.Join(" ", Enumerable.Range(10000, 8000)), "", "", new string[0]).Length
            == Tokenizer.MaxTokens, "Bounded tokenizer");
    }

    private static void StoreTests(string root)
    {
        string path = Path.Combine(root, "test.sb");
        using (var store = new TrainingStore(path))
        {
            Check(!store.Model.Ready && store.Model.Good == 0 && store.Model.Spam == 0, "Fresh database");
            store.Train(new[] { new Example("a", false, new[] { "private-token", "caf\u00e9" }),
                                new Example("b", true, new[] { "cash", "removed" }),
                                new Example("c", true, new[] { "cash", "prize" }) });
            Near(store.Model.Evaluate(new[] { "cash" }).Probability, 2.225 / 2.45);
            store.Train(new[] { new Example("b", false, new[] { "meeting" }) });
            Fails<IOException>(() => new TrainingStore(path).Dispose());
        }
        Check(!Encoding.UTF8.GetString(File.ReadAllBytes(path)).Contains("private-token"), "Plaintext");
        using (var store = new TrainingStore(path))
        {
            Check(store.Model.Spam == 1 && store.Model.Good == 2, "Replay totals");
            Check(store.Model.Label("b") == false, "Replay corrected label");
            Near(store.Model.Evaluate(new[] { "cash" }).Probability, 1.225 / 1.45);
            Near(store.Model.Evaluate(new[] { "caf\u00e9" }).Probability, .225 / 1.45);
            Near(store.Model.Evaluate(new[] { "removed" }).Probability, .5);
        }
        using (var output = File.OpenWrite(path)) output.SetLength(output.Length - 1);
        Fails<InvalidDataException>(() => new TrainingStore(path).Dispose());
        using (var store = new TrainingStore(path, true))
        {
            Check(store.NeedsRecovery && store.Model.Spam == 2 && store.Model.Good == 1,
                  "Interrupted payload leaves earlier records available for recovery");
            Fails<InvalidOperationException>(() => store.Train(new[] { new Example("d", false, new[] { "report" }) }));
            store.RecoverPrefix();
            store.Train(new[] { new Example("d", false, new[] { "report" }) });
        }
        using (var store = new TrainingStore(path))
            Check(store.Model.Label("d") == false, "Append after recovery survives restart");
        SnapshotTests(root, File.ReadAllBytes(path));
        byte[] bad = { 4, 0, 0, 0, 1, 2, 3, 4 };
        File.WriteAllBytes(path, bad);
        Fails<System.Security.Cryptography.CryptographicException>(() => new TrainingStore(path, true).Dispose());
        Check(File.ReadAllBytes(path).SequenceEqual(bad), "Unprotect error never initiates tail recovery");
        Array.Clear(bad, 0, 4);
        File.WriteAllBytes(path, bad);
        Fails<InvalidDataException>(() => new TrainingStore(path, true).Dispose());
        Check(File.ReadAllBytes(path).SequenceEqual(bad), "Invalid record length cannot be auto-repaired");
    }

    private static void SnapshotTests(string root, byte[] valid)
    {
        string path = Path.Combine(root, "snapshot.sb");
        string backup = path + ".lastgood";
        File.WriteAllBytes(path, valid);
        using (var store = new TrainingStore(path, true))
        {
            Check(!store.BackupFailed && File.ReadAllBytes(backup).SequenceEqual(valid),
                  "Successful load snapshots the protected records");
            store.Train(new[] { new Example("e", true, new[] { "lottery" }) });
        }
        byte[] newer = File.ReadAllBytes(path);
        using (File.Open(backup, FileMode.Open, FileAccess.Read, FileShare.Read))
        using (var store = new TrainingStore(path, true))
            Check(store.BackupFailed && store.Model.Label("e") == true && File.ReadAllBytes(backup).SequenceEqual(valid),
                  "Locked snapshot reports failure without losing the previous backup or model");
        using (var store = new TrainingStore(path, true))
            Check(!store.BackupFailed && File.ReadAllBytes(backup).SequenceEqual(newer),
                  "New good load replaces the previous backup");
        Check(Directory.GetFiles(root, "snapshot.sb.lastgood*").Length == 1, "Keep one snapshot");

        foreach (int length in new[] { 2, 4, 16, 20000 })
        {
            byte[] padded = valid.Concat(new byte[length]).ToArray();
            File.WriteAllBytes(path, padded);
            Fails<InvalidDataException>(() => new TrainingStore(path).Dispose());
            using (var store = new TrainingStore(path, true))
                Check(store.NeedsRecovery && store.Model.Label("d") == false, "Confirmed recovery for zero tail " + length);
            Check(File.ReadAllBytes(path).SequenceEqual(padded) && File.ReadAllBytes(backup).SequenceEqual(newer),
                  "No writes to database or snapshot before confirmation");
        }
        byte[] mixed = File.ReadAllBytes(path);
        mixed[mixed.Length - 1] = 1;
        File.WriteAllBytes(path, mixed);
        Fails<InvalidDataException>(() => new TrainingStore(path, true).Dispose());
        File.WriteAllBytes(path, new byte[16]);
        Fails<InvalidDataException>(() => new TrainingStore(path, true).Dispose());
        Check(File.ReadAllBytes(backup).SequenceEqual(newer), "Bad length or no prefix preserves previous snapshot");

        byte[] interrupted = valid.Concat(new byte[16]).ToArray();
        File.WriteAllBytes(path, interrupted);
        using (var store = new TrainingStore(path, true))
        {
            using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                Fails<IOException>(store.RecoverPrefix);
            Check(store.NeedsRecovery && File.ReadAllBytes(path).SequenceEqual(interrupted),
                  "Transient replace failure keeps recovery paused");
            byte[] changed = (byte[])interrupted.Clone();
            changed[changed.Length - 1] = 1;
            File.WriteAllBytes(path, changed);
            Fails<InvalidDataException>(store.RecoverPrefix);
            Check(store.NeedsRecovery && File.ReadAllBytes(path).SequenceEqual(changed),
                  "Retry cannot overwrite a database changed while unlocked");
            File.WriteAllBytes(path, interrupted);
            string original = Directory.GetFiles(root, "snapshot.sb.*.bak").Single();
            File.WriteAllBytes(original, changed);
            Fails<InvalidDataException>(store.RecoverPrefix);
            Check(store.NeedsRecovery, "A changed backup also prevents installation");
            File.WriteAllBytes(original, interrupted);
            store.RecoverPrefix();
            Check(!store.NeedsRecovery && File.ReadAllBytes(backup).SequenceEqual(valid),
                  "Recovered zero tail creates a verified snapshot");
        }
        Check(File.ReadAllBytes(path).SequenceEqual(valid) &&
              File.ReadAllBytes(Directory.GetFiles(root, "snapshot.sb.*.bak").Single()).SequenceEqual(interrupted) &&
              Directory.GetFiles(root, "snapshot.sb.*.verified").Length == 0,
              "Retry installs the exact prefix, retains the full original once and removes temporary files");
    }

    public static FolderRef Folder(string name)
    {
        return new FolderRef { StoreId = "store", Id = name, Path = name };
    }

    private static void SettingsTests(string root)
    {
        string path = Path.Combine(root, "settings.xml");
        var opts = Settings.Load(path, Folder("Inbox"));
        Check(!opts.Automatic && !opts.MoveSpam && !opts.MoveUnsure && !opts.MineReceived, "Defaults");
        opts.MoveSpam = opts.MoveUnsure = true;
        Fails<InvalidDataException>(opts.Validate);
        opts.Spam = Folder("Inbox");
        opts.Unsure = Folder("Unsure");
        Fails<InvalidDataException>(opts.Validate);
        opts.Spam = Folder("Spam");
        opts.Spam.StoreId = "different";
        Fails<InvalidDataException>(opts.Validate);
        opts.Spam = Folder("Spam");
        opts.UnsureAt = 90;
        Fails<InvalidDataException>(opts.Validate);
        opts.UnsureAt = 20;
        opts.Save(path);
        opts.Automatic = opts.MineReceived = true;
        opts.Save(path);
        opts = Settings.Load(path, null);
        Check(opts.Automatic && opts.MineReceived && opts.MoveSpam && opts.MoveUnsure && opts.Watch.Id == "Inbox", "Settings");
        var routes = new[] { opts.Watch, opts.Spam, opts.Unsure, Folder("Other") };
        foreach (var from in routes)
        foreach (var to in routes)
        {
            bool? expected = null;
            if (from == opts.Watch && to == opts.Spam || from == opts.Unsure && to == opts.Spam) expected = true;
                if ((from == opts.Spam || from == opts.Unsure) && to == opts.Watch) expected = false;
            Check(opts.MoveLabel(Folder(from.Id), Folder(to.Id)) == expected, from.Id + " -> " + to.Id);
        }
        var foreign = Folder("Spam");
        foreign.StoreId = "another-store";
        Check(opts.MoveLabel(opts.Watch, foreign) == null && opts.MoveLabel(foreign, opts.Watch) == null,
              "Same folder ID in a different store");
        Check(opts.MoveLabel(opts.Spam, null) == null, "Permanent deletion");
        var score = new Score { Probability = .9, Clues = new[] { new Clue() } };
        Check(opts.Destination(score, true, null) == opts.Spam, "Exact spam cutoff");
        Check(opts.Destination(score, false, null) == null, "Cold start");
        Check(opts.Destination(score, true, false) == null, "Recovered item");
        score.Probability = .2;
        Check(opts.Destination(score, true, null) == opts.Unsure, "Exact unsure cutoff");
        score.Probability = .199;
        Check(opts.Destination(score, true, null) == null, "Good mail");
        score.Probability = .5;
        score.Clues = new Clue[0];
        Check(opts.Destination(score, true, null) == null, "Unknown mail");
    }

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int GetIds(IntPtr self, ref Guid riid, ref IntPtr names, uint count, uint locale, out int id);

    private static void DialogTests(string root)
    {
        var log = new ActivityLog(Path.Combine(root, "dialog"));
        var item = new Activity("Automatic", Folder("Inbox"), "id");
        log.Write(item, "Test");
        string file = Directory.GetFiles(Path.Combine(root, "dialog", "Activity")).Single();
        using (File.Open(file, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            Fails<IOException>(() => log.Write(item, "Locked"));
            Check(log.Error != null, "Active write failure reported");
            Fails<InvalidDataException>(() => log.Run(item, () => { throw new InvalidDataException("Original"); }));
        }
        log.Write(item, "Resumed");
        Check(log.Error == null && log.HadError, "Previous log failure distinguished from current status");
        string notices = string.Join(Environment.NewLine, Enumerable.Repeat(
            "Storage is unavailable. Check the activity log for earlier records.", 5));
        foreach (bool recovery in new[] { false, true })
        using (var dialog = new SettingsDialog(new Settings { Watch = Folder("Inbox") }, "Status", notices,
            new Classifier(), () => null, log, s => { }, recovery ? (Action)(() => { }) : null))
        {
            var notice = dialog.Controls.OfType<System.Windows.Forms.Label>().Single(l => l.Text == notices);
            Check(notice.Height >= notice.GetPreferredSize(new System.Drawing.Size(notice.Width, 0)).Height &&
                  notice.Bottom < dialog.Controls.OfType<System.Windows.Forms.Button>().Single(b => b.Text == "Save").Top,
                  "Multiple notices remain legible above the buttons");
            Check(dialog.Controls.OfType<System.Windows.Forms.Button>().Single(b => b.Text == "Save").Enabled != recovery,
                "Recovery blocks ordinary settings save");
            Check(dialog.Controls.OfType<System.Windows.Forms.Button>().Any(b => b.Text == "Recover training...") == recovery,
                "Only offer recovery if an incomplete tail exists");
            Check(dialog.Controls.OfType<System.Windows.Forms.Label>().Any(l => l.Text.Contains("Unsure to Monitor")),
                "Settings lists the Unsure recovery route");
            var routing = dialog.Controls.OfType<System.Windows.Forms.CheckBox>().Single(c => c.Text.Contains("Received"));
            Check(!routing.Checked && routing.Enabled != recovery, "Detailed routing is opt-in and disabled during recovery");
            routing.Checked = true;
            Check(dialog.Value.MineReceived, "Received setting is connected");
            if (!recovery)
                Check(dialog.Controls.OfType<System.Windows.Forms.Label>().Any(l => l.Text.Contains("50 active")),
                      "Settings identifies the minimum for score-based filing");
            var limits = dialog.Controls.OfType<System.Windows.Forms.NumericUpDown>().Where(f => f.AccessibleName != null).ToList();
            Check(limits.Count == 2 && limits.All(f => f.Minimum == 1 && f.Value == 1000 && f.Enabled != recovery),
                  "Independent default limits are disabled during recovery");
            limits.Single(f => f.AccessibleName == "Good mail limit").Value = 321;
            limits.Single(f => f.AccessibleName == "Spam limit").Value = 456;
            Check(dialog.Value.GoodLimit == 321 && dialog.Value.SpamLimit == 456,
                  "Both retention controls update their own setting");
            dialog.Scale(new System.Drawing.SizeF(1.5f, 1.5f));
            Check(dialog.Controls.Cast<System.Windows.Forms.Control>().All(c => dialog.ClientRectangle.Contains(c.Bounds)),
                "Scaled controls stay in bounds");
        }
    }

    private static void MoveAlertTests(string root)
    {
        var folder = Directory.CreateDirectory(Path.Combine(root, "alerts")).FullName;
        var alerts = new MoveAlerts(folder);
        alerts.Record();
        string path = Directory.GetFiles(folder).Single();
        using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            alerts.Record();
            Check(alerts.Count == 2 && alerts.Error != null, "Write failure retains the in-memory count");
        }
        alerts.Record();
        Check(alerts.Count == 3 && alerts.Error == null && new MoveAlerts(folder).Count == 3,
              "Next successful save includes the missed notice");
        using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            alerts = new MoveAlerts(folder);
            Check(alerts.Error != null, "Blocked alert load remains visible");
        }
        alerts.RetryRead();
        Check(alerts.Count == 3 && alerts.Error == null, "Retry reading alerts in Settings after release");
        using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            alerts.Acknowledge(3);
            Check(alerts.Error != null && alerts.Count == 3, "Locked alert file stays pending");
        }
        new MoveAlerts(folder).Record();
        alerts.Acknowledge(3);
        Check(alerts.Count == 4 && new MoveAlerts(folder).Count == 4, "A stale acknowledgment cannot clear newer alerts");
        alerts.Acknowledge(4);
        Check(alerts.Error == null && new MoveAlerts(folder).Count == 0, "Acknowledgment persists after retry");
    }

    private static Assembly ComTests(string path)
    {
        Check(Environment.Is64BitProcess, "x64 test process");
        Type server = Type.GetTypeFromProgID("SpamBayes.Outlook2021", true);
        object addin = Activator.CreateInstance(server);
        Assembly assembly = addin.GetType().Assembly;
        Check(string.Equals(assembly.Location, path, StringComparison.OrdinalIgnoreCase), "COM activation");
        Check(assembly.GetName().GetPublicKeyToken().Length != 0, "Strong name");
        Check(assembly.GetName().ProcessorArchitecture == ProcessorArchitecture.Amd64, "x64 add-in");
        Check(assembly.GetCustomAttribute<System.Runtime.Versioning.TargetFrameworkAttribute>().FrameworkName
            == ".NETFramework,Version=v4.8", ".NET Framework 4.8");
        Check(assembly.GetReferencedAssemblies().All(a => a.Name == "mscorlib" || a.Name.StartsWith("System")),
              "Unexpected runtime dependency");
        Type type = assembly.GetType("SpamBayes.AddIn", true);
        Check(Marshal.GenerateProgIdForType(type) == "SpamBayes.Outlook2021", "ProgId");
        var method = type.GetMethod("GetCustomUI");
        Check(method.Invoke(addin, new object[] { "Microsoft.Outlook.Mail.Read" }) == null, "Explorer only");
        var xml = XDocument.Parse((string)method.Invoke(addin, new object[] { "Microsoft.Outlook.Explorer" }));
        var commands = xml.Descendants(xml.Root.Name.Namespace + "button").ToArray();
        Check(commands.Length == 7 && commands.All(x => (string)x.Attribute("onAction") == "RunCommand"), "Ribbon");
        Check((string)xml.Root.Attribute("onLoad") == "RibbonLoaded" &&
              commands.Any(x => (string)x.Attribute("getLabel") == "SettingsLabel"), "Status label wired");

        IntPtr dispatch = Marshal.GetIDispatchForObject(addin);
        try
        {
            foreach (string iid in new[] { "B65AD801-ABAF-11D0-BB8B-00A0C90F2744", "000C0396-0000-0000-C000-000000000046" })
            {
                Guid id = new Guid(iid);
                IntPtr pointer;
                Check(Marshal.QueryInterface(dispatch, ref id, out pointer) == 0, iid);
                Marshal.Release(pointer);
            }
            // Ask the actual COM callable wrapper to resolve the Office callback.
            IntPtr table = Marshal.ReadIntPtr(dispatch);
            var lookup = (GetIds)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(table, 5 * IntPtr.Size),
                                                                      typeof(GetIds));
            string[] callbacks = { "RunCommand", "RibbonLoaded", "SettingsLabel" };
            for (int i = 0; i < callbacks.Length; i++)
            {
                IntPtr name = Marshal.StringToCoTaskMemUni(callbacks[i]);
                try
                {
                    Guid empty = Guid.Empty;
                    int id;
                    Check(lookup(dispatch, ref empty, ref name, 1, 1033, out id) == 0 && id == i + 1, callbacks[i]);
                }
                finally { Marshal.FreeCoTaskMem(name); }
            }
        }
        finally { Marshal.Release(dispatch); }
        return assembly;
    }
}
