using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using SpamBayes;

[assembly: AssemblyTitle("SpamBayes offline training refresh")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.5.2.0")]

namespace RefreshTraining
{
    internal static class Program
    {
        private const string Usage =
            "RefreshTraining.exe [--profile NAME | --data-dir DIR] [--apply] FILE.pst [MORE.pst ...]\r\n" +
            "Close Outlook first. PST files are opened read-only. Default is preview only.\r\n" +
            "With --apply, save a backup and update training.sb for SpamBayes 1.5.2 or newer.\r\n" +
            "If there is just one local training profile, it is selected automatically.\r\n" +
            "DIR is the directory containing training.sb and settings.xml.";

        private static int Main(string[] args)
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            if (args.Length == 1 && (args[0] == "--help" || args[0] == "/?"))
            {
                Console.WriteLine(Usage);
                return 0;
            }
            bool apply = false;
            string profile = null, directory = null;
            var files = new List<string>();
            for (int i = 0; i < args.Length; ++i)
            {
                string arg = args[i];
                if (arg == "--apply" && !apply) apply = true;
                else if (arg == "--profile" || arg == "--data-dir")
                {
                    if (profile != null || directory != null || ++i == args.Length ||
                        string.IsNullOrWhiteSpace(args[i]) || args[i].StartsWith("--", StringComparison.Ordinal))
                        return BadUsage();
                    if (arg == "--profile") profile = args[i];
                    else directory = args[i];
                }
                else if (arg.StartsWith("-", StringComparison.Ordinal) || string.IsNullOrWhiteSpace(arg))
                    return BadUsage();
                else files.Add(arg);
            }
            if (files.Count == 0) return BadUsage();
            try
            {
                directory = directory == null ? FindProfile(profile) : Path.GetFullPath(directory);
                Run(directory, files, apply);
                return 0;
            }
            catch (Exception ex)
            {
                if (ex is IOException && ((ex.HResult & 0xffff) == 32 || (ex.HResult & 0xffff) == 33))
                    Console.Error.WriteLine("File in use. Close Outlook and other programs using the PST or training data.");
                Console.Error.WriteLine("Refresh failed. " + ex.Message);
                return 1;
            }
        }

        private static int BadUsage()
        {
            Console.Error.WriteLine(Usage);
            return 2;
        }

        private static string FindProfile(string profile)
        {
            string root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                                       Settings.ProfileRoot);
            if (profile != null) return Path.Combine(root, Settings.ProfileId(profile));
            var profiles = Directory.Exists(root) ? Directory.GetDirectories(root)
                .Where(d => Path.GetFileName(d).Length == 24 && Path.GetFileName(d).All(Uri.IsHexDigit) &&
                            File.Exists(Path.Combine(d, "training.sb"))).ToArray() : new string[0];
            if (profiles.Length == 0) throw new FileNotFoundException("No training profile found. Use --data-dir DIR.");
            if (profiles.Length != 1)
                throw new InvalidOperationException("Several profiles found. Specify --profile NAME or --data-dir DIR.");
            return profiles[0];
        }

        private static void Run(string directory, List<string> files, bool apply)
        {
            string path = Path.Combine(directory, "training.sb");
            string config = Path.Combine(directory, "settings.xml");
            Console.WriteLine("{0}  {1}", apply ? "Apply" : "Preview", path);
            // Keep Outlook and other writers out throughout the scan. Load
            // strictly, without recovery, backup rotation or implicit creation.
            using (var input = File.OpenRead(path))
            using (var settingsLock = File.Exists(config) ? File.OpenRead(config) : null)
            {
                Settings settings = Settings.Load(config, null);
                using (var store = new TrainingStore(input, settings.GoodLimit, settings.SpamLimit))
                {
                    var model = store.Model;
                    var plan = new HeaderRefresh(model, settings.MineReceived);
                    Console.WriteLine("Limits: {0:N0} good, {1:N0} spam. Older examples keep labels only.",
                                      model.GoodLimit, model.SpamLimit);
                    Console.WriteLine("Active: {0:N0} good, {1:N0} spam. Labels only: {2:N0}.",
                                      model.Good, model.Spam, model.LabelOnly);
                    Console.WriteLine("Already have headers: {0:N0}. Detailed Received clues: {1}.",
                        model.Good + model.Spam - plan.Pending, settings.MineReceived ? "on" : "off");
                    if (plan.Pending > 0)
                    {
                        foreach (string file in files)
                        {
                            Console.WriteLine("Reading {0}", file);
                            plan.Scan(file);
                        }
                    }
                    int good = Report("Good", plan.Coverage(false));
                    int spam = Report("Spam", plan.Coverage(true));
                    Console.WriteLine(Classifier.GroupReady(good, spam)
                        ? "Header clues will contribute to scoring after refresh."
                        : "Header clues will wait for at least " + Classifier.MinimumForGroup +
                          " active messages with headers in each class. Other clues remain available.");
                    if (plan.Pending == 0) { Console.WriteLine("No updates needed."); return; }
                    var total = plan.Coverage();
                    int changed = total.Matched;
                    Console.WriteLine("Matched for update: {0:N0}. Not found: {1:N0}. No usable headers: {2:N0}. Conflicting copies: {3:N0}.",
                                      changed, total.Missing, total.NoHeaders, total.Conflicts);
                    if (changed == 0) { Console.WriteLine("No changes made."); return; }
                    if (!apply)
                    {
                        Console.WriteLine("Preview only. Run again with --apply to update training.sb for SpamBayes 1.5.2.");
                        return;
                    }
                    if (settingsLock == null && File.Exists(config))
                        throw new IOException("Settings changed during the scan. Try again with Outlook closed.");
                    Replace(path, store, plan);
                    Console.WriteLine("Updated {0:N0} active examples. Use SpamBayes 1.5.2 or newer when reopening Outlook.", changed);
                }
            }
        }

        private static int Report(string label, HeaderRefresh.Summary counts)
        {
            int covered = counts.Existing + counts.Matched;
            Console.WriteLine("{0} - headers after refresh: {1:N0} of {2:N0} active ({3:N0} existing, {4:N0} matched).",
                              label, covered, counts.Active, counts.Existing, counts.Matched);
            Console.WriteLine("  Not found: {0:N0}. No usable headers: {1:N0}. Conflicting copies: {2:N0}.",
                              counts.Missing, counts.NoHeaders, counts.Conflicts);
            return covered;
        }

        private static void Replace(string path, TrainingStore store, HeaderRefresh plan)
        {
            string stem = path + ".before-headers-" + DateTime.UtcNow.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture)
                          + "-" + Guid.NewGuid().ToString("N");
            string temp = stem + ".tmp";
            string backup = stem + ".bak";
            try
            {
                using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
                {
                    int blocks = store.WriteSnapshot(output, plan.Snapshot()).Count();
                    output.Flush(true);
                    Console.WriteLine("Verifying {0:N0} protected training blocks...", blocks);
                }
                // Reopen the protected file and compare every key, label and
                // token in order. Windows needs exclusive access to the
                // replacement file itself, so release it after verification.
                using (var verified = new TrainingStore(File.OpenRead(temp), store.Model.GoodLimit, store.Model.SpamLimit))
                using (var actual = verified.Model.Snapshot().GetEnumerator())
                {
                    foreach (var expected in plan.Snapshot())
                    {
                        if (!actual.MoveNext() || !SameExample(expected, actual.Current))
                            throw new InvalidDataException("Training verification failed.");
                    }
                    if (actual.MoveNext()) throw new InvalidDataException("Unexpected training records.");
                }
                // Permit rename of the original during Replace but continue
                // denying any writes or add-in startup throughout the handoff.
                using (var guard = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                {
                    Console.WriteLine("Backup path: {0}", backup);
                    store.Dispose();
                    File.Replace(temp, path, backup);
                }
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }

        private static bool SameExample(Example expected, Example actual)
        {
            return expected.Key == actual.Key && expected.Spam == actual.Spam &&
                (expected.Words == null ? actual.Words == null :
                    actual.Words != null && expected.Words.SequenceEqual(actual.Words));
        }
    }
}
