using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using SpamBayes;

internal static class RetentionTests
{
    private static Example Sample(string key, bool spam, params string[] words)
    {
        return new Example(key, spam, words);
    }

    public static void Run(string root)
    {
        var model = new Classifier(2, 1);
        model.Learn(Sample("a", false, "first"));
        model.Learn(Sample("b", false, "second"));
        model.Learn(Sample("s", true, "spam"));
        model.Evaluate(new[] { "first" });
        model.Label("a");
        model.Learn(Sample("c", false, "third"));
        Tests.Check(model.Good == 2 && model.Spam == 1 && !model.IsActive("a") && model.Label("a") == false &&
                    model.Evaluate(new[] { "first" }).Clues.Length == 0, "Looking up an example never refreshes it");
        model.Learn(Sample("b", false, "replacement"));
        model.Learn(Sample("a", false, "reactivated"));
        Tests.Check(model.IsActive("b") && model.IsActive("a") && !model.IsActive("c") &&
                    model.Evaluate(new[] { "first", "second", "third" }).Clues.Length == 0,
                    "Same-label retraining replaces words and refreshes recency");
        model.Learn(Sample("c", true, "corrected"));
        Tests.Check(model.Good == 2 && model.Spam == 1 && model.LabelOnly == 1 &&
                    model.Label("s") == true && model.Label("c") == true && model.IsActive("c"),
                    "A corrected archived label becomes active and evicts only from its new class");
        model.Learn(Sample("b", true, "changed"));
        Tests.Check(model.Good == 1 && model.Spam == 1 && model.LabelOnly == 2 &&
                    model.Evaluate(new[] { "spam", "replacement", "corrected" }).Clues.Length == 0,
                    "Correction removes old counts without resurrecting expired examples");

        SettingsCompatibility(root);
        LegacyAndCompaction(root);
        FragmentedRecords(root);
        CompactionFailure(root);
        LimitChanges(root);
        RollbackFailure(root);
    }

    private static void SettingsCompatibility(string root)
    {
        string path = Path.Combine(root, "limits.xml");
        var settings = new Settings { Watch = Tests.Folder("Inbox"), GoodLimit = 123, SpamLimit = 456 };
        settings.Save(path);
        var saved = Settings.Load(path, null);
        Tests.Check(saved.GoodLimit == 123 && saved.SpamLimit == 456, "Retention settings round trip independently");
        saved.SpamLimit = 0;
        Tests.Fails<InvalidDataException>(saved.Validate);
        saved.SpamLimit = 1;
        saved.GoodLimit = -1;
        Tests.Fails<InvalidDataException>(saved.Validate);
        var xml = XDocument.Load(path);
        xml.Root.Elements().Where(e => e.Name.LocalName.EndsWith("Limit") || e.Name.LocalName == "MineReceived").Remove();
        xml.Save(path);
        var legacy = Settings.Load(path, null);
        Tests.Check(legacy.GoodLimit == 1000 && legacy.SpamLimit == 1000 && !legacy.MineReceived && legacy.Watch.Id == "Inbox",
                    "Pre-upgrade settings get both defaults without a reset");
    }

    private static void WriteLegacy(string path, Example[] batch)
    {
        using (var buffer = new MemoryStream())
        using (var writer = new BinaryWriter(buffer, Encoding.UTF8))
        {
            writer.Write(1);
            writer.Write(batch.Length);
            foreach (var example in batch)
            {
                writer.Write(example.Key);
                writer.Write(example.Spam);
                writer.Write(example.Words.Length);
                foreach (var token in example.Words) writer.Write(token);
            }
            byte[] data = ProtectedData.Protect(buffer.ToArray(), null, DataProtectionScope.CurrentUser);
            using (var output = new BinaryWriter(File.Create(path)))
            {
                output.Write(data.Length);
                output.Write(data);
            }
        }
    }

    private static int Finish(TrainingStore store)
    {
        int steps = 0;
        while (store.CompactPending && steps < 200)
        {
            store.CompactStep();
            steps++;
        }
        Tests.Check(!store.CompactPending && steps > 0, "Automatic compaction completes");
        return steps;
    }

    private static void LegacyAndCompaction(string root)
    {
        string path = Path.Combine(root, "legacy.sb");
        var words = Enumerable.Range(0, 35).Select(i => "private-word-" + i).ToArray();
        var data = Enumerable.Range(0, 2400).Select(i => Sample("key" + i, i % 2 == 0, words))
            .Concat(new[] { Sample("key0", false, "corrected"), Sample("empty", true) }).ToArray();
        WriteLegacy(path, data);
        byte[] original = File.ReadAllBytes(path);
        double probability;
        using (var store = new TrainingStore(path, true))
        {
            var model = store.Model;
            Tests.Check(model.Good == 1000 && model.Spam == 1000 && model.LabelOnly == 401 &&
                        model.Label("key0") == false && model.IsActive("key0") && !model.IsActive("key1") &&
                        model.Label("key1") == false && !model.IsActive("key400") && model.IsActive("key402"),
                        "Upgrade applies limits after resolving historical corrections");
            probability = model.Evaluate(new[] { "corrected" }).Probability;
            Tests.Check(Finish(store) > 3, "Large snapshot spans multiple timer ticks");
        }
        byte[] compact = File.ReadAllBytes(path);
        Tests.Check(compact.Length < original.Length && File.ReadAllBytes(path + ".lastgood").SequenceEqual(original) &&
                    !Encoding.UTF8.GetString(compact).Contains("private-word") && !File.Exists(path + ".compact.tmp"),
                    "Compaction reduces file size, keeps the prior file and leaves only protected data");
        using (var store = new TrainingStore(path))
        {
            var model = store.Model;
            Tests.Check(model.Good == 1000 && model.Spam == 1000 && model.LabelOnly == 401 && model.IsActive("empty") &&
                        model.Label("key398") == true && !model.IsActive("key398") && !store.CompactPending &&
                        probability == model.Evaluate(new[] { "corrected" }).Probability,
                        "Reload distinguishes empty token lists from label-only records and preserves scores");
            store.Train(new[] { Sample("latest", true, "latest-word") });
            Tests.Check(!model.IsActive("key402") && model.IsActive("key404") && model.IsActive("key0"),
                        "Replay preserves per-class eviction order");
        }
        string broken = Path.Combine(root, "broken-snapshot.sb");
        File.WriteAllBytes(broken, compact.Take(sizeof(int) + BitConverter.ToInt32(compact, 0)).ToArray());
        Tests.Fails<InvalidDataException>(() => new TrainingStore(broken, true).Dispose());
        File.WriteAllBytes(broken, compact.Take(compact.Length - 1).ToArray());
        Tests.Fails<InvalidDataException>(() => new TrainingStore(broken, true).Dispose());
        File.WriteAllBytes(broken, compact.Concat(new byte[] { 1 }).ToArray());
        using (var store = new TrainingStore(broken, true))
        {
            Tests.Check(store.NeedsRecovery && !store.CompactPending, "Recover a torn append only after the entire snapshot");
            store.RecoverPrefix();
            Tests.Check(store.Model.LabelOnly == 401 && store.Model.Label("key0") == false,
                        "Confirmed prefix recovery preserves active and retired labels");
        }
    }

    private static void FragmentedRecords(string root)
    {
        string path = Path.Combine(root, "fragmented.sb");
        using (var store = new TrainingStore(path))
        {
            for (int i = 0; i < 127; i++)
                store.Train(new[] { Sample("distinct-" + i, i % 2 == 0, "word" + i) });
            Tests.Check(!store.CompactPending, "Small runs of individual examples do not keep triggering cleanup");
            store.Train(new[] { Sample("distinct-127", false, "word127") });
            Tests.Check(store.CompactPending && store.Model.Good == 64 && store.Model.Spam == 64 &&
                        store.Model.LabelOnly == 0, "Many small records schedule compaction below both limits");
        }
        byte[] original = File.ReadAllBytes(path);
        double score;
        using (var store = new TrainingStore(path, true))
        {
            Tests.Check(store.CompactPending, "Startup counts existing records even without obsolete examples");
            store.ApplyLimits(1000, 1000);
            score = store.Model.Evaluate(new[] { "word127" }).Probability;
            Tests.Check(Finish(store) == 2, "128 individual records fit in a single compacted block");
            store.Train(new[] { Sample("next", true, "next") });
            Tests.Check(!store.CompactPending, "Successful replacement resets the record count");
        }
        Tests.Check(new FileInfo(path).Length < original.Length, "Packing distinct records saves space");
        using (var store = new TrainingStore(path))
        {
            Tests.Check(!store.CompactPending && store.Model.LabelOnly == 0 &&
                        Enumerable.Range(0, 128).All(i => store.Model.Label("distinct-" + i) == (i % 2 == 0)),
                        "All original labels survive packing and restart without a second rewrite");
            store.ApplyLimits(1000, 1000);
            Tests.Check(!store.CompactPending && store.Model.Spam == 65 && store.Model.Good == 64,
                        "Saving unchanged limits does not reschedule an already packed file");
        }

        File.WriteAllBytes(path, original.Concat(new byte[16]).ToArray());
        using (var store = new TrainingStore(path, true))
        {
            Tests.Check(store.NeedsRecovery && !store.CompactPending, "Torn files are never compacted before approval");
            store.RecoverPrefix();
            Tests.Check(store.CompactPending, "Confirmed recovery schedules packing of a fragmented prefix");
            Finish(store);
        }
        using (var store = new TrainingStore(path))
            Tests.Check(score == store.Model.Evaluate(new[] { "word127" }).Probability,
                        "Packing alone leaves the original score unchanged");

        // Large records would need almost as many blocks after rewriting.
        using (var store = new TrainingStore(Path.Combine(root, "dense.sb")))
        {
            var words = Enumerable.Range(0, 1024).Select(i => new string('a', 64) + i).ToArray();
            for (int i = 0; i < 128; i++) store.Train(new[] { Sample("large-" + i, false, words) });
            Tests.Check(!store.CompactPending, "Record count alone cannot force needless large rewrites");
        }
    }

    private sealed class BrokenWrite : FileStream
    {
        private readonly bool rollbackFails;
        public BrokenWrite(string path, bool rollbackFails)
            : base(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read)
        {
            this.rollbackFails = rollbackFails;
        }
        public override void Write(byte[] data, int offset, int count)
        {
            base.Write(data, offset, 1);
            throw new IOException("Simulated partial write");
        }
        public override void SetLength(long value)
        {
            if (rollbackFails) throw new IOException("Simulated truncate failure");
            base.SetLength(value);
        }
    }

    // Inject failures into the actual append and rollback code, using only test files.
    internal static void BreakWrite(TrainingStore store, bool rollbackFails)
    {
        var field = typeof(TrainingStore).GetField("file",
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
        var previous = (FileStream)field.GetValue(store);
        string path = previous.Name;
        previous.Dispose();
        field.SetValue(store, new BrokenWrite(path, rollbackFails));
    }

    private static void RollbackFailure(string root)
    {
        string path = Path.Combine(root, "rollback.sb");
        var batch = new[] { Sample("lost", true, "new") };
        using (var store = new TrainingStore(path))
        {
            store.Train(new[] { Sample("original", false, "old") });
            long size = new FileInfo(path).Length;
            BreakWrite(store, false);
            Tests.Fails<IOException>(() => store.Train(batch));
            Tests.Check(!store.RestartRequired && new FileInfo(path).Length == size && store.Model.Label("lost") == null,
                        "Successful rollback preserves the original data and does not require a restart");
            BreakWrite(store, true);
            bool explained = false;
            try { store.Train(batch); }
            catch (IOException ex)
            {
                explained = ex.Message.Contains("Restart Outlook") && ex.InnerException != null &&
                            ex.InnerException.Message == "Simulated partial write";
            }
            Tests.Check(explained && store.RestartRequired && !store.CompactPending && store.Model.Label("lost") == null,
                        "Rollback failure explains the pause and retains the original write error");
            bool paused = false;
            try { store.Train(batch); }
            catch (InvalidOperationException ex) { paused = ex.Message.Contains("Restart Outlook"); }
            Tests.Check(paused && new FileInfo(path).Length == size + 1, "Retries cannot write past an uncertain tail");
            Tests.Fails<InvalidOperationException>(store.PreserveTrim);
            Tests.Fails<InvalidOperationException>(() => store.ApplyLimits(1, 1));
            store.CompactStep();
        }
        using (var store = new TrainingStore(path, true))
            Tests.Check(store.NeedsRecovery && store.Model.Label("original") == false,
                        "A fresh replay identifies a recoverable torn write");
    }

    private static void CompactionFailure(string root)
    {
        string path = Path.Combine(root, "retry.sb");
        using (var store = new TrainingStore(path, true, false, 1, 1))
        {
            store.Train(Enumerable.Range(0, 70).Select(i => Sample("msg", true, "revision" + i)).ToArray());
            Tests.Check(store.CompactPending, "Corrections alone schedule cleanup");
            store.CompactStep();
            Tests.Check(File.Exists(path + ".compact.tmp"), "Staging file exists during a pending rewrite");
            store.Train(new[] { Sample("later", false, "keep") });
            Tests.Check(!File.Exists(path + ".compact.tmp") && store.CompactPending,
                        "New learning cancels the stale copy and keeps compaction scheduled");
            using (var locked = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                store.CompactStep();
                Tests.Fails<IOException>(store.CompactStep);
                Tests.Check(!store.CompactPending && !File.Exists(path + ".compact.tmp") &&
                            store.Model.Label("later") == false, "Failed replacement leaves the live model intact");
            }
            store.Train(new[] { Sample("last", true, "current") });
            Finish(store);
        }
        using (var store = new TrainingStore(path))
            Tests.Check(store.Model.Label("later") == false && store.Model.Label("msg") == true &&
                        !store.Model.IsActive("msg") && store.Model.IsActive("last") &&
                        store.Model.Evaluate(new[] { "revision69" }).Clues.Length == 0,
                        "Append after failed replacement and successful retry retains all corrections");
    }

    private static void LimitChanges(string root)
    {
        string path = Path.Combine(root, "resize.sb");
        using (var store = new TrainingStore(path))
        {
            store.Train(new[] { Sample("one", true, "old"), Sample("two", true, "new"), Sample("a", false, "ham") });
            store.ApplyLimits(1, 1);
            store.CompactStep();
            store.ApplyLimits(8, 7);
            Tests.Check(store.Model.Spam == 1 && store.Model.LabelOnly == 1, "Larger limits leave expired tokens retired");
            store.CompactStep();
        }
        using (var store = new TrainingStore(path))
        {
            Tests.Check(store.Model.Spam == 1 && store.Model.Label("one") == true && !store.Model.IsActive("one") &&
                        store.Model.Evaluate(new[] { "old" }).Clues.Length == 0,
                        "Fast shutdown before compaction cannot undo a saved trim");
            store.Train(new[] { Sample("one", true, "retrained") });
            Finish(store);
        }
        using (var store = new TrainingStore(path))
            Tests.Check(store.Model.Spam == 2 && store.Model.IsActive("one") && store.Model.LabelOnly == 0 &&
                        store.Model.Evaluate(new[] { "retrained" }).Clues.Length == 1,
                        "Training the same label again reactivates an archived message");
        using (var store = new TrainingStore(path, true))
        {
            store.ApplyLimits(1, 1);
            byte[] priorBackup = File.ReadAllBytes(path + ".lastgood");
            using (File.Open(path + ".lastgood", FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                store.CompactStep();
                Tests.Fails<IOException>(store.CompactStep);
            }
            Tests.Check(priorBackup.SequenceEqual(File.ReadAllBytes(path + ".lastgood")) && store.Model.IsActive("one"),
                        "Locked rolling backup prevents replacement and leaves the model usable");
            store.ApplyLimits(1, 1);
            Finish(store);
        }
    }
}
