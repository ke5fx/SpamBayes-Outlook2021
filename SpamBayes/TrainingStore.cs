using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace SpamBayes
{
    // One DPAPI-protected record per selection. Save before changing the live
    // classifier, so an I/O error cannot silently discard a correction on restart.
    internal sealed class TrainingStore : IDisposable
    {
        private const int MaxRecord = 64 * 1024 * 1024;
        private const int RecordVersion = 2;
        private const int BlockBytes = 256 * 1024;
        private const int BlockItems = 1024;
        private static readonly Encoding Utf8 = new UTF8Encoding(false, true);
        private readonly string path;
        private FileStream file;
        private long verifiedLength;
        private byte[] recoveryHash;
        private string recoveryBackup;
        private bool replaced;
        private bool partialSnapshot, unsavedTrim;
        private long fullExamples, savedLabels, appendedBytes, recordCount;
        private IEnumerator<bool> compaction;
        public bool CompactPending { get; private set; }
        public bool NeedsRecovery { get; private set; }
        public bool BackupFailed { get; private set; }
        public bool RestartRequired { get; private set; }
        public const string RestartMessage = "Training write could not be undone. Filtering and training paused. Restart Outlook to check training.sb.";
        public event Action WriteAborted;
        // First replay legacy corrections without any new retention policy.
        public readonly Classifier Model = new Classifier(int.MaxValue, int.MaxValue);

        public TrainingStore(string path, bool allowRecovery = false, bool requireExisting = false,
                             int goodLimit = Settings.DefaultLimit, int spamLimit = Settings.DefaultLimit)
            : this(new FileStream(path, requireExisting ? FileMode.Open : FileMode.OpenOrCreate,
                                  FileAccess.ReadWrite, FileShare.Read), goodLimit, spamLimit, allowRecovery)
        {
        }

        // The offline updater supplies a read-only handle. This store owns it.
        internal TrainingStore(FileStream input, int goodLimit, int spamLimit, bool allowRecovery = false)
        {
            file = input;
            this.path = file.Name;
            try
            {
                using (var reader = new BinaryReader(file, Utf8, true))
                {
                    while (file.Position < file.Length)
                    {
                        bool shortHeader = file.Length - file.Position < sizeof(int);
                        int length = shortHeader ? 0 : reader.ReadInt32();
                        bool zeroTail = !shortHeader && length == 0 && allowRecovery && verifiedLength > 0 &&
                                        RemainingBytesAreZero();
                        if (!shortHeader && !zeroTail && (length <= 0 || length > MaxRecord))
                            throw new InvalidDataException("Invalid training length. Restore a backup.");
                        if (shortHeader || zeroTail || length > file.Length - file.Position)
                        {
                            if (!allowRecovery || verifiedLength == 0)
                                throw new InvalidDataException("Incomplete training record. Restore a backup.");
                            NeedsRecovery = true;
                            break;
                        }
                        Replay(ProtectedData.Unprotect(reader.ReadBytes(length), null,
                                                       DataProtectionScope.CurrentUser));
                        recordCount++;
                        verifiedLength = file.Position;
                    }
                }
                if (partialSnapshot) throw new InvalidDataException("Incomplete training snapshot. Restore a backup.");
                ApplyLimits(goodLimit, spamLimit);
                if (allowRecovery && !NeedsRecovery && verifiedLength > 0) BackupVerified();
            }
            catch
            {
                file.Dispose();
                throw;
            }
        }

        private bool RemainingBytesAreZero()
        {
            var buffer = new byte[8192];
            int read;
            while ((read = file.Read(buffer, 0, buffer.Length)) > 0)
                for (int i = 0; i < read; i++)
                    if (buffer[i] != 0) return false;
            return true;
        }

        // Copy only fully replayed, still protected records. Never open the
        // previous snapshot for writing, even when disk space is low.
        private void BackupVerified()
        {
            string backup = path + ".lastgood";
            string temp = backup + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                CopyBytes(temp, verifiedLength);
                if (File.Exists(backup)) File.Replace(temp, backup, null);
                else File.Move(temp, backup);
            }
            catch (Exception ex)
            {
                if (!(ex is IOException || ex is UnauthorizedAccessException)) throw;
                BackupFailed = true;
                System.Diagnostics.Trace.WriteLine("Training backup failed: " + ex.Message);
            }
            finally { RemoveTemp(temp); }
        }

        private static void RemoveTemp(string temp)
        {
            try { File.Delete(temp); }
            catch (IOException ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
            catch (UnauthorizedAccessException ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
        }

        private static byte[] Digest(FileStream input)
        {
            input.Position = 0;
            // Use the Windows provider for the whole-file checks at replacement.
            using (var hash = new SHA256Cng()) return hash.ComputeHash(input);
        }

        // Windows requires releasing our handle for Replace. Only resume
        // writes if the path still contains exactly the expected bytes.
        private void Reopen()
        {
            var opened = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
            try
            {
                if (!recoveryHash.SequenceEqual(Digest(opened)))
                    throw new InvalidDataException("Training changed during file replacement. Restart Outlook to reload it.");
                file = opened;
            }
            catch { opened.Dispose(); throw; }
        }

        // Only an explicit choice in Settings can activate the verified prefix.
        public void RecoverPrefix()
        {
            if (!NeedsRecovery || verifiedLength <= 0) throw new InvalidOperationException("No recoverable prefix.");
            if (file == null) Reopen();
            if (!replaced)
            {
                string stem = path + "." + Guid.NewGuid().ToString("N");
                if (recoveryHash == null) recoveryHash = Digest(file);
                if (recoveryBackup == null || !File.Exists(recoveryBackup))
                {
                    CopyBytes(stem + ".bak", file.Length);
                    recoveryBackup = stem + ".bak";
                }
                string recovered = stem + ".verified";
                try
                {
                    CopyBytes(recovered, verifiedLength);
                    byte[] verifiedHash;
                    using (var check = new TrainingStore(recovered, false, true, Model.GoodLimit, Model.SpamLimit))
                    {
                        if (Model.Good != check.Model.Good || Model.Spam != check.Model.Spam ||
                            Model.LabelOnly != check.Model.LabelOnly)
                            throw new InvalidDataException("Training recovery verification failed.");
                        verifiedHash = Digest(check.file);
                    }
                    using (var original = File.OpenRead(recoveryBackup))
                    {
                        if (!recoveryHash.SequenceEqual(Digest(original)))
                            throw new InvalidDataException("Recovery backup changed. Restart Outlook to reload training.");
                        file.Dispose();
                        file = null;
                        File.Replace(recovered, path, null);
                    }
                    replaced = true;
                    recoveryHash = verifiedHash;
                    Reopen();
                }
                finally { RemoveTemp(recovered); }
            }
            NeedsRecovery = false;
            BackupVerified();
            CompactPending = Obsolete > 0 || Fragmented;
        }

        private void CopyBytes(string path, long count)
        {
            using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                file.Position = 0;
                var buffer = new byte[65536];
                while (count > 0)
                {
                    int read = file.Read(buffer, 0, (int)Math.Min(count, buffer.Length));
                    if (read == 0) throw new EndOfStreamException("Training file changed during recovery.");
                    output.Write(buffer, 0, read);
                    count -= read;
                }
                output.Flush(true);
            }
        }

        private long Obsolete
        {
            get { return fullExamples - Model.Good - Model.Spam + Math.Max(0L, savedLabels - Model.LabelOnly); }
        }

        private bool Fragmented
        {
            get
            {
                // Each block ends at either the byte or the item threshold.
                // Include protection overhead for a conservative estimate.
                long blocks = 1 + verifiedLength / BlockBytes + (fullExamples + savedLabels) / BlockItems;
                return recordCount >= 128 && recordCount >= 4 * blocks;
            }
        }

        // Settings already enforce a lower limit on restart. If the user raises
        // it before the next append or compaction, record that earlier trim first.
        public void PreserveTrim()
        {
            if (RestartRequired) throw new InvalidOperationException(RestartMessage);
            if (unsavedTrim) AppendBatch(new Example[0]);
        }

        public void ApplyLimits(int good, int spam)
        {
            if (RestartRequired) throw new InvalidOperationException(RestartMessage);
            if (good > Model.GoodLimit || spam > Model.SpamLimit) PreserveTrim();
            CancelCompaction();
            if (Model.Good > good || Model.Spam > spam) unsavedTrim = true;
            Model.SetLimits(good, spam);
            CompactPending = !NeedsRecovery && (Obsolete > 0 || Fragmented);
        }

        private static void WriteExample(BinaryWriter writer, Example sample)
        {
            writer.Write(sample.Key);
            writer.Write(sample.Spam);
            writer.Write(sample.Words == null ? -1 : sample.Words.Length);
            if (sample.Words != null)
                foreach (string token in sample.Words) writer.Write(token);
        }

        // Each protected batch carries the limits used when it was learned.
        // Raising a limit later must never bring expired words back on replay.
        private void WriteHeader(BinaryWriter writer, int count, bool more)
        {
            writer.Write(RecordVersion);
            writer.Write(Model.GoodLimit);
            writer.Write(Model.SpamLimit);
            writer.Write(more);
            writer.Write(count);
        }

        public void Train(IList<Example> batch)
        {
            if (RestartRequired) throw new InvalidOperationException(RestartMessage);
            if (NeedsRecovery) throw new InvalidOperationException("Resolve training recovery in Settings first.");
            if (batch.Count == 0) return;
            AppendBatch(batch);
            foreach (Example sample in batch) Model.Learn(sample);
            fullExamples += batch.Count;
            // Amortize rewrites during bulk training. Clean up smaller amounts
            // of stale data on the next profile load or settings save.
            if (Fragmented || Obsolete >= 64 || (Obsolete > 0 && appendedBytes >= 4 * 1024 * 1024))
                CompactPending = true;
        }

        private void AppendBatch(IList<Example> batch)
        {
            if (NeedsRecovery) throw new InvalidOperationException("Resolve training recovery in Settings first.");
            CancelCompaction();
            if (file == null) Reopen();
            using (var buffer = new MemoryStream())
            using (var writer = new BinaryWriter(buffer, Utf8))
            {
                WriteHeader(writer, batch.Count, false);
                foreach (Example sample in batch)
                {
                    if (sample.Words == null || sample.Words.Length > Tokenizer.MaxTokens)
                        throw new InvalidDataException("Invalid training example.");
                    WriteExample(writer, sample);
                    if (buffer.Length > MaxRecord) throw new InvalidDataException("Train fewer messages at a time.");
                }
                Append(buffer.ToArray());
            }
            unsavedTrim = false;
        }

        private static void WriteRecord(FileStream output, byte[] data)
        {
            byte[] record = ProtectedData.Protect(data, null, DataProtectionScope.CurrentUser);
            if (record.Length > MaxRecord) throw new InvalidDataException("Training record exceeds 64 MiB.");
            using (var writer = new BinaryWriter(output, Utf8, true))
            {
                writer.Write(record.Length);
                writer.Write(record);
            }
        }

        private void Append(byte[] data)
        {
            long start = file.Length;
            try
            {
                file.Position = start;
                WriteRecord(file, data);
                file.Flush(true);
                verifiedLength = file.Length;
                appendedBytes += verifiedLength - start;
                recordCount++;
            }
            catch (Exception writeError)
            {
                try { file.SetLength(start); file.Flush(true); }
                catch (Exception rollbackError)
                {
                    // The tail may now be incomplete. Only a fresh replay can
                    // decide whether this file is safe to append or compact.
                    RestartRequired = true;
                    CompactPending = false;
                    var failed = file;
                    file = null;
                    System.Diagnostics.Trace.WriteLine("Could not roll back training write: " + rollbackError.Message);
                    try { failed.Dispose(); }
                    catch (Exception ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
                    if (WriteAborted != null) WriteAborted();
                    throw new IOException(RestartMessage, writeError);
                }
                throw;
            }
        }

        // Run only on the session's timer. A training append or change of
        // limits cancels the in-progress copy before modifying the model.
        public void CompactStep()
        {
            if (!CompactPending || NeedsRecovery) return;
            bool more = false;
            try
            {
                if (file == null) Reopen();
                if (compaction == null) compaction = CompactBlocks().GetEnumerator();
                more = compaction.MoveNext();
            }
            finally
            {
                // Do not retry on every timer tick if a lock or disk error
                // persists. Saving Settings or reopening the profile retries.
                if (!more)
                {
                    CompactPending = false;
                    CancelCompaction();
                }
            }
        }

        private void CancelCompaction()
        {
            if (compaction == null) return;
            var previous = compaction;
            compaction = null;
            previous.Dispose();
        }

        // Both compaction and offline header refresh write the same checked,
        // bounded blocks in snapshot order, including inactive labels.
        internal IEnumerable<bool> WriteSnapshot(FileStream output, IEnumerable<Example> examples)
        {
            using (var source = examples.GetEnumerator())
            {
                bool more = source.MoveNext();
                if (!more) throw new InvalidDataException("Cannot create an empty training snapshot.");
                while (more)
                {
                    using (var buffer = new MemoryStream())
                    using (var writer = new BinaryWriter(buffer, Utf8))
                    {
                        WriteHeader(writer, 0, false);
                        int count = 0;
                        do
                        {
                            WriteExample(writer, source.Current);
                            count++;
                            more = source.MoveNext();
                        }
                        while (more && count < BlockItems && buffer.Length < BlockBytes);
                        buffer.Position = 0;
                        WriteHeader(writer, count, more);
                        WriteCheckedBlock(output, buffer.ToArray());
                    }
                    yield return true;
                }
            }
        }

        private IEnumerable<bool> CompactBlocks()
        {
            // A previous fast shutdown can leave this scratch file. Only the
            // process with the training writer lock can start a replacement.
            string temp = path + ".compact.tmp";
            try
            {
                byte[] compactHash;
                long blocksWritten = 0;
                using (var output = new FileStream(temp, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                {
                    foreach (bool step in WriteSnapshot(output, Model.Snapshot()))
                    {
                        blocksWritten++;
                        yield return step;
                    }
                    output.Flush(true);
                    compactHash = Digest(output);
                }

                // Windows requires closing the writer for replacement. Check
                // the exact expected bytes on reopen, including after a failure.
                recoveryHash = Digest(file);
                file.Dispose();
                file = null;
                try
                {
                    File.Replace(temp, path, path + ".lastgood");
                    recoveryHash = compactHash;
                    fullExamples = (long)Model.Good + Model.Spam;
                    savedLabels = Model.LabelOnly;
                    recordCount = blocksWritten;
                    appendedBytes = 0;
                    unsavedTrim = BackupFailed = false;
                }
                finally { Reopen(); }
                verifiedLength = file.Length;
            }
            finally { RemoveTemp(temp); }
        }

        private static void WriteCheckedBlock(FileStream output, byte[] data)
        {
            long start = output.Position;
            WriteRecord(output, data);
            long end = output.Position;
            output.Position = start;
            using (var reader = new BinaryReader(output, Utf8, true))
            {
                int length = reader.ReadInt32();
                if (length != end - start - sizeof(int) ||
                    !data.SequenceEqual(ProtectedData.Unprotect(reader.ReadBytes(length), null, DataProtectionScope.CurrentUser)))
                    throw new InvalidDataException("Training snapshot verification failed.");
            }
        }

        private void Replay(byte[] data)
        {
            using (var reader = new BinaryReader(new MemoryStream(data), Utf8))
            {
                int version = reader.ReadInt32();
                if (version == RecordVersion)
                {
                    Model.SetLimits(reader.ReadInt32(), reader.ReadInt32());
                    partialSnapshot = reader.ReadBoolean();
                }
                else if (version != 1 || partialSnapshot)
                    throw new InvalidDataException("Unknown training record version.");
                int count = reader.ReadInt32();
                for (int i = 0; i < count; i++)
                {
                    string key = reader.ReadString();
                    bool spam = reader.ReadBoolean();
                    int size = reader.ReadInt32();
                    if (version == RecordVersion && size == -1)
                    {
                        Model.Learn(new Example(key, spam));
                        savedLabels++;
                        continue;
                    }
                    if (size < 0 || size > Tokenizer.MaxTokens) throw new InvalidDataException("Invalid token count.");
                    var tokens = new string[size];
                    for (int j = 0; j < size; j++) tokens[j] = reader.ReadString();
                    Model.Learn(new Example(key, spam, tokens));
                    fullExamples++;
                }
                if (count < 0 || (count == 0 && (version == 1 || partialSnapshot || verifiedLength == 0)) ||
                    reader.BaseStream.Position != data.Length)
                    throw new InvalidDataException("Invalid training record.");
            }
        }

        public void Dispose()
        {
            try { CancelCompaction(); }
            finally { if (file != null) file.Dispose(); }
        }
    }
}
