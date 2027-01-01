using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SpamBayes
{
    // One operation ID joins a request to its result even if Outlook changes
    // the EntryID. Never retain a MailItem or copy a body into the log.
    internal sealed class Activity
    {
        public readonly string Id = Guid.NewGuid().ToString("N");
        public readonly string Action;
        public readonly string EntryId;
        public FolderRef Source, Target, Observed;
        public string Key, Sender, Subject;
        public double? Probability;
        public DateTime Due;
        public bool ScoreOnly;
        public string Identity { get { return Source.StoreId + ":" + EntryId; } }
        public string Failure = "Processing failed";

        public Activity(string action, FolderRef source, string entryId)
        {
            Action = action;
            Source = source;
            EntryId = entryId;
        }

        public void Identify(Outlook.MailItem mail)
        {
            if (Key == null)
            {
                Sender = mail.SenderEmailAddress;
                Subject = mail.Subject;
            }
            string key = Mail.Key(mail);
            if (Key != null && Key != key)
                throw new InvalidOperationException("The message identity changed.");
            Key = key;
        }
    }

    internal sealed class ActivityLog
    {
        internal static readonly string[] Columns = {
            "Local time", "Action", "Outcome", "Score (%)", "Sender", "Subject",
            "Source", "Requested destination", "Observed folder", "Operation ID", "Search key", "Original entry ID"
        };
        private readonly string folder;
        public string Error { get; private set; }
        public bool HadError { get; private set; }
        public event Action<string> WriteFailed;

        public ActivityLog(string profileDirectory)
        {
            folder = Path.Combine(profileDirectory, "Activity");
        }

        private static string PathOf(FolderRef folder)
        {
            return folder == null ? "" : folder.Path ?? folder.Id;
        }

        public void Write(Activity item, string outcome)
        {
            Append(item, outcome, true);
        }

        // Only observations of user moves may share a disk flush. Close the
        // stream on every event so each row is visible even before the next tick.
        public void ObserveMove(Activity item, int index)
        {
            Append(item, "Move observed - awaiting confirmation", index % 16 == 0);
        }

        private void Append(Activity item, string outcome, bool flushToDisk)
        {
            try
            {
                var now = DateTimeOffset.Now;
                var invariant = CultureInfo.InvariantCulture;
                var fields = new[] {
                    now.ToString("yyyy-MM-dd HH:mm:ss.fff zzz", invariant), item.Action, outcome,
                    item.Probability.HasValue ? (100 * item.Probability.Value).ToString("0.######", invariant) : "",
                    item.Sender, item.Subject, PathOf(item.Source), PathOf(item.Target), PathOf(item.Observed),
                    item.Id, item.Key, item.EntryId
                };
                for (int i = 0; i < fields.Length; ++i)
                    fields[i] = (fields[i] ?? "").Replace('\t', ' ').Replace('\n', ' ').Replace('\r', ' ').Replace('\0', ' ');
                byte[] data = Encoding.UTF8.GetBytes(string.Join("\t", fields));
                byte[] protectedData = ProtectedData.Protect(data, null, DataProtectionScope.CurrentUser);
                // Isolate even an interrupted last line from the next append.
                byte[] line = Encoding.ASCII.GetBytes("\n" + Convert.ToBase64String(protectedData) + "\n");
                Directory.CreateDirectory(folder);
                string path = Path.Combine(folder, now.ToString("yyyy-MM", invariant) + ".sblog");
                using (var file = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.Read))
                {
                    file.Write(line, 0, line.Length);
                    if (flushToDisk) file.Flush(true);
                }
                Error = null;
            }
            catch (Exception ex)
            {
                HadError = true;
                Error = "Activity log write failed. Check disk space and profile access. Some results may be missing.";
                if (WriteFailed != null) WriteFailed(Error);
                throw new LogException(Error, ex);
            }
        }

        internal sealed class LogException : IOException
        {
            public LogException(string message, Exception inner) : base(message, inner) { }
        }

        public void Run(Activity item, Action action)
        {
            try { action(); }
            catch (LogException) { throw; }
            catch (Exception ex)
            {
                try { Write(item, item.Failure + " (0x" + ex.HResult.ToString("X8") + ")"); }
                catch (LogException) { /* Preserve the original processing error. */ }
                throw;
            }
        }

        public string[] Months()
        {
            if (!Directory.Exists(folder)) return new string[0];
            var months = Array.ConvertAll(Directory.GetFiles(folder, "????-??.sblog"), Path.GetFileNameWithoutExtension);
            Array.Sort(months, StringComparer.Ordinal);
            Array.Reverse(months);
            return months;
        }

        public List<string[]> Read(string month)
        {
            var rows = new List<string[]>();
            using (var file = new FileStream(Path.Combine(folder, month + ".sblog"),
                                             FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = new StreamReader(file, Encoding.ASCII))
            {
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    if (line.Length == 0) continue;
                    try
                    {
                        byte[] data = ProtectedData.Unprotect(Convert.FromBase64String(line), null,
                                                               DataProtectionScope.CurrentUser);
                        var fields = Encoding.UTF8.GetString(data).Split('\t');
                        if (fields.Length != Columns.Length) throw new FormatException();
                        rows.Add(fields);
                    }
                    catch (Exception ex)
                    {
                        if (!(ex is FormatException || ex is CryptographicException)) throw;
                        var bad = new string[Columns.Length];
                        bad[2] = "Unreadable activity record";
                        rows.Add(bad);
                    }
                }
            }
            rows.Reverse();
            return rows;
        }
    }
}
