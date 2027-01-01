using System;
using System.IO;

namespace SpamBayes
{
    // One byte per unacknowledged attempt. No message identifiers or contents.
    // Append at the time of failure, since Outlook may skip shutdown callbacks.
    internal sealed class MoveAlerts
    {
        private readonly string path;
        public long Count { get; private set; }
        public string Error { get; private set; }

        public MoveAlerts(string profile)
        {
            path = Path.Combine(profile, "unconfirmed.moves");
            Load();
        }

        private void Load()
        {
            Error = null;
            try
            {
                using (var file = File.OpenRead(path)) Count = file.Length;
            }
            catch (FileNotFoundException) { }
            catch (Exception ex)
            {
                Error = "Cannot read previous move alerts. Check the activity log and profile access.";
                System.Diagnostics.Trace.WriteLine(ex.Message);
            }
        }

        public void RetryRead()
        {
            if (Error != null && Count == 0) Load();
        }

        public void Record()
        {
            Count++;
            try
            {
                using (var file = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.Read))
                {
                    file.WriteByte(1);
                    // A previous write may have failed while the file was locked.
                    if (file.Length < Count) file.SetLength(Count);
                    file.Flush(true);
                    Count = Math.Max(Count, file.Length);
                    Error = null;
                }
            }
            catch (Exception ex)
            {
                // Keep the in-memory warning and preserve Outlook's original error.
                Error = "Cannot save a move alert. Check the activity log before closing Outlook.";
                System.Diagnostics.Trace.WriteLine(ex.Message);
            }
        }

        public void Acknowledge(long shown)
        {
            if (shown == 0 || shown != Count) return;
            try
            {
                using (var file = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                    // Never clear a larger count than the dialog displayed.
                    if (file.Length > shown) { Count = file.Length; return; }
                    file.SetLength(0);
                    file.Flush(true);
                }
            }
            catch (FileNotFoundException) { }
            catch (Exception ex)
            {
                Error = "Cannot clear the saved move alert. Check profile access and reopen Settings.";
                System.Diagnostics.Trace.WriteLine(ex.Message);
                return;
            }
            Count = 0;
            Error = null;
        }
    }
}
