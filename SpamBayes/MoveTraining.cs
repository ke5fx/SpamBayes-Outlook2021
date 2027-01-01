using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SpamBayes
{
    // BeforeItemMove is cancellable. Keep only IDs until Outlook reports or
    // confirms delivery, and never assume that an arrival in Spam was a drag.
    internal sealed class MoveTraining
    {
        private sealed class PendingMove
        {
            public string Key, EntryId;
            public FolderRef Destination;
            public Activity Entry;
            public bool Spam;
            public DateTime Expires, NextAttempt;
            public int Retries;
        }

        private readonly Dictionary<string, PendingMove> latest = new Dictionary<string, PendingMove>();
        private readonly Queue<PendingMove> work = new Queue<PendingMove>();
        private readonly ActivityLog log;
        private readonly Func<DateTime> now;
        private int observations;
        public MoveTraining(ActivityLog log, Func<DateTime> utcNow = null)
        {
            this.log = log;
            now = utcNow ?? (() => DateTime.UtcNow);
        }
        public int Count { get { return work.Count; } }
        public bool MineReceived { get; set; }
        public bool IsPending(string key) { return latest.ContainsKey(key); }

        public void Clear(Action<Exception> failed)
        {
            observations = 0;
            foreach (var pending in latest.Values)
                Record(pending.Entry, "Training skipped - move unconfirmed", failed);
            work.Clear();
            latest.Clear();
        }

        public void Expect(Outlook.MailItem mail, FolderRef source, FolderRef destination, bool spam)
        {
            var move = new PendingMove {
                Key = Mail.Key(mail), EntryId = mail.EntryID, Destination = destination,
                Spam = spam, Expires = now().AddSeconds(30)
            };
            move.Entry = new Activity("Move training", source, move.EntryId) {
                Key = move.Key, Target = destination, Sender = mail.SenderEmailAddress, Subject = mail.Subject
            };
            latest[move.Key] = move;
            work.Enqueue(move);
            log.ObserveMove(move.Entry, observations++);
        }

        public bool MatchArrival(string key, string entryId, FolderRef folder, Outlook.NameSpace outlook)
        {
            PendingMove move;
            if (!latest.TryGetValue(key, out move) || !move.Destination.SameAs(folder, outlook) ||
                move.Expires <= now()) return false;
            // Some providers replace the EntryID during a move.
            if (!string.IsNullOrEmpty(entryId)) move.EntryId = entryId;
            move.NextAttempt = DateTime.MinValue;
            return true;
        }

        public void Forget(string key) { latest.Remove(key); }

        private void Record(Activity entry, string outcome, Action<Exception> failed)
        {
            try { log.Write(entry, outcome); }
            catch (Exception ex) { failed(ex); }
        }

        public void Drain(Outlook.NameSpace outlook, TrainingStore training, int limit, Action<Exception> failed,
                          bool force = false)
        {
            observations = 0;
            int count = Math.Min(work.Count, limit);
            if (count == 0) return;
            var batch = new List<Example>();
            var entries = new List<Activity>();
            for (int i = 0; i < count; i++)
            {
                var move = work.Dequeue();
                PendingMove current;
                if (!latest.TryGetValue(move.Key, out current) || current != move) continue;
                if (!force && now() < move.NextAttempt) { work.Enqueue(move); continue; }
                bool retry = false;
                string outcome = "Training skipped - move unconfirmed";
                Example example = null;
                object item = null;
                try
                {
                    // This also handles bulk drops without ItemAdd when the
                    // store retained the original EntryID. Never scan a folder.
                    item = outlook.GetItemFromID(move.EntryId, move.Destination.StoreId);
                    var mail = item as Outlook.MailItem;
                    move.Entry.Observed = mail == null ? null : Mail.Parent(mail);
                    if (!move.Destination.SameAs(move.Entry.Observed, outlook) ||
                        !Mail.CanProcess(mail) || Mail.Key(mail) != move.Key)
                        retry = true;
                    else
                    {
                        move.Entry.Identify(mail);
                        // A confirmed training move also refreshes the position
                        // of an existing example or reactivates an older label.
                        example = new Example(move.Key, move.Spam, Mail.Tokens(mail, MineReceived));
                    }
                }
                catch (COMException ex)
                {
                    retry = true;
                    if (now() >= move.Expires) failed(ex);
                }
                catch (Exception ex) { failed(ex); outcome = "Training failed"; }
                finally { Mail.Release(item); }

                // A provider can raise a new move or arrival during a COM call.
                if (!latest.TryGetValue(move.Key, out current) || current != move) continue;
                if (retry && now() < move.Expires)
                {
                    int wait = move.Retries == 0 ? 350 : move.Retries == 1 ? 1000 : 3000;
                    move.Retries++;
                    move.NextAttempt = now().AddMilliseconds(wait);
                    work.Enqueue(move);
                    continue;
                }
                latest.Remove(move.Key);
                if (example != null) { batch.Add(example); entries.Add(move.Entry); }
                else Record(move.Entry, outcome, failed);
            }
            try { training.Train(batch); }
            catch (Exception ex)
            {
                failed(ex);
                foreach (var entry in entries) Record(entry, "Training failed", failed);
                return;
            }
            for (int i = 0; i < entries.Count; ++i)
                Record(entries[i], batch[i].Spam ? "Move verified - trained spam" : "Move verified - trained good", failed);
        }
    }
}
