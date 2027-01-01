using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SpamBayes
{
    internal sealed class MailSession : IDisposable
    {
        private readonly Outlook.NameSpace outlook;
        private TrainingStore training;
        private readonly string settingsFile, trainingFile;
        private Settings settings;
        private readonly Timer timer = new Timer { Interval = 350 };
        private readonly Queue<Activity> pending = new Queue<Activity>();
        private readonly HashSet<string> queued = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> unconfirmed = new HashSet<string>(StringComparer.Ordinal);
        private readonly Func<DateTime> now;
        private readonly Action notify;
        private readonly Outlook.Application application;
        private readonly FolderEvents events;
        private readonly List<Action> disconnect = new List<Action>();
        private readonly MoveTraining moves;
        private readonly ActivityLog log;
        private readonly MoveAlerts moveAlerts;
        internal long StartupMilliseconds { get; set; }
        private bool busy, filing, quitting, repairSettings, folderIdError, retryAccess;
        private bool trainingFileExisted;
        private string issue;
        private int noticeVersion;
        private IWin32Window owner;
        private string status = "Automatic filtering is off.";
        private static readonly string TrainingHold = "filing requires " + Classifier.MinimumForFiling +
            " active examples each of good mail and spam";
        internal string ScoreFieldWarning { get; private set; }
        private bool RestartRequired { get { return training != null && training.RestartRequired; } }
        internal Classifier Model { get { return training == null || RestartRequired ? null : training.Model; } }
        private bool Paused { get { return training == null || RestartRequired || training.NeedsRecovery || repairSettings; } }

        public MailSession(Outlook.Application application, string dataRoot = null, FolderEvents events = null,
                           Func<DateTime> utcNow = null, Action notify = null)
        {
            this.application = application;
            this.events = events ?? new FolderEvents();
            this.notify = notify;
            now = utcNow ?? (() => DateTime.UtcNow);
            outlook = application.Session;
            try
            {
                string profileName = outlook.CurrentProfileName;
                if (string.IsNullOrWhiteSpace(profileName))
                    throw new InvalidOperationException("Open an Outlook profile before starting SpamBayes.");
                string root = Path.Combine(dataRoot ?? Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                                           AddIn.ProgramId, Settings.ProfileId(profileName));
                Directory.CreateDirectory(root);
                moveAlerts = new MoveAlerts(root);
                log = new ActivityLog(root);
                log.WriteFailed += message => Report(issue ?? message);
                moves = new MoveTraining(log, now);
                settingsFile = Path.Combine(root, "settings.xml");
                trainingFile = Path.Combine(root, "training.sb");
                LoadSettings();
                timer.Tick += delegate { Drain(); };
                LoadTraining();
            }
            catch { Dispose(); throw; }
        }

        private void LoadTraining()
        {
            // A first-run creation failure can be retried. Once we have seen a
            // database, never silently substitute an empty file on a later try.
            trainingFileExisted |= File.Exists(trainingFile);
            try
            {
                // Unreadable settings must not apply smaller default limits to
                // a profile that might have larger limits configured.
                training = new TrainingStore(trainingFile, true, trainingFileExisted,
                    repairSettings ? int.MaxValue : settings.GoodLimit,
                    repairSettings ? int.MaxValue : settings.SpamLimit);
            }
            catch (Exception ex)
            {
                if (!(ex is InvalidDataException || ex is IOException || ex is UnauthorizedAccessException ||
                      ex is CryptographicException || ex is FormatException || ex is ArgumentException)) throw;
                trainingFileExisted |= File.Exists(trainingFile);
                retryAccess = ex is UnauthorizedAccessException || ex is IOException && !(ex is EndOfStreamException);
                string reason = retryAccess ? "Cannot access training.sb." :
                    ex is CryptographicException ? "Cannot decrypt training.sb." :
                    ex is InvalidDataException ? "training.sb - " + ex.Message : "Invalid training.sb record.";
                Report(reason + " Filtering and training paused (0x" + ex.HResult.ToString("X8") + ").");
                return;
            }
            retryAccess = false;
            training.WriteAborted += delegate
            {
                timer.Stop();
                Report(TrainingStore.RestartMessage);
            };
            issue = null;
            ConfigureFolders();
            CheckBackup();
        }

        internal void RetryTraining()
        {
            if (quitting || !retryAccess || training != null)
                throw new InvalidOperationException("No training file access error to retry.");
            LoadTraining();
            if (notify != null) notify();
        }

        private void LoadSettings()
        {
            if (File.Exists(settingsFile))
            {
                try
                {
                    settings = Settings.Load(settingsFile, null);
                    settings.Validate(outlook);
                    return;
                }
                catch (Exception ex)
                {
                    if (!(ex is InvalidDataException || ex is System.Runtime.Serialization.SerializationException ||
                          ex is System.Xml.XmlException || ex is COMException ||
                          ex is ArgumentException && ex.HResult == unchecked((int)0x80070057))) throw;
                    repairSettings = true;
                    folderIdError = ex is COMException || ex is ArgumentException;
                    settings = new Settings();
                    return;
                }
            }
            var inbox = outlook.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
            try { settings = new Settings { Watch = Mail.Describe(inbox) }; }
            finally { Mail.Release(inbox); }
        }

        private void Report(string message)
        {
            issue = message;
            noticeVersion++;
            if (notify != null) notify();
        }

        private void CheckBackup()
        {
            if (!Paused && training.BackupFailed)
                Report("Could not refresh training.sb.lastgood. Check disk space and folder access.");
        }

        internal bool NeedsAttention { get { return issue != null || moveAlerts.Count > 0 || moveAlerts.Error != null; } }
        internal string Status
        {
            get
            {
                if (moveAlerts.Count == 1) return "Move unconfirmed. Check both folders and the activity log.";
                if (moveAlerts.Count > 1) return moveAlerts.Count + " moves unconfirmed. Check the folders and activity log.";
                return issue ?? log.Error ?? status;
            }
        }

        internal void RecoverTraining()
        {
            if (training == null) throw new InvalidOperationException(Status);
            training.RecoverPrefix();
            issue = null;
            ConfigureFolders();
            CheckBackup();
            if (notify != null) notify();
        }

        private Outlook.MAPIFolder OpenFolder(FolderRef folder)
        {
            var opened = outlook.GetFolderFromID(folder.Id, folder.StoreId);
            try { FolderSafety.Check(opened, folder, outlook); return opened; }
            catch { Mail.Release(opened); throw; }
        }

        private FolderRef PickFolder()
        {
            var folder = outlook.PickFolder();
            try { return folder == null ? null : FolderSafety.Check(folder, null, outlook); }
            finally { Mail.Release(folder); }
        }

        internal void SaveSettings(Settings next)
        {
            if (RestartRequired) throw new InvalidOperationException(TrainingStore.RestartMessage);
            if (training == null) throw new InvalidOperationException(Status);
            next.Validate(outlook);
            if (training.NeedsRecovery) throw new InvalidOperationException("Recover training first.");
            foreach (var folder in new[] { next.Watch, next.Spam, next.Unsure })
                if (folder != null) Mail.Release(OpenFolder(folder));
            bool keep = settings.Automatic && next.Automatic && settings.Watch.SameAs(next.Watch, outlook);
            FlushMoves();
            if (RestartRequired) throw new InvalidOperationException(TrainingStore.RestartMessage);
            training.PreserveTrim();
            next.Save(settingsFile, repairSettings);
            if (repairSettings)
            {
                repairSettings = false;
                issue = null;
                CheckBackup();
            }
            settings = next;
            training.ApplyLimits(next.GoodLimit, next.SpamLimit);
            ConfigureFolders(keep);
            if (notify != null) notify();
        }

        private void ConfigureFolder(FolderRef reference, string role, List<string> failures)
        {
            if (reference == null) return;
            Outlook.MAPIFolder folder;
            try { folder = OpenFolder(reference); }
            catch (InvalidDataException ex)
            {
                failures.Add(role + " blocked. " + ex.Message);
                return;
            }
            catch (Exception ex)
            {
                failures.Add(role + " unavailable (0x" + ex.HResult.ToString("X8") + ")");
                return;
            }
            disconnect.Add(() => Mail.Release(folder));
            try
            {
                if (!Mail.EnsureScoreField(folder)) failures.Add(role + " (wrong field type)");
                else FormatColumn(folder, reference);
            }
            catch (Exception ex)
            {
                failures.Add(role + " field (0x" + ex.HResult.ToString("X8") + ")");
            }

            // Moving mail is an explicit training action, even when automatic
            // scoring is off or the model does not have examples of both classes.
            bool trainMoves = settings.Spam != null || settings.Unsure != null;
            if (trainMoves)
            {
                try
                {
                    disconnect.Add(events.Moves(folder, delegate(object item, Outlook.MAPIFolder to, ref bool cancel)
                    {
                        if (!cancel && !filing && !quitting) BeforeMove(reference, item, to);
                    }));
                }
                catch (Exception ex) { failures.Add(role + " moves (0x" + ex.HResult.ToString("X8") + ")"); }
            }
            if (reference.SameAs(settings.Spam, outlook) ||
                (reference.SameAs(settings.Watch, outlook) && (trainMoves || settings.Automatic)))
            {
                try
                {
                    disconnect.Add(events.Arrivals(folder, item => OnAdded(reference, item)));
                    if (settings.Automatic && reference.SameAs(settings.Watch, outlook))
                        status = "Monitoring " + folder.FolderPath;
                }
                catch (Exception ex) { failures.Add(role + " arrivals (0x" + ex.HResult.ToString("X8") + ")"); }
            }
        }

        private void FormatColumn(Outlook.MAPIFolder folder, FolderRef reference)
        {
            Outlook.Explorer explorer = null;
            Outlook.MAPIFolder active = null;
            object view = null;
            try
            {
                explorer = application.ActiveExplorer();
                if (explorer != null) active = explorer.CurrentFolder;
                bool visible = active != null && reference.SameAs(Mail.Observe(active), outlook);
                view = visible ? (object)explorer.CurrentView : folder.CurrentView;
                Mail.FormatScoreColumn(view as Outlook.TableView, visible);
            }
            finally { Mail.Release(view); Mail.Release(active); Mail.Release(explorer); }
        }

        private void ConfigureFolders(bool keep = false)
        {
            Unsubscribe(keep);
            moves.MineReceived = settings.MineReceived;
            if (Paused)
            {
                Report(training.NeedsRecovery ? "Training is incomplete. Filtering and training are paused. Open Settings to recover."
                    : folderIdError ? "Invalid settings or missing store. Processing paused. Open the store and restart Outlook, or reselect folders and save."
                    : "Invalid settings. Filtering and training are paused. Reconfigure and save to back up the original.");
                return;
            }
            status = settings.Automatic ? "Automatic filtering is unavailable." : "Automatic filtering is off.";
            var failures = new List<string>();
            ConfigureFolder(settings.Watch, "Monitor", failures);
            ConfigureFolder(settings.Spam, "Spam", failures);
            ConfigureFolder(settings.Unsure, "Unsure", failures);
            ScoreFieldWarning = failures.Count == 0 ? null :
                "Check folder settings: " + string.Join(", ", failures) + ".";
            if (pending.Count != 0 || moves.Count != 0 || training.CompactPending) timer.Start();
        }

        private void FlushMoves()
        {
            // Include each queued message once and bound the size of each disk write.
            for (int left = moves.Count; left > 0 && !Paused; left -= 12)
                moves.Drain(outlook, training, Math.Min(left, 12), TrainingFailure, true);
        }

        private void TrainingFailure(Exception ex)
        {
            if (RestartRequired || ex is ActivityLog.LogException) return;
            Report("Move training failed (0x" + ex.HResult.ToString("X8") + "). Check the label in Show Clues.");
        }

        private void BeforeMove(FolderRef source, object item, Outlook.MAPIFolder to)
        {
            if (Paused) return;
            try
            {
                var mail = item as Outlook.MailItem;
                if (!Mail.CanProcess(mail)) return;
                var destination = to == null ? null : new FolderRef { Id = to.EntryID, StoreId = to.StoreID };
                bool? spam = settings.MoveLabel(source, destination, outlook);
                if (!spam.HasValue)
                {
                    if (moves.Count > 0) moves.Forget(Mail.Key(mail));
                    return;
                }
                // An old Spam assignment pointing at Deleted Items must never
                // turn ordinary deletions into spam training.
                destination = FolderSafety.Check(to, destination, outlook);
                timer.Start();
                moves.Expect(mail, source, destination, spam.Value);
            }
            catch (Exception ex) { TrainingFailure(ex); }
        }

        private void Unsubscribe(bool keep = false)
        {
            timer.Stop();
            while (!keep && pending.Count != 0)
            {
                var skipped = pending.Dequeue();
                queued.Remove(skipped.Identity);
                try { log.Write(skipped, "Skipped - monitoring stopped before processing"); }
                catch (Exception ex) { NoteFailure(ex); }
            }
            if (!keep && moves != null) moves.Clear(TrainingFailure);
            for (int i = disconnect.Count - 1; i >= 0; i--)
            {
                try { disconnect[i](); }
                catch (Exception ex) { System.Diagnostics.Trace.WriteLine(ex.Message); }
            }
            disconnect.Clear();
        }

        private void OnAdded(FolderRef destination, object item)
        {
            if (quitting || Paused) return;
            try
            {
                var mail = item as Outlook.MailItem;
                bool automatic = settings.Automatic && destination.SameAs(settings.Watch, outlook) && Model.Ready;
                if (mail == null || (!automatic && moves.Count == 0)) return;
                // Training during the delivery delay must not turn a score-only arrival into a move.
                var entry = new Activity("Automatic", destination, mail.EntryID) { ScoreOnly = !Model.CanFile };
                if (!Mail.CanProcess(mail))
                {
                    if (automatic) log.Write(entry, "Skipped - ineligible or unsaved");
                    return;
                }
                if (!automatic)
                {
                    moves.MatchArrival(Mail.Key(mail), entry.EntryId, destination, outlook);
                    return;
                }
                log.Run(entry, delegate
                {
                    entry.Identify(mail);
                    if (moves.MatchArrival(entry.Key, entry.EntryId, destination, outlook)) return;
                    if (string.IsNullOrEmpty(entry.EntryId)) { log.Write(entry, "Skipped - no entry ID"); return; }
                    if (filing && unconfirmed.Contains(entry.Key)) return;
                    if (unconfirmed.Contains(entry.Key)) { log.Write(entry, "Skipped - prior move unconfirmed"); return; }
                    if (!queued.Add(entry.Identity)) { log.Write(entry, "Skipped - duplicate arrival"); return; }
                    try
                    {
                        entry.Due = now().AddSeconds(2);
                        log.Write(entry, "Arrival queued");
                        pending.Enqueue(entry);
                        timer.Start();
                    }
                    catch { queued.Remove(entry.Identity); throw; }
                });
            }
            catch (Exception ex) { NoteFailure(ex); }
        }

        // Run on Outlook's STA, after delivery rules have had a chance to move
        // the message. Never pass a COM object to a worker or retain the event item.
        internal void Drain()
        {
            if (busy || quitting || Paused) return;
            busy = true;
            try
            {
                moves.Drain(outlook, training, 12, TrainingFailure);
                if (Paused) return;
                int count = Math.Min(4, pending.Count);
                for (int i = 0; i < count && !quitting; i++)
                {
                    var entry = pending.Dequeue();
                    if (entry.Due > now() || moves.IsPending(entry.Key))
                    {
                        pending.Enqueue(entry);
                        continue;
                    }
                    try
                    {
                        log.Run(entry, delegate
                        {
                            if (unconfirmed.Contains(entry.Key)) { log.Write(entry, "Skipped - prior move unconfirmed"); return; }
                            object item;
                            try { item = outlook.GetItemFromID(entry.EntryId, entry.Source.StoreId); }
                            catch (COMException ex)
                            {
                                // A rule may have removed this arrival during the delay.
                                // The later source check immediately before Move stays strict.
                                if (ex.ErrorCode != unchecked((int)0x8004010F)) throw;
                                item = null;
                            }
                            if (item == null) { log.Write(entry, "Skipped - message no longer available"); return; }
                            try
                            {
                                var mail = item as Outlook.MailItem;
                                if (!Mail.CanProcess(mail)) { log.Write(entry, "Skipped - ineligible or unsaved"); return; }
                                entry.Observed = Mail.Parent(mail);
                                if (!entry.Source.SameAs(entry.Observed, outlook))
                                {
                                    log.Write(entry, "Skipped - folder changed");
                                    return;
                                }
                                CheckSource(mail, entry);
                                Filter(mail, true, entry);
                            }
                            finally { Mail.Release(item); }
                            if (entry.Target != null) Move(entry, MoveReason.Arrival);
                        });
                    }
                    catch (Exception ex)
                    {
                        if (!unconfirmed.Contains(entry.Key)) NoteFailure(ex);
                    }
                    finally { queued.Remove(entry.Identity); }
                }
                if (!quitting && pending.Count == 0 && moves.Count == 0)
                {
                    try { training.CompactStep(); }
                    catch (Exception ex)
                    {
                        Report("Training compaction failed (0x" + ex.HResult.ToString("X8") +
                               "). Check disk space and file access, then save Settings to retry.");
                    }
                    if (!training.CompactPending && pending.Count == 0 && moves.Count == 0) timer.Stop();
                }
            }
            finally { busy = false; }
        }

        private void NoteFailure(Exception ex)
        {
            if (ex is ActivityLog.LogException) return;
            Report("Automatic filter error at " + DateTime.Now.ToShortTimeString() + " (0x" +
                   ex.HResult.ToString("X8") + "). Check the activity log and message location.");
        }

        private void Filter(Outlook.MailItem mail, bool automatic, Activity entry)
        {
            bool? trained = Model.Label(entry.Key);
            if (automatic && trained.HasValue) { log.Write(entry, "Skipped - already trained"); return; }
            if (automatic && Mail.HasScore(mail)) { log.Write(entry, "Skipped - already scored"); return; }
            var score = Model.Evaluate(Mail.Tokens(mail, settings.MineReceived));
            entry.Probability = score.Probability;
            entry.Target = settings.Destination(score, Model.Ready, trained);
            string hold = null;
            if (entry.Target != null)
            {
                if (entry.ScoreOnly || !Model.CanFile) hold = TrainingHold;
                else if (automatic) hold = Mail.AutomaticMoveHold(mail, now());
            }
            if (hold != null) entry.Target = null;
            entry.Failure = "Score save failed";
            CheckSource(mail, entry);
            Mail.SetScore(mail, score.Probability);
            if (entry.Target == null) log.Write(entry, hold == null ? "Scored - no move" : "Scored - no move - " + hold);
        }

        private void CheckSource(Outlook.MailItem mail, Activity entry)
        {
            if (quitting || mail == null || !FolderRef.SameId(mail.EntryID, entry.EntryId, outlook) ||
                !Mail.CanProcess(mail) || Mail.Key(mail) != entry.Key)
            {
                entry.Failure = "Blocked - message changed";
                throw new InvalidOperationException("Message changed or became unavailable.");
            }
            entry.Observed = Mail.Parent(mail);
            if (!entry.Source.SameAs(entry.Observed, outlook))
            {
                entry.Failure = "Blocked - source changed";
                throw new InvalidOperationException("Message moved to another folder.");
            }
        }

        private enum MoveReason { Arrival, FilterNow, Training }

        private void Move(Activity entry, MoveReason reason)
        {
            if (quitting) return;
            bool automatic = reason == MoveReason.Arrival;
            entry.Failure = "Blocked - destination unavailable or unsafe";
            var folder = OpenFolder(entry.Target);
            object returned = null;
            bool attempted = false;
            try
            {
                entry.Target = Mail.Describe(folder);
                if (entry.Source.SameAs(entry.Target, outlook))
                    throw new InvalidOperationException("The source and destination are the same folder.");
                // Flush the request before the side effect. A missing result after
                // a crash is ambiguous, so it must never trigger an automatic retry.
                log.Write(entry, "Move requested");
                if (!automatic) moves.Forget(entry.Key);
                entry.Failure = "Blocked - cannot verify source";
                // Resolve the original ID again. An older Outlook object can
                // still be cached after another rule has moved the message.
                WithMessage(entry, mail =>
                {
                    if (automatic)
                    {
                        // Read state can change while Outlook saves the score.
                        string hold = Mail.AutomaticMoveHold(mail, now());
                        if (hold != null)
                        {
                            log.Write(entry, "Blocked - " + hold);
                            return;
                        }
                        CheckSource(mail, entry);
                    }
                    // Check again after Save and the last COM calls. Mark and
                    // Recover are always available for explicit training.
                    if (reason != MoveReason.Training && !Model.CanFile)
                    {
                        log.Write(entry, "Blocked - " + TrainingHold);
                        return;
                    }
                    // Outlook can dispatch a manual correction from inside a COM call.
                    if (quitting || (automatic && moves.IsPending(entry.Key)))
                    {
                        entry.Failure = "Blocked - shutdown or pending manual correction";
                        throw new InvalidOperationException("Message can no longer be filed automatically.");
                    }
                    entry.Observed = null;
                    entry.Failure = "Move unconfirmed";
                    unconfirmed.Add(entry.Key);
                    attempted = true;
                    filing = true;
                    try { returned = mail.Move(folder); }
                    finally { filing = false; }
                });

                if (!attempted) return;
                var moved = returned as Outlook.MailItem;
                if (moved == null)
                    throw new InvalidOperationException("Outlook returned no moved item. Check both folders.");
                entry.Observed = Mail.Parent(moved);
                if (Mail.Key(moved) != entry.Key || string.IsNullOrEmpty(moved.EntryID))
                {
                    entry.Failure = "Move unconfirmed - identity mismatch";
                    throw new InvalidOperationException("Unexpected message returned. Check both folders.");
                }
                if (!entry.Target.SameAs(entry.Observed, outlook))
                {
                    entry.Failure = "Move unconfirmed - destination mismatch";
                    throw new InvalidOperationException("Unexpected destination. Check the activity log.");
                }
                unconfirmed.Remove(entry.Key);
                log.Write(entry, "Move verified");
            }
            catch
            {
                if (attempted && unconfirmed.Contains(entry.Key))
                {
                    moveAlerts.Record();
                    if (notify != null) notify();
                }
                throw;
            }
            finally { Mail.Release(returned); Mail.Release(folder); }
        }

        internal SettingsDialog CreateSettingsDialog()
        {
            var warnings = new List<string>();
            moveAlerts.RetryRead();
            long shownMoves = moveAlerts.Count;
            if (moveAlerts.Error != null) warnings.Add(moveAlerts.Error);
            if (shownMoves > 0 && issue != null) warnings.Add(issue);
            if (log.HadError && log.Error == null)
                warnings.Add("Logging resumed after a write failure. Earlier records may be missing.");
            else if (log.Error != null && issue != log.Error && (issue != null || shownMoves > 0))
                warnings.Add(log.Error);
            if (ScoreFieldWarning != null) warnings.Add(ScoreFieldWarning);
            if (StartupMilliseconds >= 1000)
                warnings.Add("SpamBayes took " + StartupMilliseconds.ToString("N0") + " ms to start. Large training files can slow Outlook startup.");
            string warning = warnings.Count == 0 ? null : string.Join(Environment.NewLine, warnings);
            int shownVersion = noticeVersion;
            var dialog = new SettingsDialog(settings.Copy(), Status, warning, Model, PickFolder, log,
                SaveSettings, training != null && training.NeedsRecovery ? (Action)RecoverTraining : null,
                retryAccess ? (Action)RetryTraining : null);
            dialog.Shown += delegate
            {
                // Viewing a transient error acknowledges only that notice, even on Cancel.
                if (shownMoves > 0) moveAlerts.Acknowledge(shownMoves);
                if (!Paused && shownVersion == noticeVersion) issue = null;
                if (notify != null) notify();
            };
            return dialog;
        }

        public void Run(string command, Outlook.Explorer explorer)
        {
            if (quitting) return;
            if (busy) throw new InvalidOperationException("SpamBayes is processing mail. Please try again shortly.");
            busy = true;
            try
            {
                owner = DialogOwner.For(explorer);
                FlushMoves();
                if (command == "SbSettings")
                {
                    // Refresh the dialog after a retry, including when loading
                    // reveals a separate settings or training repair is needed.
                    while (!quitting)
                    {
                        using (var dialog = CreateSettingsDialog())
                            if (dialog.ShowDialog(owner) != DialogResult.Retry) break;
                    }
                    return;
                }

                if (Paused) throw new InvalidOperationException(issue ?? Status);
                if (explorer == null) throw new InvalidOperationException("Open a mail folder first.");
                var selection = explorer.Selection;
                try { Process(command, selection); }
                finally { Mail.Release(selection); }
            }
            finally
            {
                busy = false;
                owner = null;
                if (!quitting && !Paused && training.CompactPending) timer.Start();
            }
        }

        internal Func<string, MessageBoxButtons, DialogResult> Prompt { get; set; }
        private DialogResult Message(string text, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            return Prompt == null ? MessageBox.Show(owner, text, "SpamBayes", buttons, icon) : Prompt(text, buttons);
        }

        private void Process(string command, Outlook.Selection selection)
        {
            bool filter = command == "SbFilter";
            bool clues = command == "SbClues";
            bool spam = command == "SbSpam" || command == "SbSpamOnly";
            bool file = command == "SbSpam" || command == "SbRecover";
            if (!filter && !clues && !file && !spam && command != "SbGoodOnly")
                throw new ArgumentException("Unknown Ribbon command.");

            int count = selection.Count;
            if (count == 0 || clues && count != 1 || count > 500)
                throw new InvalidOperationException(clues ? "Select one message." : "Select 1 to 500 messages.");
            if (file && spam && settings.Spam == null)
                throw new InvalidOperationException("Choose a spam folder in Settings or use Train Only.");
            if (filter && !Model.Ready)
                throw new InvalidOperationException("Train examples of both good mail and spam first.");

            var selected = new List<Activity>();
            string commandName = filter ? "Filter Now" : clues ? "Show Clues" : file ?
                (spam ? "Mark as Spam" : "Recover") : (spam ? "Train spam" : "Train good");
            var errors = new Errors();
            // Snapshot IDs before moving anything, since moving mail changes Selection.
            for (int i = 1; i <= count; i++)
            {
                object raw = null;
                try
                {
                    raw = selection[i];
                    var mail = raw as Outlook.MailItem;
                    if (!Mail.CanProcess(mail)) continue;
                    FolderRef source = Mail.Parent(mail);
                    if (filter && !settings.Watch.SameAs(source, outlook)) continue;
                    if (file && !source.SameAs(settings.Watch, outlook) && !source.SameAs(settings.Spam, outlook)
                        && !source.SameAs(settings.Unsure, outlook)) continue;
                    string id = mail.EntryID;
                    if (string.IsNullOrEmpty(id)) continue;
                    var entry = new Activity(commandName, source, id);
                    log.Run(entry, () => entry.Identify(mail));
                    selected.Add(entry);
                }
                catch (Exception ex) { errors.Add(ex); }
                finally { Mail.Release(raw); }
            }
            if (selected.Count == 0)
                throw new InvalidOperationException(errors.First ??
                    "No eligible mail. Use fully downloaded, unprotected messages. Filter Now works in the monitored folder. Mark and Recover work in the three configured folders.");

            FolderRef destination = spam ? settings.Spam : settings.Watch;
            bool filterMoves = filter && (settings.MoveSpam || settings.MoveUnsure);
            string action = filter ? (filterMoves && Model.CanFile ? "Score selected messages and apply enabled moves"
                                                                  : "Score selected messages in place")
                                   : "Train as " + (spam ? "spam" : "good mail");
            if (file) action += " and move to " + destination.Path;
            if (!clues && (selected.Count > 1 || filterMoves && Model.CanFile) &&
                Message(action + "?\r\n\r\nEligible messages: " + selected.Count + " of " + count,
                    MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return;

            var examples = new List<Example>();
            var learning = new List<Activity>();
            int filtered = 0;
            foreach (Activity entry in selected)
            {
                try
                {
                    log.Run(entry, delegate
                    {
                        WithMessage(entry, mail =>
                        {
                            if (clues)
                            {
                                Score score = Model.Evaluate(Mail.Tokens(mail, settings.MineReceived));
                                entry.Probability = score.Probability;
                                log.Write(entry, "Score preview");
                                CluesDialog.ShowScore(score, settings, Model.Label(entry.Key), Model.IsActive(entry.Key), owner);
                            }
                            else if (filter) Filter(mail, false, entry);
                            else
                            {
                                if (file && !entry.Source.SameAs(destination, outlook)) entry.Target = destination;
                                examples.Add(new Example(entry.Key, spam, Mail.Tokens(mail, settings.MineReceived)));
                                learning.Add(entry);
                            }
                        });
                        if (filter)
                        {
                            if (entry.Target != null) Move(entry, MoveReason.FilterNow);
                            filtered++;
                        }
                    });
                }
                catch (Exception ex) { errors.Add(ex); }
            }
            try { training.Train(examples); }
            catch
            {
                foreach (var entry in learning)
                {
                    try { log.Write(entry, "Training failed"); }
                    catch (IOException) { break; }
                }
                throw;
            }
            foreach (Activity entry in learning)
            {
                try
                {
                    log.Write(entry, spam ? "Trained spam" : "Trained good");
                    if (entry.Target != null) log.Run(entry, () => Move(entry, MoveReason.Training));
                }
                catch (Exception ex) { errors.Add(ex); }
            }
            if (errors.Count > 0 || count > 1 || !file && !clues)
            {
                string result = filter ? "Filtered: " + filtered : clues ? "Could not show clues." :
                    "Trained: " + examples.Count + ". Active examples: " + Model.Good +
                    " good, " + Model.Spam + " spam. Labels only: " + Model.LabelOnly + ".";
                if (filterMoves && !Model.CanFile) result += "\r\nScore only - " + TrainingHold + ".";
                if (count > selected.Count) result += "\r\nSkipped during selection: " + (count - selected.Count);
                if (errors.Count > 0) result += "\r\nErrors: " + errors.Count + ". " + errors.First;
                Message(result, MessageBoxButtons.OK,
                    errors.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
            }
        }

        private void WithMessage(Activity entry, Action<Outlook.MailItem> action)
        {
            object raw = outlook.GetItemFromID(entry.EntryId, entry.Source.StoreId);
            try
            {
                var mail = raw as Outlook.MailItem;
                CheckSource(mail, entry);
                action(mail);
            }
            finally { Mail.Release(raw); }
        }

        private sealed class Errors
        {
            public string First;
            public int Count;
            public void Add(Exception ex) { Count++; if (First == null) First = ex.Message; }
        }

        internal void BeginQuit()
        {
            quitting = true;
            timer.Stop();
        }

        public void Dispose()
        {
            if (quitting)
            {
                timer.Dispose();
                if (training != null) training.Dispose();
                return;
            }
            try { if (moves != null) FlushMoves(); }
            finally
            {
                Unsubscribe();
                timer.Dispose();
                if (training != null) training.Dispose();
                Mail.Release(outlook);
            }
        }
    }
}
