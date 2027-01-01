using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using SpamBayes;
using Outlook = Microsoft.Office.Interop.Outlook;

// Exercise the production session against in-memory implementations of the
// narrow slice of Outlook's object model we consume. No profile or COM server.
internal sealed class MailboxTests : RealProxy
{
    private sealed class Events : FolderEvents
    {
        public readonly Dictionary<string, Outlook.MAPIFolderEvents_12_BeforeItemMoveEventHandler> Before =
            new Dictionary<string, Outlook.MAPIFolderEvents_12_BeforeItemMoveEventHandler>();
        public readonly Dictionary<string, Outlook.ItemsEvents_ItemAddEventHandler> Added =
            new Dictionary<string, Outlook.ItemsEvents_ItemAddEventHandler>();

        public override Action Moves(Outlook.MAPIFolder folder, Outlook.MAPIFolderEvents_12_BeforeItemMoveEventHandler handler)
        {
            string id = folder.EntryID;
            Before.Add(id, handler);
            return () => Before.Remove(id);
        }

        public override Action Arrivals(Outlook.MAPIFolder folder, Outlook.ItemsEvents_ItemAddEventHandler handler)
        {
            string id = folder.EntryID;
            Added.Add(id, handler);
            return () => Added.Remove(id);
        }
    }

    private readonly Func<IMethodCallMessage, object> handle;
    private MailboxTests(Type t, Func<IMethodCallMessage, object> handler) : base(t) { handle = handler; }
    private static T Stub<T>(Func<IMethodCallMessage, object> handler)
    {
        return (T)new MailboxTests(typeof(T), handler).GetTransparentProxy();
    }
    public override IMessage Invoke(IMessage message)
    {
        var call = (IMethodCallMessage)message;
        try { return new ReturnMessage(handle(call), null, 0, call.LogicalCallContext, call); }
        catch (Exception ex) { return new ReturnMessage(ex, call); }
    }

    private static IEnumerable<Example> FilingExamples(int pairs = 50)
    {
        for (int i = 1; i <= pairs; ++i)
        {
            yield return new Example("spam-" + i, true, new[] { "prize", "cash", "lottery" });
            yield return new Example("good-" + i, false, new[] { "project", "meeting", "report" });
        }
    }

    public static void Run(string root)
    {
        var events = new Events();
        DateTime now = DateTime.UtcNow;
        Func<DateTime> clock = () => now;
        var folders = new Dictionary<string, Outlook.MAPIFolder>();
        var definitions = new Dictionary<string, Outlook.UserDefinedProperty>();
        var numeric = Stub<Outlook.UserDefinedProperty>(c => Outlook.OlUserPropertyType.olNumber);
        var textField = Stub<Outlook.UserDefinedProperty>(c => Outlook.OlUserPropertyType.olText);
        var added = new List<string>();
        string readOnly = null;
        var storeDefaults = new Dictionary<Outlook.OlDefaultFolders, string> {
            { Outlook.OlDefaultFolders.olFolderDeletedItems, "Trash" },
            { Outlook.OlDefaultFolders.olFolderOutbox, "Outgoing" },
            { Outlook.OlDefaultFolders.olFolderJunk, "Spam" }
        };
        var parents = new Dictionary<string, string> { { "Nested", "Trash" } };
        int outboxError = 0;
        var mailbox = Stub<Outlook.Store>(c => {
            if (c.MethodName == "GetDefaultFolder" && outboxError != 0 &&
                (Outlook.OlDefaultFolders)c.Args[0] == Outlook.OlDefaultFolders.olFolderOutbox)
                throw new COMException("Outbox lookup", outboxError);
            if (c.MethodName == "GetDefaultFolder") return folders[storeDefaults[(Outlook.OlDefaultFolders)c.Args[0]]];
            if (c.MethodName == "GetRootFolder") return folders["Root"];
            throw new Exception(c.MethodName);
        });
        foreach (string id in new[] { "Inbox", "Spam", "Unsure", "Elsewhere", "Trash", "Outgoing", "Root", "Nested", "Search", "Post", "alias-Trash" })
        {
            string captured = id;
            var folderProperties = Stub<Outlook.PropertyAccessor>(c => captured == "Search" ? 2 : 1);
            var columns = Stub<Outlook.UserDefinedProperties>(c => {
                Tests.Check((string)c.Args[0] == "SpamBayes Score", "Score column name");
                if (c.MethodName == "Find")
                {
                    Outlook.UserDefinedProperty existing;
                    definitions.TryGetValue(captured, out existing);
                    return existing;
                }
                if (c.MethodName != "Add") throw new Exception(c.MethodName);
                if (captured == readOnly) throw new COMException("Read-only folder", unchecked((int)0x80070005));
                Tests.Check((Outlook.OlUserPropertyType)c.Args[1] == Outlook.OlUserPropertyType.olNumber &&
                            Convert.ToInt32(c.Args[2]) == (int)Outlook.OlFormatNumber.olFormatNumberTruncated,
                            "Numeric score with no decimal digits");
                added.Add(captured);
                definitions.Add(captured, numeric);
                return numeric;
            });
            folders[id] = Stub<Outlook.MAPIFolder>(c => {
                switch (c.MethodName)
                {
                    case "get_DefaultItemType": return captured == "Post" ? Outlook.OlItemType.olPostItem : Outlook.OlItemType.olMailItem;
                    case "get_PropertyAccessor": return folderProperties;
                    case "get_EntryID": case "get_FolderPath": return captured;
                    case "get_StoreID": return "store";
                    case "get_Store": return mailbox;
                    case "get_Parent": return folders[parents.ContainsKey(captured) ? parents[captured] : "Root"];
                    case "get_UserDefinedProperties": return columns;
                    case "get_CurrentView": return null;
                    default: throw new Exception(c.MethodName);
                }
            });
        }
        var parent = folders["Inbox"];
        string entryId = "entry";
        byte[] searchKey = { 1, 2, 3 };
        string headers = null;
        bool onlyAnsi = false, noHeaders = false;
        var accessor = Stub<Outlook.PropertyAccessor>(c => {
            switch ((string)c.Args[0])
            {
                case "http://schemas.microsoft.com/mapi/proptag/0x300B0102": return searchKey;
                case "http://schemas.microsoft.com/mapi/proptag/0x007D001F":
                    if (!onlyAnsi && !noHeaders) return headers;
                    break;
                case "http://schemas.microsoft.com/mapi/proptag/0x007D001E":
                    if (!noHeaders) return headers;
                    break;
                default: throw new Exception("Unknown MAPI property");
            }
            throw new COMException("Header property missing", unchecked((int)0x8004010F));
        });
        bool brokenAttachment = false;
        var attachment = Stub<Outlook.Attachment>(c => { throw new COMException("Filename not supported"); });
        var files = Stub<Outlook.Attachments>(c => c.MethodName == "get_Count" ? (object)(brokenAttachment ? 1 : 0) : attachment);
        string body = "prize cash lottery";
        bool unread = true, readError = false, dateError = false;
        DateTime received = now;
        bool saved = true;
        double? value = null;
        int saves = 0;
        int moveCalls = 0;
        Action afterSave = null;
        Func<Outlook.MAPIFolder, object> moveResult = null;
        var field = Stub<Outlook.UserProperty>(c => {
            if (c.MethodName == "get_Type") return Outlook.OlUserPropertyType.olNumber;
            if (c.MethodName == "get_Value") return value;
            value = (double)c.Args[0];
            return null;
        });
        var fields = Stub<Outlook.UserProperties>(c => c.MethodName == "Find" && !value.HasValue ? null : field);
        bool sent = true;
        Outlook.MailItem mail = null;
        Action<Outlook.MAPIFolder> move = to => {
            bool cancel = false;
            if (events.Before.ContainsKey(parent.EntryID))
                events.Before[parent.EntryID](mail, to, ref cancel);
            if (cancel) throw new Exception("Add-in cancelled a move.");
            parent = to;
            if (events.Added.ContainsKey(to.EntryID)) events.Added[to.EntryID](mail);
        };
        mail = Stub<Outlook.MailItem>(c => {
            switch (c.MethodName)
            {
                case "get_EntryID": return entryId;
                case "get_Parent": return parent;
                case "get_Attachments": return files;
                case "get_MessageClass": return "IPM.Note";
                case "get_Sent": return sent;
                case "get_Saved": return saved;
                case "get_UnRead":
                    if (readError) throw new COMException("Read state unavailable");
                    return unread;
                case "get_ReceivedTime":
                    if (dateError) throw new COMException("No delivery time");
                    return received;
                case "get_Permission": return Outlook.OlPermission.olUnrestricted;
                case "get_DownloadState": return Outlook.OlDownloadState.olFullItem;
                case "get_Body": return body;
                case "get_SenderName": return "";
                case "get_SenderEmailAddress": return "generator@example.org";
                case "get_Subject": return "Private\tstatus\r\nnotice";
                case "get_PropertyAccessor": return accessor;
                case "get_UserProperties": return fields;
                case "Save": saves++; if (afterSave != null) afterSave(); return null;
                case "Move":
                    moveCalls++;
                    var destination = (Outlook.MAPIFolder)c.Args[0];
                    if (moveResult != null) return moveResult(destination);
                    move(destination);
                    return mail;
                default: throw new Exception(c.MethodName);
            }
        });
        int opens = 0;
        const int notFound = unchecked((int)0x8004010F);
        int missingItemError = notFound;
        var space = Stub<Outlook.NameSpace>(c => {
            switch (c.MethodName)
            {
                case "get_CurrentProfileName": return "test";
                case "CompareEntryIDs":
                    if (c.Args.Contains("bad-arg")) throw new ArgumentException("Invalid argument");
                    if (c.Args.Contains("bad-id")) throw new COMException("Invalid folder ID", unchecked((int)0x80040107));
                    return string.Equals(((string)c.Args[0]).Replace("alias-", ""),
                        ((string)c.Args[1]).Replace("alias-", ""), StringComparison.OrdinalIgnoreCase);
                case "GetDefaultFolder": return folders["Inbox"];
                case "GetItemFromID":
                    opens++;
                    if (!string.Equals((string)c.Args[0], entryId, StringComparison.OrdinalIgnoreCase))
                        throw new COMException("Old entry ID", missingItemError);
                    return mail;
                case "GetFolderFromID": return folders[(string)c.Args[0]];
                default: throw new Exception(c.MethodName);
            }
        });
        var app = Stub<Outlook.Application>(c => c.MethodName == "ActiveExplorer" ? null : space);
        var selection = Stub<Outlook.Selection>(c => c.MethodName == "get_Count" ? (object)1 : mail);
        var explorer = Stub<Outlook.Explorer>(c => selection);
        using (var session = new MailSession(app, root, events))
        {
            Tests.Check(session.ScoreFieldWarning == null && added.SequenceEqual(new[] { "Inbox" }),
                        "Register the default Inbox before training");
        }
        string profile = Directory.GetDirectories(Path.Combine(root, "SpamBayes.Outlook2021")).Single();
        var settings = new Settings { Watch = Tests.Folder("Inbox"), Spam = Tests.Folder("Spam"), MoveSpam = true,
                                      Unsure = Tests.Folder("Unsure"), MoveUnsure = false };
        string settingsFile = Path.Combine(profile, "settings.xml");
        settings.Save(settingsFile);
        string database = Path.Combine(profile, "training.sb");
        using (var store = new TrainingStore(database))
            store.Train(FilingExamples().ToList());
        byte[] previousTraining = File.ReadAllBytes(database);
        byte[] previousSettings = File.ReadAllBytes(settingsFile);
        value = 81.25;
        using (var session = new MailSession(app, root, events))
        {
            Tests.Check(session.ScoreFieldWarning == null &&
                added.SequenceEqual(new[] { "Inbox", "Spam", "Unsure" }), "Upgrade adds both missing destination fields");
        }
        Tests.Check(File.ReadAllBytes(database).SequenceEqual(previousTraining) &&
            File.ReadAllBytes(settingsFile).SequenceEqual(previousSettings), "Upgrade keeps training and settings");
        using (var session = new MailSession(app, root, events, clock))
        {
            Tests.Check(session.ScoreFieldWarning == null && added.Count == 3, "Restart reuses all three fields");
            session.SaveSettings(settings);
            Tests.Check(session.ScoreFieldWarning == null && added.Count == 3, "Repeated saves reuse numeric fields");

            var changed = settings.Copy();
            changed.Watch = Tests.Folder("Elsewhere");
            session.SaveSettings(changed);
            Tests.Check(added.Last() == "Elsewhere" && added.Count == 4, "Register newly chosen monitor");
            definitions.Remove("Spam");
            definitions.Remove("Unsure");
            readOnly = "Spam";
            session.SaveSettings(settings);
            Tests.Check(session.ScoreFieldWarning.Contains("Spam field (0x80070005)") && definitions.ContainsKey("Unsure"),
                        "Registration continues after read-only folder");
            readOnly = null;
            session.SaveSettings(settings);
            Tests.Check(session.ScoreFieldWarning == null && definitions["Spam"] == numeric, "Retry on save");
            definitions["Unsure"] = textField;
            session.SaveSettings(settings);
            Tests.Check(session.ScoreFieldWarning.Contains("Unsure (wrong field type)") &&
                definitions["Unsure"] == textField, "Leave conflicting fields intact");
            Tests.Check(saves == 0 && value == 81.25 && parent == folders["Inbox"],
                        "Registering fields does not rescore or move mail");

            definitions["Unsure"] = numeric;
            var automatic = settings.Copy();
            automatic.Automatic = true;
            session.SaveSettings(automatic);
            Tests.Check(session.ScoreFieldWarning == null && events.Before.Count == 3 && events.Added.Count == 2,
                        "All training subscriptions survive a settings change");
            Action arrive = () => events.Added["Inbox"](mail);
            Action drain = () => { now = now.AddSeconds(2); session.Drain(); };
            value = null;
            arrive();
            parent = folders["Elsewhere"];
            drain();
            Tests.Check(saves == 0, "Mail already moved by a delivery rule");
            parent = folders["Inbox"];
            sent = false;
            arrive(); drain();
            Tests.Check(saves == 0, "Draft");
            sent = true;
            arrive(); drain();
            Tests.Check(value > 90 && saves == 1 && parent == folders["Spam"], "Spam filing");
            drain();
            Tests.Check(session.Model.Spam == 50 && session.Model.Good == 50 && value == Math.Round(value.Value),
                        "Automatic filing saves an integer without learning its own prediction");
            session.Run("SbRecover", explorer);
            Tests.Check(parent == folders["Inbox"], "Recover");
            arrive(); drain();
            Tests.Check(saves == 1 && parent == folders["Inbox"], "Recovered mail stays put");
            session.Run("SbSpam", explorer);
            drain();
            Tests.Check(parent == folders["Spam"], "Mark spam");
        }
        using (var store = new TrainingStore(database))
            Tests.Check(store.Model.Spam == 51 && store.Model.Good == 50, "Learning after moves");
        Tests.Check(events.Added.Count == 0 && events.Before.Count == 0, "Dispose detaches folder events");

        string key = Convert.ToBase64String(searchKey);
        using (var session = new MailSession(app, root, events))
        {
            int originalSaves = saves;
            move(folders["Inbox"]);
            session.Drain();
            Tests.Check(session.Model.Label(key) == false && session.Model.Good == 51 && session.Model.Spam == 50,
                        "Spam to Inbox corrects a previous spam label");
            Tests.Check(parent == folders["Inbox"] && saves == originalSaves, "Recovery bypasses incoming filter");
            move(folders["Spam"]);
            session.Drain();
            Tests.Check(session.Model.Label(key) == true && session.Model.Good == 50 && session.Model.Spam == 51,
                        "Inbox to Spam corrects a previous ham label");

            move(folders["Unsure"]);
            session.Drain();
            Tests.Check(session.Model.Label(key) == true, "Moving to Unsure does not change the label");
            move(folders["Spam"]);
            events.Added["Spam"](mail);
            session.Drain();
            Tests.Check(session.Model.Spam == 51, "Repeated spam move and duplicate destination event are idempotent");

            searchKey = new byte[] { 4, 5, 6 };
            key = Convert.ToBase64String(searchKey);
            parent = folders["Elsewhere"];
            move(folders["Spam"]);
            session.Drain();
            Tests.Check(session.Model.Label(key) == null, "Arriving from another folder is not a spam signal");
            parent = folders["Unsure"];
            bool cancel = true;
            events.Before["Unsure"](mail, folders["Spam"], ref cancel);
            Tests.Check(cancel, "Cancellation flag is preserved");
            cancel = false;
            events.Before["Unsure"](mail, null, ref cancel);
            events.Before["Unsure"](mail, folders["Spam"], ref cancel);
            session.Drain();
            Tests.Check(session.Model.Label(key) == null, "An announced move without arrival does not train");
            // A fresh move changes EntryID, but the search key is stable.
            events.Before["Unsure"](mail, folders["Spam"], ref cancel);
            entryId = "changed";
            parent = folders["Spam"];
            events.Added["Spam"](mail);
            session.Drain();
            Tests.Check(session.Model.Label(key) == true && session.Model.Spam == 52,
                        "Unsure to Spam learns with a new entry ID");

            move(folders["Inbox"]);
            move(folders["Spam"]);
            move(folders["Inbox"]);
            session.Drain();
            Tests.Check(session.Model.Label(key) == false && session.Model.Good == 51 && session.Model.Spam == 51,
                        "Quick reversals use the final destination");
            Tests.Check(saves == originalSaves && parent == folders["Inbox"], "Manual training leaves old scores intact");
            session.SaveSettings(settings);
            events.Before["Inbox"](mail, folders["Spam"], ref cancel);
            parent = folders["Spam"];
            // Simulate a bulk move with no destination ItemAdd event.
            session.Drain();
            Tests.Check(session.Model.Label(key) == true && session.Model.Spam == 52,
                        "Stable EntryID supports moves without ItemAdd with automatic filtering off");
            move(folders["Inbox"]);
            // Dispose before a timer tick to exercise the final drain.
        }
        using (var store = new TrainingStore(database))
            Tests.Check(store.Model.Label(key) == false && store.Model.Good == 51 && store.Model.Spam == 51,
                        "Final correction survives restart");

        string fresh = Path.Combine(root, "no-training");
        using (var session = new MailSession(app, fresh, events))
        {
            session.SaveSettings(settings);
            parent = folders["Inbox"];
            move(folders["Spam"]);
            session.Drain();
            Tests.Check(session.Model.Spam == 1 && session.Model.Good == 0, "Learn spam from an empty model");
            searchKey = new byte[] { 7, 8, 9 };
            move(folders["Inbox"]);
            session.Drain();
            Tests.Check(session.Model.Ready && session.Model.Good == 1, "Learn ham before filtering is ready");
            move(folders["Unsure"]);
            move(folders["Inbox"]);
            session.Drain();
            Tests.Check(session.Model.Good == 1 && session.Model.Spam == 1, "Unrequested routes are ignored");
        }
        Mail.SetScore(mail, 0.125);
        Tests.Check(value == 13, "Round half a percentage point upward");
        Mail.SetScore(mail, 0.89999);
        Tests.Check(value == 90 && new Score { Probability = 0.89999 }.Classify(20, 90) == Verdict.Unsure,
                    "Column rounding does not affect thresholds");

        var history = new ActivityLog(profile);
        var records = history.Months().SelectMany(history.Read).ToList();
        foreach (string command in new[] { "Automatic", "Recover", "Mark as Spam" })
        {
            var verified = records.Single(r => r[1] == command && r[2] == "Move verified");
            Tests.Check(records.Any(r => r[2] == "Move requested" && r[9] == verified[9]),
                        command + " request and result persist across restarts");
            Tests.Check(verified[6] != verified[7] && verified[7] == verified[8], command + " verified folders");
        }
        Tests.Check(records.Any(r => r[2] == "Skipped - folder changed") &&
                    records.Any(r => r[2] == "Skipped - already trained"), "Automatic skips logged");
        Tests.Check(records.Any(r => r[1] == "Move training" && r[2].Contains("trained good") &&
                    r[6] == "Spam" && r[8] == "Inbox"), "Drag training logged");
        Tests.Check(records.All(r => !string.Join(" ", r).Contains("prize cash lottery")), "No body in log");

        // The same synthetic account has default folders with arbitrary display names.
        // Run fault scenarios through the production automatic event queue.
        string safetyRoot = Path.Combine(root, "safety");
        string safetyProfile;
        using (var session = new MailSession(app, safetyRoot, events, clock))
        {
            safetyProfile = Directory.GetDirectories(Path.Combine(safetyRoot, AddIn.ProgramId)).Single();
            var enabled = settings.Copy();
            enabled.Automatic = true;
            session.SaveSettings(enabled);
            var savedFile = Path.Combine(safetyProfile, "settings.xml");
            var before = File.ReadAllBytes(savedFile);
            foreach (string id in new[] { "Trash", "Outgoing", "Nested", "Root", "Search", "alias-Trash" })
            foreach (string role in new[] { "Watch", "Spam", "Unsure" })
            {
                var invalid = enabled.Copy();
                if (role == "Watch") invalid.Watch = Tests.Folder(id);
                if (role == "Spam") invalid.Spam = Tests.Folder(id);
                if (role == "Unsure") invalid.Unsure = Tests.Folder(id);
                bool blocked = false;
                try { session.SaveSettings(invalid); }
                catch (InvalidDataException) { blocked = true; }
                Tests.Check(blocked && before.SequenceEqual(File.ReadAllBytes(savedFile)),
                            role + " rejects " + id + " without changing settings");
            }
            Tests.Check(session.ScoreFieldWarning == null, "Existing Junk E-mail is allowed without prompting");
            var audit = new ActivityLog(safetyProfile);
            Func<string[]> last = () => audit.Read(audit.Months()[0])[0];
            foreach (var example in FilingExamples()) session.Model.Learn(example);
            int sequence = 0;
            Action deliver = () => {
                parent = folders["Inbox"];
                entryId = "delivery" + (++sequence);
                searchKey = new byte[] { 37, (byte)sequence };
                value = null;
                events.Added["Inbox"](mail);
                now = now.AddSeconds(2);
                session.Drain();
            };
            moveCalls = 0;
            afterSave = () => parent = folders["Elsewhere"];
            deliver();
            Tests.Check(moveCalls == 0 && last()[2].StartsWith("Blocked - source changed") &&
                        last()[8] == "Elsewhere", "A competing rule during Save wins");
            afterSave = () => searchKey = new byte[] { 254 };
            deliver();
            Tests.Check(moveCalls == 0 && last()[2].StartsWith("Blocked - message changed"),
                        "EntryID reuse with a different search key stops the move");
            afterSave = () => entryId = "moved-away";
            deliver();
            Tests.Check(moveCalls == 0 && last()[2].StartsWith("Blocked - cannot verify source"),
                        "Reopen the original EntryID after scoring");
            afterSave = () => { throw new COMException("Save failed"); };
            deliver();
            Tests.Check(moveCalls == 0 && last()[2].StartsWith("Score save failed"), "Failed score save stops filing");
            afterSave = null;
            parents["Spam"] = "Trash";
            deliver();
            Tests.Check(moveCalls == 0 && last()[2].StartsWith("Blocked - destination"),
                        "Destination moved under Deleted Items after settings were saved");
            parents.Remove("Spam");
            moveResult = to => null;
            deliver();
            Tests.Check(moveCalls == 1 && last()[2].StartsWith("Move unconfirmed"), "No result is not success");
            moveResult = to => { parent = folders["Elsewhere"]; return mail; };
            deliver();
            Tests.Check(moveCalls == 2 && last()[2].StartsWith("Move unconfirmed - destination") &&
                        last()[8] == "Elsewhere", "Unexpected destination is recorded");
            moveResult = to => { parent = to; searchKey = new byte[] { 99 }; return mail; };
            deliver();
            Tests.Check(moveCalls == 3 && last()[2].StartsWith("Move unconfirmed - identity"),
                        "Unexpected identity is recorded");
            moveResult = to => { parent = to; throw new COMException("Provider error after move"); };
            deliver();
            session.Drain();
            Tests.Check(moveCalls == 4 && last()[2].StartsWith("Move unconfirmed") && parent == folders["Spam"],
                        "Ambiguous COM error never retries or rolls back");
            bool requested = false;
            moveResult = to => {
                requested = last()[2] == "Move requested";
                entryId = "new-id";
                move(to);
                return mail;
            };
            deliver();
            var result = last();
            Tests.Check(requested && moveCalls == 5 && result[2] == "Move verified" && result[11] != entryId,
                        "Request is durable before Move and changed EntryID is allowed");
            Tests.Check(double.Parse(result[3], System.Globalization.CultureInfo.InvariantCulture) > 90 &&
                        result[4] == "generator@example.org" && result[5] == "Private status  notice" &&
                        result[6] == "Inbox" && result[7] == "Spam" && result[8] == "Spam",
                        "Searchable sender, sanitized subject, score and locations");
            string fileName = Path.Combine(safetyProfile, "Activity", audit.Months()[0] + ".sblog");
            Tests.Check(!File.ReadAllText(fileName).Contains("generator@example.org"), "Protect metadata at rest");
            using (File.Open(fileName, FileMode.Open, FileAccess.Read, FileShare.Read)) deliver();
            Tests.Check(moveCalls == 5 && parent == folders["Inbox"], "No filing when the log is locked");
            File.AppendAllText(fileName, "partial-record");
            var scoring = enabled.Copy();
            scoring.MoveSpam = false;
            session.SaveSettings(scoring);
            deliver();
            Tests.Check(moveCalls == 5 && last()[2] == "Scored - no move" &&
                        audit.Read(audit.Months()[0]).Any(r => r[2] == "Unreadable activity record"),
                        "An incomplete record is reported without hiding subsequent results");
            moveResult = null;
            // Persist a legacy unsafe assignment without going through the safety UI.
            enabled.Spam = Tests.Folder("Trash");
            enabled.Save(savedFile);
        }
        using (var session = new MailSession(app, safetyRoot, events, clock))
        {
            Tests.Check(session.ScoreFieldWarning.Contains("Spam blocked") && !events.Before.ContainsKey("Trash"),
                        "Existing unsafe configuration can be opened for repair");
            Tests.Check(session.NeedsAttention && session.Status.StartsWith("4 moves unconfirmed"),
                        "Four ambiguous moves survive other errors, settings saves and restart");
            session.StartupMilliseconds = 1400;
            using (var dialog = session.CreateSettingsDialog())
            {
                Tests.Check(HasText(dialog, "4 moves unconfirmed") && HasText(dialog, "Spam blocked") &&
                            HasText(dialog, "ms to start"), "Move, folder and startup notices appear together");
                ViewAndCancel(dialog);
                Tests.Check(!session.NeedsAttention, "Viewing Settings acknowledges the persisted count");
            }
            foreach (var example in FilingExamples()) session.Model.Learn(example);
            parent = folders["Inbox"];
            value = null;
            events.Added["Inbox"](mail);
            now = now.AddSeconds(2);
            session.Drain();
            Tests.Check(moveCalls == 5 && parent == folders["Inbox"], "Legacy unsafe destination blocked at runtime");
            move(folders["Trash"]);
            session.Drain();
            Tests.Check(session.Model.Spam == 50, "Deleting mail cannot train through a legacy Trash assignment");
            parent = folders["Inbox"];
            events.Added["Inbox"](mail);
        }
        var finalLog = new ActivityLog(safetyProfile);
        Tests.Check(finalLog.Read(finalLog.Months()[0])[0][2].Contains("monitoring stopped"),
                    "Explicit disconnect records an item still queued for scoring");
        using (var session = new MailSession(app, safetyRoot, events, clock))
            Tests.Check(!session.NeedsAttention, "Acknowledged count stays cleared on next startup");

        string reviewRoot = Path.Combine(root, "review");
        string reviewProfile;
        var options = settings.Copy();
        options.MoveSpam = options.MoveUnsure = options.Automatic = true;
        int alerts = 0;
        using (var session = new MailSession(app, reviewRoot, events, clock, () => alerts++))
        {
            session.Prompt = (text, buttons) => System.Windows.Forms.DialogResult.OK;
            outboxError = unchecked((int)0x8004010F);
            session.SaveSettings(options);
            Tests.Check(session.ScoreFieldWarning == null, "Secondary PST without an Outbox");
            outboxError = unchecked((int)0x80070005);
            bool blocked = false;
            try { session.SaveSettings(options); } catch (COMException) { blocked = true; }
            Tests.Check(blocked, "Access denied is not a missing Outbox");
            outboxError = 0;
            reviewProfile = Directory.GetDirectories(Path.Combine(reviewRoot, AddIn.ProgramId)).Single();
            var audit = new ActivityLog(reviewProfile);
            Func<string[]> last = () => audit.Read(audit.Months()[0])[0];
            session.StartupMilliseconds = 999;
            using (var dialog = session.CreateSettingsDialog())
                Tests.Check(!HasText(dialog, "ms to start"), "Fast startup has no advisory");
            session.StartupMilliseconds = 1000;
            using (var dialog = session.CreateSettingsDialog())
                Tests.Check(HasText(dialog, "ms to start") && !session.NeedsAttention,
                            "One second startup is advisory only");
            foreach (var example in FilingExamples()) session.Model.Learn(example);
            int sequence = 0;
            Action reset = () =>
            {
                entryId = "Review" + (++sequence);
                searchKey = BitConverter.GetBytes(sequence);
                parent = folders["Inbox"];
                value = null; saves = moveCalls = 0; saved = true;
                unread = true; received = now; readError = dateError = false;
                afterSave = null; moveResult = null; body = "prize cash lottery";
            };
            Action arrive = () => events.Added["Inbox"](mail);
            Action tick = () => { now = now.AddSeconds(2); session.Drain(); };
            reset();
            arrive();
            now = now.AddMilliseconds(1700);
            reset();
            arrive();
            now = now.AddMilliseconds(300);
            session.Drain();
            Tests.Check(saves == 0 && moveCalls == 0 && !session.NeedsAttention &&
                        last()[2] == "Skipped - message no longer available" && last()[11] == "Review1",
                        "A disappeared arrival is a quiet skip and a later arrival gets its own delay");
            tick();
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "Regular new delivery still files");

            reset(); arrive(); entryId = "access-denied";
            missingItemError = unchecked((int)0x80070005);
            tick();
            missingItemError = notFound;
            Tests.Check(saves == 0 && moveCalls == 0 && session.NeedsAttention && last()[2].Contains("80070005"),
                        "Access denied at initial lookup still raises an alert");
            using (var stale = session.CreateSettingsDialog())
            {
                reset(); arrive(); afterSave = () => entryId = "gone-after-save"; tick();
                ViewAndCancel(stale);
                Tests.Check(saves == 1 && moveCalls == 0 && session.NeedsAttention &&
                            last()[2].StartsWith("Blocked - cannot verify source") && last()[2].Contains("8004010F"),
                            "A later not-found before Move remains an error and a stale dialog cannot clear it");
                session.SaveSettings(options.Copy());
                Tests.Check(session.NeedsAttention, "Saving must not acknowledge an unseen notice");
            }
            using (var dialog = session.CreateSettingsDialog()) ViewAndCancel(dialog);
            Tests.Check(!session.NeedsAttention, "Viewing a transient error acknowledges it even on Cancel");

            reset(); arrive();
            FileStream heldLog = null;
            moveResult = to =>
            {
                parent = to;
                heldLog = File.Open(Path.Combine(reviewProfile, "Activity", audit.Months()[0] + ".sblog"),
                                    FileMode.Open, FileAccess.Read, FileShare.Read);
                return mail;
            };
            try { tick(); }
            finally { if (heldLog != null) heldLog.Dispose(); }
            Tests.Check(moveCalls == 1 && parent == folders["Spam"] && session.NeedsAttention &&
                        session.Status.StartsWith("Activity log write failed") && last()[2] == "Move requested",
                        "Verified move followed by a failed result write reports a logging problem");
            parent = folders["Inbox"]; arrive(); tick();
            Tests.Check(moveCalls == 1 && last()[2] == "Skipped - already scored",
                        "Logging failure leaves no false unconfirmed mark");
            using (var dialog = session.CreateSettingsDialog()) ViewAndCancel(dialog);
            Tests.Check(!session.NeedsAttention, "Transient logging warning acknowledged");

            reset(); value = 3; parent = folders["Trash"];
            move(folders["Inbox"]); tick();
            Tests.Check(value == 3 && saves == 0 && moveCalls == 0 && last()[2].Contains("already scored"),
                        "Restoring a scored message cannot automatically refile or rescore it");
            session.Run("SbFilter", explorer);
            Tests.Check(saves == 1 && moveCalls == 1 && value > 90 && parent == folders["Spam"],
                        "Filter Now explicitly rescores and files untrained messages");
            reset(); value = 0; arrive(); tick();
            Tests.Check(saves == 0 && moveCalls == 0, "Zero is a valid previous score");

            reset(); parent = folders["Trash"]; received = now.AddDays(-30);
            move(folders["Inbox"]); tick();
            Tests.Check(value > 90 && saves == 1 && parent == folders["Inbox"] && moveCalls == 0 &&
                        last()[2].Contains("older than 72 hours") && !session.NeedsAttention,
                        "Old unscored mail restored from Deleted Items is scored in place");
            session.Run("SbFilter", explorer);
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "Filter Now can file old mail deliberately");
            reset(); body = "prize project"; unread = false; arrive(); tick();
            Tests.Check(value == 50 && saves == 1 && moveCalls == 0 && last()[2].Contains("already read"),
                        "Read mail stays in place instead of going to Unsure");
            reset(); arrive(); unread = false; tick();
            Tests.Check(value > 90 && moveCalls == 0, "Reading a message during the delay prevents automatic filing");
            reset(); afterSave = () => unread = false; arrive(); tick();
            Tests.Check(value > 90 && moveCalls == 0 && last()[2] == "Blocked - already read" && !session.NeedsAttention,
                        "Read state is checked again on the freshly reopened message");
            reset(); afterSave = () => received = now.AddDays(-4); arrive(); tick();
            Tests.Check(value > 90 && moveCalls == 0 && last()[2] == "Blocked - older than 72 hours",
                        "Delivery time is checked again after saving");
            reset(); received = now.AddSeconds(10); arrive(); tick();
            Tests.Check(value > 90 && moveCalls == 1 && parent == folders["Spam"] && last()[2] == "Move verified",
                        "Server clock ahead of the PC does not suppress automatic filing");
            reset(); received = now.AddDays(1); body = "prize project"; arrive(); tick();
            Tests.Check(moveCalls == 1 && parent == folders["Unsure"], "A future date alone cannot bypass filing");
            reset(); received = now.AddSeconds(10); unread = false; arrive(); tick();
            Tests.Check(moveCalls == 0 && value > 90 && last()[2].Contains("already read"),
                        "An ahead-of-clock timestamp does not override the unread requirement");
            reset(); dateError = true; arrive(); tick();
            Tests.Check(value > 90 && moveCalls == 0 && last()[2].Contains("cannot confirm"), "Missing delivery time");
            reset(); readError = true; arrive(); tick();
            Tests.Check(value > 90 && moveCalls == 0 && last()[2].Contains("cannot confirm"), "Missing read state");
            reset(); received = now.AddHours(-72).AddSeconds(2); arrive(); tick();
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "Unread at exactly 72 hours is eligible");
            reset(); received = now.AddHours(-72).AddSeconds(1); arrive(); tick();
            Tests.Check(moveCalls == 0 && value > 90, "Beyond 72 hours is score-only");
            reset(); var local = now.ToLocalTime().AddHours(-1);
            if (TimeZoneInfo.Local.IsAmbiguousTime(local) || TimeZoneInfo.Local.IsInvalidTime(local))
                local = local.AddDays(-1);
            received = DateTime.SpecifyKind(local, DateTimeKind.Unspecified);
            arrive(); tick();
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "Local COM delivery time");

            int alertsBeforeFailure = alerts;
            reset(); arrive(); arrive();
            moveResult = to => null;
            tick();
            Tests.Check(moveCalls == 1 && saves == 1 && last()[2].StartsWith("Move unconfirmed") &&
                        session.NeedsAttention && session.Status.StartsWith("Move unconfirmed") &&
                        alerts > alertsBeforeFailure, "One ambiguous attempt after duplicate notifications");
            using (var dialog = session.CreateSettingsDialog()) ViewAndCancel(dialog);
            Tests.Check(!session.NeedsAttention, "Acknowledging an uncertain move clears the alert");
            value = null;
            arrive(); tick();
            Tests.Check(moveCalls == 1 && last()[2].Contains("prior move unconfirmed"),
                        "Another event with missing score cannot retry an uncertain move");
            reset(); arrive(); moveResult = to => null; tick();
            using (var stale = session.CreateSettingsDialog())
            {
                reset(); arrive(); moveResult = to => null; tick();
                ViewAndCancel(stale);
                Tests.Check(session.NeedsAttention && session.Status.StartsWith("2 moves unconfirmed"),
                            "An older dialog cannot clear a new move warning");
            }
            reset(); arrive(); searchKey = new byte[] { 99 }; tick();
            using (var dialog = session.CreateSettingsDialog())
            {
                Tests.Check(session.Status.StartsWith("2 moves unconfirmed") && HasText(dialog, "Automatic filter error"),
                            "A newer error cannot replace the unconfirmed move count");
                ViewAndCancel(dialog);
                Tests.Check(!session.NeedsAttention, "Both displayed notices acknowledged");
            }
            reset(); arrive(); tick();
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "Other messages remain eligible");

            reset(); arrive(); searchKey = new byte[] { 97 }; tick();
            Tests.Check(saves == 0 && moveCalls == 0 && last()[2].Contains("message changed"),
                        "Arrival identity pinned before first tick");
            reset(); saved = false; arrive(); tick();
            Tests.Check(saves == 0 && moveCalls == 0, "Leave an unsaved edit alone");
            reset(); arrive(); saved = false; tick();
            Tests.Check(saves == 0 && moveCalls == 0, "Leave edits made during the delay alone");
            reset(); brokenAttachment = true; arrive(); tick(); brokenAttachment = false;
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "Attachment name failure omits one clue only");
            reset(); arrive(); parent = folders["Post"]; tick();
            Tests.Check(last()[2].Contains("folder changed") && last()[8] == "Post" && saves == 0,
                        "Observe a non-mail folder without selecting it as a destination");
            reset(); arrive(); entryId = entryId.ToUpperInvariant(); tick();
            Tests.Check(moveCalls == 1, "Case-only EntryID variation");
            reset(); arrive(); entryId = "old"; tick();
            Tests.Check(last()[4] == "generator@example.org" && last()[5].Contains("Private") &&
                        last()[10] == Convert.ToBase64String(searchKey), "Failed reopen retains arrival metadata");
            reset(); searchKey = null; arrive(); tick();
            Tests.Check(moveCalls == 0 && last()[2].StartsWith("Processing failed"), "Missing message key");
            reset(); entryId = ""; arrive(); tick();
            Tests.Check(saves == 0 && last()[2].Contains("no entry ID") && last()[4].Length > 0, "Missing entry ID");

            reset(); arrive(); session.SaveSettings(options.Copy()); tick();
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "Saving unchanged settings preserves queued mail");
            reset(); arrive();
            var other = options.Copy();
            other.Watch = Tests.Folder("Elsewhere");
            session.SaveSettings(other); tick();
            Tests.Check(moveCalls == 0 && last()[2].Contains("monitoring stopped") && last()[4].Length > 0,
                        "Changing monitor drops and identifies obsolete work");
            session.SaveSettings(options);

            reset(); body = "prize project"; arrive(); tick();
            Tests.Check(value == 50 && parent == folders["Unsure"], "Mixed new message goes to Unsure");
            move(folders["Inbox"]); tick(); tick();
            Tests.Check(value == 50 && saves == 1 && moveCalls == 1 && parent == folders["Inbox"] &&
                        session.Model.Label(Convert.ToBase64String(searchKey)) == false &&
                        last()[2].Contains("trained good"), "Recovering Unsure trains good and preserves the old score");
            reset(); parent = folders["Unsure"];
            move(folders["Inbox"]); arrive(); tick();
            Tests.Check(saves == 0 && moveCalls == 0 && session.Model.Label(Convert.ToBase64String(searchKey)) == false,
                        "Unscored Unsure recovery trains once even with a duplicate arrival");
            reset(); arrive(); parent = folders["Unsure"];
            move(folders["Inbox"]); tick();
            Tests.Check(saves == 0 && moveCalls == 0 && parent == folders["Inbox"] &&
                        session.Model.Label(Convert.ToBase64String(searchKey)) == false,
                        "Recovery supersedes previously queued automatic work");
            reset(); parent = folders["Unsure"];
            session.Model.Learn(new Example(Convert.ToBase64String(searchKey), true, new[] { "old" }));
            int examples = session.Model.Spam + session.Model.Good;
            move(folders["Inbox"]); tick();
            Tests.Check(session.Model.Label(Convert.ToBase64String(searchKey)) == false &&
                        session.Model.Spam + session.Model.Good == examples, "Unsure to Inbox corrects a spam label");
            reset(); parent = folders["Unsure"];
            bool cancel = false;
            events.Before["Unsure"](mail, folders["Inbox"], ref cancel);
            int oldOpens = opens;
            session.Drain(); session.Drain();
            Tests.Check(opens == oldOpens + 1, "Unconfirmed move uses retry backoff");
            move(folders["Elsewhere"]); tick();
            Tests.Check(session.Model.Label(Convert.ToBase64String(searchKey)) == null, "Unrelated move supersedes stale recovery");
            reset();
            var onlyUnsure = new Settings { Watch = Tests.Folder("Inbox"), Unsure = Tests.Folder("Unsure") };
            session.SaveSettings(onlyUnsure);
            parent = folders["Unsure"]; move(folders["Inbox"]); tick();
            Tests.Check(session.Model.Label(Convert.ToBase64String(searchKey)) == false,
                        "Unsure recovery works without Spam configured or automatic processing");
            session.SaveSettings(options);
            reset(); arrive();
            Tests.Check(last()[2] == "Arrival queued" && last()[4] != "", "Arrival evidence flushed before processing");
            session.BeginQuit(); tick();
            Tests.Check(saves == 0 && moveCalls == 0, "No new mailbox work during fast shutdown");
        }
        // A new Outlook process has new event sources after fast shutdown.
        RepairTests(app, reviewRoot, reviewProfile, new Events(), options);

        events = new Events();
        string warmup = Path.Combine(root, "warmup");
        using (var session = new MailSession(app, warmup, events, clock))
        {
            session.Prompt = (text, buttons) => System.Windows.Forms.DialogResult.OK;
            session.SaveSettings(options);
            foreach (var example in FilingExamples(49)) session.Model.Learn(example);
            string directory = Directory.GetDirectories(Path.Combine(warmup, AddIn.ProgramId)).Single();
            var audit = new ActivityLog(directory);
            Func<string> last = () => audit.Read(audit.Months()[0])[0][2];
            int sequence = 0;
            Action<string> arrive = message =>
            {
                entryId = "warmup-" + (++sequence);
                searchKey = BitConverter.GetBytes(sequence);
                body = message;
                parent = folders["Inbox"];
                value = null; saves = moveCalls = 0;
                unread = true; received = now; afterSave = null;
                events.Added["Inbox"](mail);
            };
            Action tick = () => { now = now.AddSeconds(2); session.Drain(); };
            var spam50 = new Example("last", true, new[] { "prize", "cash", "lottery" });
            var good50 = new Example("last", false, new[] { "project", "meeting", "report" });
            session.Model.Learn(spam50);
            session.Model.Learn(spam50);
            arrive("prize cash lottery"); tick();
            Tests.Check(!session.Model.CanFile && value > 90 && saves == 1 && moveCalls == 0 &&
                        last().Contains("50 active"), "49 good and 50 spam score in place even after repeat training");
            session.Run("SbFilter", explorer);
            Tests.Check(saves == 2 && moveCalls == 0 && last().Contains("50 active"),
                        "Filter Now applies the same minimum before choosing a destination");
            session.Model.Learn(good50);
            arrive("prize project"); tick();
            Tests.Check(!session.Model.CanFile && value >= 20 && value < 90 && moveCalls == 0 &&
                        last().Contains("50 active"), "50 good and 49 spam hold an Unsure move");
            arrive("prize cash lottery");
            var final = new Example("final", true, spam50.Words);
            session.Model.Learn(final);
            tick();
            Tests.Check(session.Model.CanFile && moveCalls == 0 && value > 90 && last().Contains("50 active"),
                        "Crossing the threshold cannot move an earlier queued arrival");
            arrive("prize cash lottery"); tick();
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "First eligible new arrival at 50 of each");
            arrive("prize project"); tick();
            Tests.Check(moveCalls == 1 && parent == folders["Unsure"], "Unsure also starts at exactly 50 of each");
            arrive("prize cash lottery");
            afterSave = () => session.Model.Learn(new Example("final", false, good50.Words));
            tick(); afterSave = null;
            Tests.Check(!session.Model.CanFile && value > 90 && moveCalls == 0 && last().Contains("50 active"),
                        "Reclassification below 50 during a score save blocks the move");
            session.Model.Learn(final);
            arrive("prize cash lottery");
            var reduced = options.Copy();
            reduced.SpamLimit = 49;
            session.SaveSettings(reduced);
            tick();
            Tests.Check(session.Model.LabelOnly == 1 && !session.Model.CanFile && moveCalls == 0 && saves == 1,
                        "Archived labels cannot qualify queued or future messages for filing");
            session.Run("SbSpam", explorer);
            Tests.Check(moveCalls == 1 && parent == folders["Spam"], "Mark as Spam is available during warmup");
            session.Run("SbRecover", explorer);
            Tests.Check(moveCalls == 2 && parent == folders["Inbox"], "Recover is available during warmup");
        }

        string headerRoot = Path.Combine(root, "headers");
        const string common = "From: Author <post@example.org>\r\nTo: Customer <user@example.net>\r\n" +
            "Received: from mail.example.net ([192.0.2.3]) by mx.example.com\r\n";
        const string ad = common + "Reply-To: offer@ads.example\r\nX-Mailer: Bulk Client\r\nMessage-ID: <1@ad.example>";
        const string ham = common + "Reply-To: help@work.example\r\nX-Mailer: Work Mail\r\nMessage-ID: <2@work.example>";
        using (var session = new MailSession(app, headerRoot, events, clock))
        {
            session.Prompt = (text, buttons) => System.Windows.Forms.DialogResult.OK;
            var headerOptions = options.Copy();
            headerOptions.MineReceived = true;
            session.SaveSettings(headerOptions);
            entryId = "train-ad"; searchKey = new byte[] { 99, 1 };
            body = "same body"; headers = ad; parent = folders["Inbox"];
            session.Run("SbSpamOnly", explorer);
            entryId = "train-ham"; searchKey = new byte[] { 99, 2 };
            headers = ham; onlyAnsi = true; parent = folders["Unsure"];
            move(folders["Inbox"]); session.Drain();
            Tests.Check(session.Model.Snapshot().Count(e => e.Words.Contains("received:192.0.2")) == 2 &&
                        session.Model.Snapshot().Single(e => e.Spam).Words.Contains("message-id:@ad.example") &&
                        session.Model.Snapshot().Single(e => !e.Spam).Words.Contains("message-id:@work.example"),
                        "Ribbon and drag training both read headers with Unicode and ANSI providers");
            for (byte i = 2; i <= 20; i++)
            {
                entryId = "train-ad-" + i; searchKey = new byte[] { 100, i };
                headers = ad; onlyAnsi = false;
                session.Run("SbSpamOnly", explorer);
                if (i == 20)
                {
                    var preview = session.Model.Evaluate(Mail.Tokens(mail, true));
                    Tests.Check(preview.Clues.Length == 0 && preview.Probability == 0.5,
                                "At 19 good and 20 spam, headers are learned but not used to score");
                }
                entryId = "train-ham-" + i; searchKey = new byte[] { 101, i };
                headers = ham; onlyAnsi = true; parent = folders["Unsure"];
                move(folders["Inbox"]); session.Drain();
            }
        }
        using (var session = new MailSession(app, headerRoot, events, clock))
        {
            session.Prompt = (text, buttons) => System.Windows.Forms.DialogResult.OK;
            entryId = "test-ad"; searchKey = new byte[] { 99, 3 };
            headers = ad; value = null; moveCalls = 0;
            events.Added["Inbox"](mail);
            now = now.AddSeconds(2); session.Drain();
            Tests.Check(value > 90 && moveCalls == 0, "Only header differences identify spam on arrival after reload");
            headers = ham;
            session.Run("SbFilter", explorer);
            Tests.Check(value < 10 && moveCalls == 0, "The same body scores as good with the learned good headers");
            noHeaders = true;
            session.Run("SbFilter", explorer);
            Tests.Check(value == 50 && !session.NeedsAttention, "Unavailable Internet headers leave the shared text neutral");
            onlyAnsi = noHeaders = false; headers = null;
        }

        string limitRoot = Path.Combine(root, "limited");
        var limits = options.Copy();
        limits.GoodLimit = 2;
        limits.SpamLimit = 1;
        string oldGood = Convert.ToBase64String(new byte[] { 88, 1 });
        using (var session = new MailSession(app, limitRoot, events, clock))
        {
            session.Prompt = (text, buttons) => System.Windows.Forms.DialogResult.OK;
            session.SaveSettings(limits);
            searchKey = new byte[] { 88, 0 };
            entryId = "spam-example";
            parent = folders["Inbox"];
            body = "prize cash lottery";
            session.Run("SbSpamOnly", explorer);
            for (byte i = 1; i <= 2; ++i)
            {
                entryId = "good-" + i;
                searchKey = new byte[] { 88, i };
                body = "meeting report project";
                parent = folders["Unsure"];
                move(folders["Inbox"]);
                session.Drain();
            }
            Tests.Check(session.Model.Good == 2 && session.Model.Spam == 1, "Training by move and by command shares the model");
            var smaller = limits.Copy();
            smaller.GoodLimit = 1;
            session.SaveSettings(smaller);
            Tests.Check(session.Model.Label(oldGood) == false && !session.Model.IsActive(oldGood) &&
                        session.Model.Good == 1 && session.Model.Spam == 1, "Saving smaller limits takes effect immediately");
            session.Drain();
            session.Drain();
            Tests.Check(!session.NeedsAttention && Directory.GetFiles(limitRoot, "training.sb.lastgood",
                        SearchOption.AllDirectories).Length == 1, "Session timer completes protected compaction");
        }
        using (var session = new MailSession(app, limitRoot, events, clock))
        {
            session.Prompt = (text, buttons) => System.Windows.Forms.DialogResult.OK;
            Tests.Check(session.Model.GoodLimit == 1 && session.Model.SpamLimit == 1 && session.Model.LabelOnly == 1,
                        "Profile reload keeps saved limits and archived labels");
            entryId = "old-good";
            searchKey = Convert.FromBase64String(oldGood);
            parent = folders["Inbox"];
            body = "prize cash lottery";
            received = now; unread = true; value = null; saves = moveCalls = 0;
            events.Added["Inbox"](mail);
            now = now.AddSeconds(2);
            session.Drain();
            Tests.Check(saves == 0 && moveCalls == 0 && !session.Model.IsActive(oldGood),
                        "A recent unread label-only message is protected against automatic refiling");
            session.Run("SbFilter", explorer);
            Tests.Check(value > 90 && moveCalls == 0 && parent == folders["Inbox"] && !session.Model.IsActive(oldGood),
                        "Filter Now can score an archived label without moving or retraining it");
            parent = folders["Unsure"];
            move(folders["Inbox"]); session.Drain();
            Tests.Check(session.Model.Label(oldGood) == false && session.Model.IsActive(oldGood) &&
                        session.Model.Good == 1 && session.Model.LabelOnly == 1,
                        "Unsure to Inbox reactivates an expired good label");
        }
        foreach (bool drag in new[] { true, false })
        using (var session = new MailSession(app, limitRoot, events, clock))
        {
            if (!drag)
            {
                Tests.Check(session.Status.Contains("Training is incomplete"), "Restart checks the failed drag write");
                session.RecoverTraining();
            }
            var trainingField = typeof(MailSession).GetField("training",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            RetentionTests.BreakWrite((TrainingStore)trainingField.GetValue(session), true);
            entryId = "rollback";
            searchKey = new byte[] { 88, 9 };
            parent = folders["Inbox"];
            received = now; unread = true; value = null; saves = moveCalls = 0;
            events.Added["Inbox"](mail);
            now = now.AddSeconds(2);
            if (drag)
            {
                parent = folders["Unsure"];
                move(folders["Inbox"]);
                session.Drain();
            }
            else Tests.Fails<IOException>(() => session.Run("SbSpam", explorer));
            using (var dialog = session.CreateSettingsDialog())
            {
                Tests.Check(HasText(dialog, "Restart Outlook") &&
                            !dialog.Controls.OfType<System.Windows.Forms.Button>().Single(b => b.Text == "Save").Enabled,
                            "Settings explains the failed rollback and cannot overwrite training");
                ViewAndCancel(dialog);
            }
            Tests.Check(session.NeedsAttention && session.Status.Contains("Restart Outlook"),
                        "A failed rollback stays paused after viewing Settings");
            Tests.Fails<InvalidOperationException>(() => session.SaveSettings(limits));
            Tests.Fails<InvalidOperationException>(() => session.Run("SbSpamOnly", explorer));
            events.Added["Inbox"](mail);
            now = now.AddSeconds(2);
            session.Drain();
            Tests.Check(saves == 0 && moveCalls == 0 && parent == folders["Inbox"],
                        "No automatic or command filing after an uncertain training write");
        }
        ColumnTests();
        BulkMoves(root, folders);
    }

    private static bool HasText(SettingsDialog dialog, string text)
    {
        return dialog.Controls.OfType<System.Windows.Forms.Label>().Any(label => label.Text.Contains(text));
    }

    // Exercise the real dialog's Shown handler without displaying any windows.
    private static void ViewAndCancel(SettingsDialog dialog)
    {
        typeof(System.Windows.Forms.Form).GetMethod("OnShown",
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
            .Invoke(dialog, new object[] { EventArgs.Empty });
        dialog.DialogResult = System.Windows.Forms.DialogResult.Cancel;
    }

    private static void RepairTests(Outlook.Application app, string root, string profile, Events events, Settings options)
    {
        string path = Path.Combine(profile, "settings.xml");
        var invalid = options.Copy();
        invalid.Spam = Tests.Folder("Spam");
        invalid.Spam.StoreId = "foreign";
        using (var file = File.Create(path))
            new System.Runtime.Serialization.DataContractSerializer(typeof(Settings)).WriteObject(file, invalid);
        byte[] before = File.ReadAllBytes(path);
        using (var session = new MailSession(app, root, events))
        {
            Tests.Check(session.NeedsAttention && session.Status.Contains("Invalid settings") &&
                        events.Added.Count == 0 && events.Before.Count == 0 &&
                        before.SequenceEqual(File.ReadAllBytes(path)), "Invalid configuration starts in repair mode");
            session.SaveSettings(options);
            Tests.Check(events.Added.Count == 2 && !session.NeedsAttention, "Repair reattaches monitoring");
        }
        Tests.Check(before.SequenceEqual(File.ReadAllBytes(Directory.GetFiles(profile, "settings.xml.*.bak").Single())),
                    "Backing up invalid settings preserves every byte");
        File.WriteAllText(path, "<broken");
        using (var session = new MailSession(app, root, events))
        {
            Tests.Check(session.NeedsAttention && events.Added.Count == 0, "Broken XML opens for repair");
            session.SaveSettings(options);
        }
        invalid.Spam = Tests.Folder("bad-arg");
        invalid.Save(path);
        using (var session = new MailSession(app, root, events))
            Tests.Check(session.NeedsAttention && session.Status.Contains("Invalid settings") &&
                        events.Added.Count == 0, "Invalid argument during comparison enters repair as well");
        invalid.Spam = Tests.Folder("bad-id");
        invalid.Save(path);
        before = File.ReadAllBytes(path);
        using (var session = new MailSession(app, root, events))
        {
            using (var dialog = session.CreateSettingsDialog()) ViewAndCancel(dialog);
            Tests.Check(session.NeedsAttention && session.Status.Contains("Invalid settings") &&
                        session.Status.Contains("Open the store and restart") &&
                        events.Added.Count + events.Before.Count == 0, "COM comparison error opens paused repair mode");
            Tests.Fails<COMException>(() => session.SaveSettings(invalid));
            Tests.Check(before.SequenceEqual(File.ReadAllBytes(path)), "Runtime folder checks still fail closed");
            session.SaveSettings(options);
            Tests.Check(!session.NeedsAttention && events.Added.Count == 2 &&
                        Directory.GetFiles(profile, "settings.xml.*.bak").Any(p => before.SequenceEqual(File.ReadAllBytes(p))),
                        "Saving corrected folders preserves the unreadable IDs");
        }
        string database = Path.Combine(profile, "training.sb");
        byte[] valid = File.ReadAllBytes(database);
        Tests.Check(valid.Length > 0, "Confirmed manual training reached disk");
        using (var tail = File.Open(database, FileMode.Append, FileAccess.Write)) tail.WriteByte(77);
        byte[] interrupted = File.ReadAllBytes(database);
        using (var session = new MailSession(app, root, events))
        {
            using (var reader = new BinaryReader(File.Open(database, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)))
                Tests.Check(session.NeedsAttention && session.Status.Contains("Training is incomplete") &&
                            events.Added.Count == 0 && reader.ReadBytes(interrupted.Length + 1).SequenceEqual(interrupted),
                            "Partial length pauses and preserves training until confirmed");
            using (File.Open(database, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                Tests.Fails<IOException>(session.RecoverTraining);
            using (var dialog = session.CreateSettingsDialog()) ViewAndCancel(dialog);
            Tests.Check(session.NeedsAttention && events.Added.Count == 0, "A locked recovery stays paused and retryable");
            session.RecoverTraining();
            Tests.Check(!session.NeedsAttention && events.Added.Count == 2, "Recovery resumes monitoring");
        }
        Tests.Check(valid.SequenceEqual(File.ReadAllBytes(database)) &&
                    interrupted.SequenceEqual(File.ReadAllBytes(Directory.GetFiles(profile, "training.sb.*.bak").Single())),
                    "Recovery installs verified prefix and backs up full damaged file");

        foreach (var suffix in new[] { new byte[] { 0, 0, 0, 0, 2 }, new byte[] { 4, 0, 0, 0, 1, 2, 3, 4 } })
        {
            var corrupt = valid.Concat(suffix).ToArray();
            File.WriteAllBytes(database, corrupt);
            using (var session = new MailSession(app, root, events))
            using (var dialog = session.CreateSettingsDialog())
            {
                ViewAndCancel(dialog);
                var buttons = dialog.Controls.OfType<System.Windows.Forms.Button>();
                Tests.Check(session.NeedsAttention && session.Model == null && session.Status.Contains("training.sb") &&
                            events.Added.Count + events.Before.Count == 0 && !buttons.Single(b => b.Text == "Save").Enabled &&
                            !buttons.Any(b => b.Text.StartsWith("Recover training")) && buttons.Any(b => b.Text == "Activity log..."),
                            "Unrecoverable records leave Settings and activity available with all processing paused");
                Tests.Fails<InvalidOperationException>(() => session.Run("SbFilter", null));
                Tests.Fails<InvalidOperationException>(() => session.SaveSettings(options));
                Tests.Fails<InvalidOperationException>(session.RecoverTraining);
                Tests.Fails<InvalidOperationException>(session.RetryTraining);
            }
            Tests.Check(corrupt.SequenceEqual(File.ReadAllBytes(database)) &&
                        valid.SequenceEqual(File.ReadAllBytes(database + ".lastgood")), "Hard failure preserves both files");
        }
        File.Copy(database + ".lastgood", database, true);
        using (var locked = File.Open(database, FileMode.Open, FileAccess.Read, FileShare.Read))
        using (var session = new MailSession(app, root, events))
        {
            Tests.Check(session.NeedsAttention && session.Status.Contains("Cannot access training.sb") &&
                        events.Added.Count == 0, "Temporary training access error starts with Settings available");
            using (var dialog = session.CreateSettingsDialog())
                Tests.Check(dialog.Controls.OfType<System.Windows.Forms.Button>().Any(b => b.Text == "Retry access" && b.Enabled),
                            "The paused dialog offers an in-session retry");
            session.RetryTraining();
            Tests.Check(session.NeedsAttention && session.Model == null && events.Added.Count == 0,
                        "Still locked after retry leaves monitoring paused");
            locked.Dispose();
            string held = database + ".held";
            File.Move(database, held);
            session.RetryTraining();
            Tests.Check(!File.Exists(database) && session.NeedsAttention && events.Added.Count == 0,
                        "Retry never replaces a temporarily missing database with a new file");
            File.Move(held, database);
            using (var dialog = session.CreateSettingsDialog())
            {
                var button = dialog.Controls.OfType<System.Windows.Forms.Button>().Single(b => b.Text == "Retry access");
                typeof(System.Windows.Forms.Button).GetMethod("OnClick",
                    System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
                    .Invoke(button, new object[] { EventArgs.Empty });
                Tests.Check(dialog.DialogResult == System.Windows.Forms.DialogResult.Retry,
                            "Retry access requests a fresh Settings dialog");
            }
            Tests.Check(!session.NeedsAttention && session.Model.Good > 0 && events.Added.Count == 2 && events.Before.Count == 3,
                        "Releasing the lock resumes training and monitoring in the same session");
            Tests.Fails<InvalidOperationException>(session.RetryTraining);
        }
        Tests.Check(valid.SequenceEqual(File.ReadAllBytes(database)), "Access retry preserves every training record");
        using (var session = new MailSession(app, root, events))
            Tests.Check(!session.NeedsAttention && events.Added.Count == 2, "Monitoring resumes after manual restore");

        // Block first-run creation without changing permissions or locking a real profile.
        string firstRoot = Path.Combine(root, "first-run");
        string firstFile = Path.Combine(firstRoot, AddIn.ProgramId, Path.GetFileName(profile), "training.sb");
        Directory.CreateDirectory(firstFile);
        using (var session = new MailSession(app, firstRoot, events))
        {
            Tests.Check(session.NeedsAttention && session.Status.Contains("Cannot access training.sb"),
                        "First-run file creation error is retryable");
            Directory.Delete(firstFile);
            session.RetryTraining();
            Tests.Check(File.Exists(firstFile) && !session.NeedsAttention && session.Model != null &&
                        !session.Model.Ready, "First-run retry creates a previously absent training file");
        }
    }

    private static void BulkMoves(string root, Dictionary<string, Outlook.MAPIFolder> folders)
    {
        var items = new Dictionary<string, Outlook.MailItem>();
        var audit = new ActivityLog(root);
        var moves = new MoveTraining(audit);
        var spam = Tests.Folder("Spam");
        var files = Stub<Outlook.Attachments>(c => 0);
        var space = Stub<Outlook.NameSpace>(c => items[(string)c.Args[0]]);
        Action<Exception> fail = ex => { throw new Exception("Failed training the batch", ex); };
        for (int i = 0; i < 27; i++)
        {
            string id = "bulk-" + i;
            var accessor = Stub<Outlook.PropertyAccessor>(c => System.Text.Encoding.ASCII.GetBytes(id));
            var msg = Stub<Outlook.MailItem>(c => {
                switch (c.MethodName)
                {
                    case "get_EntryID": return id;
                    case "get_Parent": return folders["Spam"];
                    case "get_PropertyAccessor": return accessor;
                    case "get_MessageClass": return "IPM.Note";
                    case "get_Sent": return true;
                    case "get_Saved": return true;
                    case "get_Permission": return Outlook.OlPermission.olUnrestricted;
                    case "get_DownloadState": return Outlook.OlDownloadState.olFullItem;
                    case "get_Body": return "lottery";
                    case "get_SenderName": case "get_SenderEmailAddress": case "get_Subject": return "";
                    case "get_Attachments": return files;
                    default: throw new Exception(c.MethodName);
                }
            });
            items.Add(id, msg);
            moves.Expect(msg, Tests.Folder("Inbox"), spam, true);
        }
        Tests.Check(audit.Months().SelectMany(audit.Read).Count(r => r[2].StartsWith("Move observed") &&
                    r[11].StartsWith("bulk-")) == 27, "Each bulk observation is readable before the first timer tick");
        using (var store = new TrainingStore(Path.Combine(root, "bulk.sb")))
        {
            moves.Drain(space, store, 12, fail);
            Tests.Check(store.Model.Spam == 12 && moves.Count == 15, "Bounded drag work per timer tick");
            moves.Drain(space, store, 12, fail);
            moves.Drain(space, store, 12, fail);
            Tests.Check(store.Model.Spam == 27 && moves.Count == 0, "Bulk drop trains each message once");
        }
        using (var store = new TrainingStore(Path.Combine(root, "bulk.sb")))
            Tests.Check(store.Model.Evaluate(new[] { "lottery" }).Clues.Single().Spam == 27,
                        "Bulk labels and token counts survive restart");
    }

    private static void ColumnTests()
    {
        int format = (int)Outlook.OlFormatNumber.olFormatNumber2Decimal;
        int writes = 0, applies = 0;
        bool present = true;
        var column = Stub<Outlook.ColumnFormat>(c => {
            switch (c.MethodName)
            {
                case "get_FieldType": return Outlook.OlUserPropertyType.olNumber;
                case "get_FieldFormat": return format;
                case "set_FieldFormat": format = (int)c.Args[0]; return null;
                default: throw new Exception(c.MethodName);
            }
        });
        var field = Stub<Outlook.ViewField>(c => column);
        var fields = Stub<Outlook.ViewFields>(c => {
            Tests.Check((string)c.Args[0] == "SpamBayes Score", "Touches only the spam score column");
            return present ? field : null;
        });
        var view = Stub<Outlook.TableView>(c => {
            switch (c.MethodName)
            {
                case "get_ViewFields": return fields;
                case "Save": writes++; return null;
                case "Apply": applies++; return null;
                default: throw new Exception(c.MethodName);
            }
        });
        Mail.FormatScoreColumn(view, true);
        Tests.Check(format == (int)Outlook.OlFormatNumber.olFormatNumberTruncated &&
                    writes == 1 && applies == 1, "Existing visible column upgraded in place");
        Mail.FormatScoreColumn(view, true);
        Tests.Check(writes == 1 && applies == 1, "No-op on integer display");
        format = (int)Outlook.OlFormatNumber.olFormatNumberAllDigits;
        Mail.FormatScoreColumn(view, false);
        Tests.Check(writes == 2 && applies == 1, "Inactive view saved without switching folders");
        present = false;
        Mail.FormatScoreColumn(view, true);
        Tests.Check(writes == 2 && applies == 1, "Hidden column stays hidden");
    }
}
