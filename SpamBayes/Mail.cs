using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SpamBayes
{
    internal static class Mail
    {
        private const string SearchKey = "http://schemas.microsoft.com/mapi/proptag/0x300B0102";
        private static readonly string[] TransportHeaders = {
            "http://schemas.microsoft.com/mapi/proptag/0x007D001F",
            "http://schemas.microsoft.com/mapi/proptag/0x007D001E"
        };
        private const string ScoreField = "SpamBayes Score";
        private const Outlook.OlFormatNumber ScoreFormat = Outlook.OlFormatNumber.olFormatNumberTruncated;

        // Release only references acquired locally. Callback arguments and the
        // host Application belong to Outlook. Never final-release shared RCWs.
        public static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
        }

        public static FolderRef Describe(Outlook.MAPIFolder folder)
        {
            if (folder.DefaultItemType != Outlook.OlItemType.olMailItem)
                throw new InvalidOperationException("Select a mail folder.");
            return Observe(folder);
        }

        public static FolderRef Observe(Outlook.MAPIFolder folder)
        {
            return new FolderRef { Id = folder.EntryID, StoreId = folder.StoreID, Path = folder.FolderPath };
        }

        public static FolderRef Parent(Outlook.MailItem mail)
        {
            var folder = (Outlook.MAPIFolder)(object)mail.Parent;
            try { return Observe(folder); }
            finally { Release(folder); }
        }

        public static bool CanProcess(Outlook.MailItem mail)
        {
            return mail != null && mail.MessageClass == "IPM.Note" && mail.Sent && mail.Saved &&
                mail.DownloadState == Outlook.OlDownloadState.olFullItem &&
                mail.Permission == Outlook.OlPermission.olUnrestricted;
        }

        // ItemAdd also fires for mail restored from another folder. Uncertain
        // delivery metadata must never justify moving an item automatically.
        public static string AutomaticMoveHold(Outlook.MailItem mail, DateTime utcNow)
        {
            try
            {
                if (!mail.UnRead) return "already read";
                DateTime received = mail.ReceivedTime;
                if (received.Kind != DateTimeKind.Utc &&
                    (TimeZoneInfo.Local.IsInvalidTime(received) || TimeZoneInfo.Local.IsAmbiguousTime(received)))
                    return "uncertain received time";
                // Only exclude old deliveries. The server's clock can be ahead
                // of this PC. Interpret a zone-less COM date as local time.
                TimeSpan age = utcNow - received.ToUniversalTime();
                if (age > TimeSpan.FromHours(72)) return "older than 72 hours";
                return null;
            }
            catch (Exception ex)
            {
                return "cannot confirm unread status or received time (0x" + ex.HResult.ToString("X8") + ")";
            }
        }

        public static string Key(Outlook.MailItem mail)
        {
            // Unlike EntryID, PR_SEARCH_KEY follows ordinary copies and moves.
            var properties = mail.PropertyAccessor;
            try
            {
                byte[] key = (byte[])(object)properties.GetProperty(SearchKey);
                if (key == null || key.Length == 0) throw new InvalidOperationException("Message has no search key.");
                return Convert.ToBase64String(key);
            }
            finally { Release(properties); }
        }

        // Providers differ on the string type and some messages have no
        // PR_TRANSPORT_MESSAGE_HEADERS at all. Never synthesize missing fields
        // from an unavailable header block.
        private static string Headers(Outlook.MailItem mail)
        {
            Outlook.PropertyAccessor properties = null;
            try
            {
                properties = mail.PropertyAccessor;
                foreach (string tag in TransportHeaders)
                {
                    try
                    {
                        string value = (object)properties.GetProperty(tag) as string;
                        if (!string.IsNullOrWhiteSpace(value)) return value;
                    }
                    catch (COMException) { }
                    catch (ArgumentException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
            catch (COMException) { }
            catch (UnauthorizedAccessException) { }
            finally { Release(properties); }
            return null;
        }

        public static string[] Tokens(Outlook.MailItem mail, bool mineReceived)
        {
            var names = new List<string>();
            var files = mail.Attachments;
            try
            {
                int count = Math.Min(32, files.Count);
                for (int index = 1; index <= count; index++)
                {
                    Outlook.Attachment file = null;
                    try { file = files[index]; names.Add(file.FileName ?? ""); }
                    catch (COMException) { /* An embedded attachment may have no accessible filename. */ }
                    finally { Release(file); }
                }
            }
            finally { Release(files); }
            return Tokenizer.Extract(mail.Subject, mail.Body, mail.SenderEmailAddress, mail.SenderName,
                                     names, Headers(mail), mineReceived);
        }

        // Moving a scored message does not define its field in the destination's
        // column picker. Register the definition without opening any messages.
        public static bool EnsureScoreField(Outlook.MAPIFolder folder)
        {
            var definitions = folder.UserDefinedProperties;
            Outlook.UserDefinedProperty definition = null;
            try
            {
                definition = definitions.Find(ScoreField) ??
                    definitions.Add(ScoreField, Outlook.OlUserPropertyType.olNumber, ScoreFormat);
                // Never replace a conflicting field or delete a user's saved scores.
                return definition.Type == Outlook.OlUserPropertyType.olNumber;
            }
            finally { Release(definition); Release(definitions); }
        }

        // Folder field definitions have a read-only display format. Existing
        // columns can be upgraded in place on a table view without rewriting mail.
        public static void FormatScoreColumn(Outlook.TableView view, bool apply)
        {
            if (view == null) return;
            var fields = view.ViewFields;
            Outlook.ViewField field = null;
            Outlook.ColumnFormat format = null;
            try
            {
                field = fields[ScoreField];
                if (field == null) return;
                format = field.ColumnFormat;
                if (format.FieldType != Outlook.OlUserPropertyType.olNumber ||
                    format.FieldFormat == (int)ScoreFormat) return;
                format.FieldFormat = (int)ScoreFormat;
                view.Save();
                if (apply) view.Apply();
            }
            finally { Release(format); Release(field); Release(fields); }
        }

        public static bool HasScore(Outlook.MailItem mail)
        {
            var fields = mail.UserProperties;
            Outlook.UserProperty field = null;
            try
            {
                field = fields.Find(ScoreField, true);
                if (field == null) return false;
                object value = field.Value;
                if (field.Type != Outlook.OlUserPropertyType.olNumber || value == null)
                    throw new InvalidOperationException("Cannot verify the previous SpamBayes score.");
                double score = Convert.ToDouble(value, System.Globalization.CultureInfo.InvariantCulture);
                if (!(score >= 0 && score <= 100)) throw new InvalidOperationException("Invalid saved score.");
                return true;
            }
            finally { Release(field); Release(fields); }
        }

        public static void SetScore(Outlook.MailItem mail, double probability)
        {
            if (!mail.Saved) throw new InvalidOperationException("This message has unsaved changes.");
            var fields = mail.UserProperties;
            Outlook.UserProperty field = null;
            try
            {
                field = fields.Find(ScoreField, true) ??
                    fields.Add(ScoreField, Outlook.OlUserPropertyType.olNumber, true, ScoreFormat);
                if (field.Type != Outlook.OlUserPropertyType.olNumber)
                    throw new InvalidOperationException("SpamBayes Score must be a numeric field.");
                field.Value = Math.Round(100 * probability, MidpointRounding.AwayFromZero);
                mail.Save();
            }
            finally { Release(field); Release(fields); }
        }
    }
}
