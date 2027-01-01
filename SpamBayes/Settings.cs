using System;
using System.IO;
using System.Runtime.Serialization;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SpamBayes
{
    [DataContract]
    internal sealed class FolderRef
    {
        [DataMember] public string StoreId;
        [DataMember] public string Id;
        [DataMember] public string Path;

        public static bool SameId(string first, string second, Outlook.NameSpace outlook)
        {
            if (string.IsNullOrEmpty(first) || string.IsNullOrEmpty(second)) return false;
            return string.Equals(first, second, StringComparison.OrdinalIgnoreCase) ||
                   (outlook != null && outlook.CompareEntryIDs(first, second));
        }

        public bool SameAs(FolderRef other, Outlook.NameSpace outlook = null)
        {
            return other != null && string.Equals(StoreId, other.StoreId, StringComparison.OrdinalIgnoreCase)
                && SameId(Id, other.Id, outlook);
        }
    }

    [DataContract]
    internal sealed class Settings
    {
        public const string ProfileRoot = "SpamBayes.Outlook2021";

        public static string ProfileId(string name)
        {
            using (var hash = System.Security.Cryptography.SHA256.Create())
                return BitConverter.ToString(hash.ComputeHash(
                    System.Text.Encoding.UTF8.GetBytes(name))).Replace("-", "").Substring(0, 24);
        }

        public const int DefaultLimit = 1000;
        [DataMember] public FolderRef Watch;
        [DataMember] public FolderRef Spam;
        [DataMember] public FolderRef Unsure;
        [DataMember] public int UnsureAt = 20;
        [DataMember] public int SpamAt = 90;
        [DataMember] public bool Automatic;
        [DataMember] public bool MineReceived;
        [DataMember] public bool MoveSpam;
        [DataMember] public bool MoveUnsure;
        [DataMember] public int GoodLimit = DefaultLimit;
        [DataMember] public int SpamLimit = DefaultLimit;

        // DataContractSerializer skips field initializers on older settings.
        [OnDeserializing]
        private void SetDefaults(StreamingContext context)
        {
            GoodLimit = SpamLimit = DefaultLimit;
        }

        public Settings Copy() { return (Settings)MemberwiseClone(); }

        // The monitored folder plays the Inbox role, even when the user has
        // selected a custom folder. No destination alone implies a label.
        public bool? MoveLabel(FolderRef source, FolderRef destination, Outlook.NameSpace outlook = null)
        {
            if (source == null || destination == null) return null;
            if (destination.SameAs(Spam, outlook) && (source.SameAs(Watch, outlook) || source.SameAs(Unsure, outlook)))
                return true;
            if (destination.SameAs(Watch, outlook) && (source.SameAs(Spam, outlook) || source.SameAs(Unsure, outlook)))
                return false;
            return null;
        }

        public void Validate() { Validate(null); }

        public void Validate(Outlook.NameSpace outlook)
        {
            if (GoodLimit < 1 || SpamLimit < 1)
                throw new InvalidDataException("Keep at least one training example of each kind.");
            if (Watch == null) throw new InvalidDataException("Choose a folder to monitor.");
            foreach (var folder in new[] { Watch, Spam, Unsure })
            {
                if (folder == null) continue;
                if (string.IsNullOrEmpty(folder.Id) || string.IsNullOrEmpty(folder.StoreId) ||
                    !string.Equals(Watch.StoreId, folder.StoreId, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("Choose mail folders in the same Outlook store.");
            }
            if (Watch.SameAs(Spam, outlook) || Watch.SameAs(Unsure, outlook) ||
                Spam != null && Spam.SameAs(Unsure, outlook))
                throw new InvalidDataException("Choose a different folder for each role.");
            if (UnsureAt < 1 || UnsureAt >= SpamAt || SpamAt > 100)
                throw new InvalidDataException("Set the unsure threshold below the spam threshold (1 to 100).");
            if (MoveSpam && Spam == null || MoveUnsure && Unsure == null)
                throw new InvalidDataException("Choose destinations for enabled moves.");
        }

        // Explicit training takes precedence over automatic routing. In particular,
        // recovering a message must not immediately send it back to the spam folder.
        public FolderRef Destination(Score score, bool ready, bool? trainedLabel)
        {
            if (!ready || trainedLabel.HasValue || score.Clues.Length == 0) return null;
            Verdict verdict = score.Classify(UnsureAt, SpamAt);
            if (verdict == Verdict.Spam && MoveSpam) return Spam;
            if (verdict == Verdict.Unsure && MoveUnsure) return Unsure;
            return null;
        }

        public static Settings Load(string path, FolderRef inbox)
        {
            if (!File.Exists(path)) return new Settings { Watch = inbox };
            using (var input = File.OpenRead(path))
            {
                var result = (Settings)new DataContractSerializer(typeof(Settings)).ReadObject(input);
                if (result == null) throw new InvalidDataException("Empty settings.");
                result.Validate();
                return result;
            }
        }

        public void Save(string path, bool preserveOriginal = false)
        {
            Validate();
            string temp = path + ".tmp";
            using (var output = File.Create(temp))
            {
                new DataContractSerializer(typeof(Settings)).WriteObject(output, this);
                output.Flush(true);
            }
            if (File.Exists(path)) File.Replace(temp, path,
                preserveOriginal ? path + "." + Guid.NewGuid().ToString("N") + ".bak" : null);
            else File.Move(temp, path);
        }
    }
}
