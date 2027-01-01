using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using PstFind;
using SpamBayes;

namespace RefreshTraining
{
    // Never train by folder, subject or sender. Only the exact binary search
    // key saved by the add-in can associate a message with an existing label.
    internal sealed class HeaderRefresh
    {
        private sealed class Match
        {
            public bool Spam;
            public bool Found, Conflict;
            public string[] Clues;
        }

        private readonly Dictionary<string, Match> wanted = new Dictionary<string, Match>(StringComparer.Ordinal);
        private readonly bool mineReceived;
        private readonly Classifier model;

        public HeaderRefresh(Classifier model, bool mineReceived)
        {
            this.model = model;
            this.mineReceived = mineReceived;
            foreach (Example example in model.Snapshot())
            {
                if (example.Words == null || example.HasHeaders) continue;
                wanted.Add(example.Key, new Match { Spam = example.Spam });
            }
        }

        public int Pending { get { return wanted.Count; } }

        public sealed class Summary
        {
            public int Active, Existing, Missing, NoHeaders, Conflicts, Matched;
        }

        public Summary Coverage(bool? spam = null)
        {
            var result = new Summary {
                Active = !spam.HasValue ? model.Good + model.Spam : spam.Value ? model.Spam : model.Good
            };
            result.Existing = result.Active;
            foreach (var match in wanted.Values)
            {
                if (spam.HasValue && spam.Value != match.Spam) continue;
                result.Existing--;
                if (!match.Found) result.Missing++;
                else if (match.Conflict) result.Conflicts++;
                else if (match.Clues.Length == 0) result.NoHeaders++;
                else result.Matched++;
            }
            return result;
        }

        public void Scan(string path)
        {
            using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read,
                                              4096, FileOptions.RandomAccess))
            {
                var pst = new PstFile(file);
                bool store = false, root = false;
                long scanned = 0;
                foreach (Node node in pst.Nodes())
                {
                    if (node.Id == 0x21)
                    {
                        PstFile.Check(new Properties(pst, node).Number(0x67FF) == 0,
                                      "Password-protected PSTs are unsupported.");
                        store = true;
                    }
                    if (node.Id == 0x122) root = true;
                    if (node.Type != 4) continue;
                    if (++scanned % 10000 == 0) Console.WriteLine("  Scanned {0:N0} items...", scanned);
                    try { Inspect(new Properties(pst, node)); }
                    catch (InvalidDataException ex)
                    {
                        throw new InvalidDataException("Cannot read PST node 0x" + node.Id.ToString("X8") +
                                                       ". " + ex.Message, ex);
                    }
                }
                PstFile.Check(store && root, "Missing PST message store or root folder.");
                Console.WriteLine("  Scanned {0:N0} items.", scanned);
            }
        }

        private void Inspect(Properties item)
        {
            byte[] key = item.Binary(0x300B);
            if (key == null || key.Length == 0) return;
            Match match;
            if (!wanted.TryGetValue(Convert.ToBase64String(key), out match) || match.Conflict ||
                item.Text(0x001A) != "IPM.Note") return;
            var clues = HeaderTokenizer.Extract(item.Text(0x007D), mineReceived);
            // Copies can have the same key. Only use them if their extracted
            // features agree, regardless of folder or scan order.
            if (match.Found)
            {
                if (!match.Clues.SequenceEqual(clues)) match.Conflict = true;
                return;
            }
            match.Found = true;
            match.Clues = clues;
        }

        public IEnumerable<Example> Snapshot()
        {
            foreach (var sample in model.Snapshot())
            {
                Match match;
                if (wanted.TryGetValue(sample.Key, out match) && match.Found &&
                    !match.Conflict && match.Clues.Length != 0)
                    yield return new Example(sample.Key, sample.Spam, Tokenizer.WithHeaders(match.Clues, sample.Words));
                else yield return sample;
            }
        }
    }
}
