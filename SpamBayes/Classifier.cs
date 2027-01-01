using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace SpamBayes
{
    internal enum Verdict { Good, Unsure, Spam }

    internal sealed class Counts
    {
        public int Good;
        public int Spam;

        public void Adjust(bool spam, int delta)
        {
            if (spam) Spam += delta;
            else Good += delta;
        }
    }

    internal sealed class Clue
    {
        public string Token;
        public int Good;
        public int Spam;
        public double Probability;
    }

    internal sealed class Score
    {
        public double Probability;
        public Clue[] Clues;

        public Verdict Classify(int unsurePercent, int spamPercent)
        {
            if (Probability >= spamPercent / 100.0) return Verdict.Spam;
            return Probability >= unsurePercent / 100.0 ? Verdict.Unsure : Verdict.Good;
        }
    }

    internal sealed class Example
    {
        public readonly string Key;
        public readonly bool Spam;
        public readonly string[] Words;
        public readonly bool HasHeaders;

        // A label without tokens is distinct from an active, empty token set.
        public Example(string key, bool spam)
        {
            Key = key;
            Spam = spam;
        }

        public Example(string key, bool spam, IEnumerable<string> tokens)
            : this(key, spam)
        {
            Words = tokens.Distinct(StringComparer.Ordinal).ToArray();
            HasHeaders = Words.Any(HeaderTokenizer.IsHeaderMarker);
        }
    }

    // Independent C# implementation of the default unigram algorithm in
    // SpamBayes classifier.py (Tim Peters and contributors). See README.
    internal sealed class Classifier
    {
        private readonly Dictionary<string, Counts> words = new Dictionary<string, Counts>();
        private readonly Dictionary<string, LinkedListNode<Example>> active = new Dictionary<string, LinkedListNode<Example>>();
        private readonly Dictionary<string, bool> labels = new Dictionary<string, bool>();
        private readonly LinkedList<Example> good = new LinkedList<Example>();
        private readonly LinkedList<Example> spam = new LinkedList<Example>();
        private readonly Counts headers = new Counts();
        private readonly Counts routes = new Counts();
        private readonly Counts links = new Counts();
        public int Good { get { return good.Count; } }
        public int Spam { get { return spam.Count; } }
        public int LabelOnly { get { return labels.Count; } }
        public int GoodLimit { get; private set; }
        public int SpamLimit { get; private set; }
        public bool Ready { get { return Good > 0 && Spam > 0; } }
        public const int MinimumForFiling = 50;
        public bool CanFile { get { return Good >= MinimumForFiling && Spam >= MinimumForFiling; } }

        // A mature model may still have very few examples with headers,
        // routes or links. Gate each group independently of overall filing.
        public const int MinimumForGroup = 20;
        public static bool GroupReady(int goodCount, int spamCount)
        {
            return goodCount >= MinimumForGroup && spamCount >= MinimumForGroup;
        }

        public Classifier(int goodLimit = Settings.DefaultLimit, int spamLimit = Settings.DefaultLimit)
        {
            SetLimits(goodLimit, spamLimit);
        }

        public void SetLimits(int goodLimit, int spamLimit)
        {
            if (goodLimit < 1 || spamLimit < 1) throw new InvalidDataException("Invalid training limits.");
            GoodLimit = goodLimit;
            SpamLimit = spamLimit;
            Trim(good, goodLimit);
            Trim(spam, spamLimit);
        }

        public bool IsActive(string key) { return active.ContainsKey(key); }

        public bool? Label(string key)
        {
            LinkedListNode<Example> node;
            if (active.TryGetValue(key, out node)) return node.Value.Spam;
            bool label;
            return labels.TryGetValue(key, out label) ? (bool?)label : null;
        }

        public void Learn(Example example)
        {
            LinkedListNode<Example> old;
            if (active.TryGetValue(example.Key, out old)) Remove(old);
            if (example.Words == null)
            {
                labels[example.Key] = example.Spam;
                return;
            }
            labels.Remove(example.Key);
            var queue = example.Spam ? spam : good;
            active.Add(example.Key, queue.AddLast(example));
            Adjust(example, 1);
            Trim(queue, example.Spam ? SpamLimit : GoodLimit);
        }

        private void Remove(LinkedListNode<Example> node)
        {
            node.List.Remove(node);
            active.Remove(node.Value.Key);
            Adjust(node.Value, -1);
        }

        private void Trim(LinkedList<Example> queue, int limit)
        {
            while (queue.Count > limit)
            {
                var oldest = queue.First;
                labels[oldest.Value.Key] = oldest.Value.Spam;
                Remove(oldest);
            }
        }

        // Order within each class determines which item expires next.
        public IEnumerable<Example> Snapshot()
        {
            foreach (var pair in labels) yield return new Example(pair.Key, pair.Value);
            foreach (var example in good) yield return example;
            foreach (var example in spam) yield return example;
        }

        private void Adjust(Example example, int delta)
        {
            bool hasRoutes = false, hasLinks = false;
            foreach (string token in example.Words)
            {
                var population = Population(token);
                // A short literal body word like "cc:none" in an old
                // example is not evidence about a transport header.
                if ((population == headers || population == routes) && !example.HasHeaders) continue;
                if (population == routes) hasRoutes = true;
                if (population == links) hasLinks = true;
                Counts c;
                if (!words.TryGetValue(token, out c))
                    words.Add(token, c = new Counts());
                c.Adjust(example.Spam, delta);
                if (c.Good == 0 && c.Spam == 0) words.Remove(token);
            }
            // Count messages once, even if they have many clues of one kind.
            // Corrections, eviction and replay all go through this same path.
            if (example.HasHeaders) headers.Adjust(example.Spam, delta);
            if (hasRoutes) routes.Adjust(example.Spam, delta);
            if (hasLinks) links.Adjust(example.Spam, delta);
        }

        // null means that all active examples are comparable. In particular
        // the old Outlook sender and subject tokens predate header extraction.
        private Counts Population(string token)
        {
            int colon = token.IndexOf(':');
            if (colon < 0) return null;
            switch (token.Substring(0, colon))
            {
                case "proto": case "url": return links;
                case "received": return routes;
                case "from":
                    if (token.StartsWith("from:name:", StringComparison.Ordinal) ||
                        (token.StartsWith("from:addr:", StringComparison.Ordinal) && token != "from:addr:none"))
                        return null;
                    return headers;
                case "sender": case "reply-to": case "to": case "cc":
                case "header": case "x-mailer": case "message-id": case "subjectcharset":
                case "content-type": case "content-type/type": case "charset":
                case "content-disposition": case "filename":
                    return headers;
                default: return null;
            }
        }

        private IEnumerable<Clue> Candidates(IEnumerable<string> tokens)
        {
            foreach (string token in tokens.Distinct(StringComparer.Ordinal))
            {
                Counts c;
                if (!words.TryGetValue(token, out c)) continue;
                var population = Population(token);
                if (population != null && !GroupReady(population.Good, population.Spam)) continue;
                double s = (double)c.Spam / (population == null ? Math.Max(1, Spam) : population.Spam);
                double h = (double)c.Good / (population == null ? Math.Max(1, Good) : population.Good);
                double n = (double)c.Spam + c.Good;
                double p = (0.45 * 0.5 + n * (s / (s + h))) / (0.45 + n);
                if (Math.Abs(p - 0.5) >= 0.1)
                    yield return new Clue { Token = token, Good = c.Good, Spam = c.Spam, Probability = p };
            }
        }

        public Score Evaluate(IEnumerable<string> tokens)
        {
            Clue[] clues = Candidates(tokens)
                .OrderByDescending(c => Math.Abs(c.Probability - 0.5))
                .ThenByDescending(c => c.Probability)
                .ThenByDescending(c => c.Token, StringComparer.Ordinal)
                .Take(150).ToArray();
            double good = 0, spam = 0;
            foreach (Clue c in clues)
            {
                good -= Math.Log(c.Probability);
                spam -= Math.Log(1 - c.Probability);
            }
            return new Score {
                Clues = clues,
                Probability = (1 + Tail(good, clues.Length) - Tail(spam, clues.Length)) / 2
            };
        }

        // Survival function of chi-square(2*n) evaluated at 2*x.
        private static double Tail(double x, int n)
        {
            double term = Math.Exp(-x);
            double total = term;
            for (int i = 1; i < n; ++i)
            {
                term *= x / i;
                total += term;
            }
            return Math.Min(1, total);
        }
    }
}
