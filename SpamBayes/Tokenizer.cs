using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace SpamBayes
{
    // Outlook has already decoded MIME and produced a plain text body.
    internal static class Tokenizer
    {
        private static readonly Regex SubjectWord = new Regex(@"[\w\x80-\xff$.%]+");
        private static readonly Regex Punctuation = new Regex(@"\W+");
        private static readonly Regex BodyWord = new Regex(@"\S+");
        private static readonly Regex Link = new Regex(@"(https?|ftp)://([^\s<>""'\x7f-\xff]+)");
        private static readonly char[] UrlSeparators = "/;?:@&=+,$.".ToCharArray();
        private static readonly char[] UrlEnd = ".:?!/".ToCharArray();
        public const int MaxTokens = 4096;

        public static string[] Extract(string subject, string body, string sender, string name,
                                       IEnumerable<string> attachments, string headers = null, bool mineReceived = false)
        {
            return WithHeaders(HeaderTokenizer.Extract(headers, mineReceived),
                Tokens(subject ?? "", body ?? "", sender ?? "", name ?? "", attachments));
        }

        // Offline refresh uses the original, already tokenized subject, body
        // and attachments. Apply the same author fallback and total cap here.
        internal static string[] WithHeaders(string[] clues, IEnumerable<string> words)
        {
            // Sender and From can differ on mail sent on behalf of another
            // person. Use the Outlook sender as a fallback for the author.
            if (clues.Any(t => t.StartsWith("from:addr:", StringComparison.Ordinal) && t != "from:addr:none"))
                words = words.SkipWhile(t => t.StartsWith("from:addr:", StringComparison.Ordinal) ||
                                             t.StartsWith("from:name:", StringComparison.Ordinal));
            return clues.Concat(words).Distinct(StringComparer.Ordinal).Take(MaxTokens).ToArray();
        }

        private static IEnumerable<string> Tokens(string subject, string body, string sender,
                                                   string name, IEnumerable<string> attachments)
        {
            if (name.Length > 0 && name.Length <= 200) yield return "from:name:" + name.ToLowerInvariant();
            foreach (string part in sender.ToLowerInvariant().Split('@'))
                if (part.Length > 0 && part.Length <= 255) yield return "from:addr:" + part;

            foreach (Match m in SubjectWord.Matches(subject))
                foreach (string token in Word(m.Value)) yield return "subject:" + token;
            foreach (Match m in Punctuation.Matches(subject))
                if (m.Length <= 32) yield return "subject:" + m.Value;

            foreach (string file in attachments)
            {
                int dot = file.LastIndexOf('.');
                if (dot >= 0 && file.Length - dot <= 16)
                    yield return "attachment:" + file.Substring(dot).ToLowerInvariant();
            }

            if (body.Length > 256 * 1024) body = body.Substring(0, 256 * 1024);
            body = body.ToLowerInvariant();
            // Find links even inside Outlook's <...> and quoted text. Remove
            // each complete match so it cannot also become a long body word.
            int start = 0;
            var plain = new StringBuilder();
            foreach (Match link in Link.Matches(body))
            {
                plain.Append(body, start, link.Index - start);
                start = link.Index + link.Length;
                yield return "proto:" + link.Groups[1].Value;
                Group address = link.Groups[2];
                string url = body.Substring(address.Index, Math.Min(2048, address.Length)).TrimEnd(UrlEnd);
                foreach (string chunk in url.Split(UrlSeparators))
                    if (chunk.Length <= 64) yield return "url:" + chunk;
            }
            if (start > 0) body = plain.Append(body, start, body.Length - start).ToString();
            foreach (Match m in BodyWord.Matches(body))
                foreach (string token in Word(m.Value)) yield return token;
        }

        private static IEnumerable<string> Word(string word)
        {
            if (word.Length < 3) yield break;
            if (word.Length <= 12)
                yield return word;
            else if (word.Length < 40 && word.Contains(".") && word.Contains("@") &&
                word.IndexOf('@') == word.LastIndexOf('@'))
            {
                string[] parts = word.Split('@');
                yield return "email name:" + parts[0];
                yield return "email addr:" + parts[1];
            }
            else
            {
                yield return "skip:" + word[0] + " " + (word.Length / 10 * 10).ToString(CultureInfo.InvariantCulture);
                int high = word.Count(c => c >= 128);
                if (high != 0)
                    yield return "8bit%:" + Math.Round(high * 100.0 / word.Length).ToString(CultureInfo.InvariantCulture);
            }
        }
    }
}
