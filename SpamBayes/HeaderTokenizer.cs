using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net.Mail;
using System.Net.Mime;
using System.Text;
using System.Text.RegularExpressions;

namespace SpamBayes
{
    // The default SpamBayes header features, restricted to the Internet
    // headers Outlook exposes. No complete MIME message or network access.
    internal static class HeaderTokenizer
    {
        private static readonly HashSet<string> Counted = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "abuse-reports-to", "date", "errors-to", "from", "importance", "in-reply-to", "message-id",
            "mime-version", "organization", "received", "reply-to", "return-path", "subject", "to",
            "user-agent", "x-abuse-info", "x-complaints-to", "x-face"
        };
        private static readonly string[] Addresses = { "from", "sender", "reply-to", "to", "cc" };
        private static readonly Regex Spaces = new Regex(@"\s+");
        private static readonly Regex MessageId = new Regex(@"^<[^@<>\s]+@([^@<>\s]+)>");
        private static readonly Regex Encoded = new Regex(@"=\?([a-zA-Z0-9._-]{1,64})\?([bBqQ])\?([^?\s]{1,1024})\?=");
        private static readonly Regex Host = new Regex(@"from ([a-z0-9._-]+[a-z])(?:[ )]|$)");
        private static readonly Regex Address = new Regex(@"[\[(]([0-9]{1,3}(?:\.[0-9]{1,3}){3})[\])]");
        private static readonly Regex Complaint = new Regex(@"\([a-z]+(?: [a-z]+)+\)");
        private static readonly char[] FileSeparators = ";?:@&=+,$.".ToCharArray();

        // These tokens are emitted for usable Internet headers. Their length
        // rules out literal words from the older plain-text tokenizer.
        internal static bool IsHeaderMarker(string word)
        {
            return word.Length > 12 && (word.StartsWith("content-type:", StringComparison.Ordinal) ||
                word.StartsWith("message-id:@", StringComparison.Ordinal) || word == "message-id:invalid");
        }

        public static string[] Extract(string headers, bool mineReceived)
        {
            if (string.IsNullOrEmpty(headers) || headers.Length > 128 * 1024) return new string[0];
            var fields = Read(headers).Take(513).ToList();
            if (fields.Count == 0 || fields.Count > 512) return new string[0];

            var tokens = new List<string>();
            var lookup = fields.ToLookup(p => p.Key, p => p.Value, StringComparer.OrdinalIgnoreCase);
            string id = lookup["message-id"].FirstOrDefault() ?? "";
            var match = MessageId.Match(id);
            tokens.Add(match.Success ? "message-id:@" + match.Groups[1].Value : "message-id:invalid");
            tokens.Add("x-mailer:" + Normalize(lookup["x-mailer"].FirstOrDefault() ?? "none"));
            foreach (Match word in Encoded.Matches(lookup["subject"].FirstOrDefault() ?? ""))
                tokens.Add("subjectcharset:" + word.Groups[1].Value.ToLowerInvariant());
            Mime(lookup["content-type"].FirstOrDefault(), lookup["content-disposition"].FirstOrDefault(), tokens);

            // Count repeated lines with their original capitalization, even
            // though lookup of the values above and below is case-insensitive.
            foreach (var group in fields.Where(p => Counted.Contains(p.Key)).GroupBy(p => p.Key, StringComparer.Ordinal))
                tokens.Add("header:" + group.Key + ":" + group.Count().ToString(CultureInfo.InvariantCulture));
            foreach (string field in Addresses)
                AddAddresses(field, lookup[field], tokens);
            if (mineReceived)
                foreach (string line in lookup["received"]) Routing(Normalize(line), tokens);

            // A large recipient list must leave room for the subject and body.
            return tokens.Where(t => t.Length <= 300 && !t.Any(char.IsControl))
                .Distinct(StringComparer.Ordinal).Take(512).ToArray();
        }

        private static string Normalize(string value)
        {
            return Spaces.Replace(value.Trim(), " ").ToLowerInvariant();
        }

        private static IEnumerable<KeyValuePair<string, string>> Read(string headers)
        {
            using (var reader = new StringReader(headers))
            {
                string name = null, line;
                var value = new StringBuilder();
                while ((line = reader.ReadLine()) != null && line.Length != 0)
                {
                    if (line[0] == ' ' || line[0] == '\t')
                    {
                        if (name != null) value.Append(' ').Append(line.Trim());
                        continue;
                    }
                    if (name != null) yield return new KeyValuePair<string, string>(name, value.ToString());
                    name = null;
                    value.Clear();
                    int colon = line.IndexOf(':');
                    if (colon <= 0 || colon > 100) continue;
                    string key = line.Substring(0, colon);
                    if (key.Any(c => c < '!' || c > '~')) continue;
                    name = key;
                    value.Append(line.Substring(colon + 1).Trim());
                }
                if (name != null) yield return new KeyValuePair<string, string>(name, value.ToString());
            }
        }

        private static ContentType ParseContentType(string type)
        {
            if (string.IsNullOrEmpty(type) || type.Length > 4096) return new ContentType("text/plain");
            try { return new ContentType(type); }
            catch (FormatException) { }
            catch (ArgumentException) { }

            // Some senders leave '=' unquoted in a multipart boundary.
            // Validate the media type separately, then salvage only the
            // parameters we use. A quoted filename can contain semicolons.
            int start = type.IndexOf(';');
            if (start < 1) return new ContentType("text/plain");
            ContentType content;
            try { content = new ContentType(type.Substring(0, start).Trim()); }
            catch (FormatException) { return new ContentType("text/plain"); }
            catch (ArgumentException) { return new ContentType("text/plain"); }
            bool quoted = false;
            for (int i = start + 1; i <= type.Length; ++i)
            {
                if (i < type.Length)
                {
                    if (quoted && type[i] == '\\') { ++i; continue; }
                    if (type[i] == '"') quoted = !quoted;
                    if (type[i] != ';' || quoted) continue;
                }
                string parameter = type.Substring(start + 1, i - start - 1);
                start = i;
                int equals = parameter.IndexOf('=');
                if (equals < 1 || quoted) continue;
                string key = parameter.Substring(0, equals).Trim().ToLowerInvariant();
                if (key != "charset" && key != "type" && key != "name") continue;
                string value = parameter.Substring(equals + 1).Trim();
                if (value.Length >= 2 && value[0] == '"' && value[value.Length - 1] == '"')
                    value = value.Substring(1, value.Length - 2).Replace("\\\"", "\"").Replace("\\\\", "\\");
                if (value.Length > 0) content.Parameters[key] = value;
            }
            return content;
        }

        private static void Mime(string type, string disposition, List<string> tokens)
        {
            var content = ParseContentType(type);
            tokens.Add("content-type:" + content.MediaType.ToLowerInvariant());
            if (content.CharSet != null) tokens.Add("charset:" + content.CharSet.ToLowerInvariant());
            string nested = content.Parameters["type"];
            if (nested != null) tokens.Add("content-type/type:" + nested.ToLowerInvariant());
            string filename = content.Parameters["name"];
            if (!string.IsNullOrEmpty(disposition) && disposition.Length <= 4096)
            {
                tokens.Add("content-disposition:" + disposition.ToLowerInvariant());
                try { filename = new ContentDisposition(disposition).FileName ?? filename; }
                catch (FormatException) { }
                catch (ArgumentException) { }
            }
            if (string.IsNullOrEmpty(filename) || filename.Length > 255) return;
            tokens.Add("filename:fname:" + filename);
            string[] parts = filename.Split('/', '\\', ':');
            foreach (string part in parts)
            {
                if (parts.Length > 1) tokens.Add("filename:fname comp:" + part);
                string[] pieces = part.Split(FileSeparators);
                if (pieces.Length > 1)
                    foreach (string piece in pieces) tokens.Add("filename:fname piece:" + piece);
            }
        }

        private static string Bucket(int count)
        {
            return "2**" + Math.Round(Math.Log(count, 2)).ToString(CultureInfo.InvariantCulture);
        }

        private static void AddAddresses(string field, IEnumerable<string> values, List<string> tokens)
        {
            int recipients = 0, unnamed = 0, remaining = 128;
            string prefix = field + ":";
            foreach (string value in values)
            {
                // SpamBayes uses a simple comma count for the To/Cc size feature.
                recipients += 1 + value.Count(c => c == ',');
                if (remaining <= 0) continue;
                foreach (string item in SplitAddresses(value))
                {
                    if (--remaining < 0) break;
                    MailAddress mailbox = null;
                    if (item.Length > 0 && item.Length <= 1024)
                    {
                        try { mailbox = new MailAddress(item); }
                        catch (FormatException) { }
                        catch (ArgumentException) { }
                    }
                    if (mailbox == null) { tokens.Add(prefix + "addr:none"); continue; }
                    tokens.Add(prefix + "addr:" + mailbox.User.ToLowerInvariant());
                    tokens.Add(prefix + "addr:" + mailbox.Host.ToLowerInvariant());
                    if (mailbox.DisplayName.Length == 0) unnamed++;
                    else
                    {
                        string name = Encoded.Replace(mailbox.DisplayName, word => Decode(word, prefix, tokens));
                        if (!string.IsNullOrWhiteSpace(name)) tokens.Add(prefix + "name:" + Normalize(name));
                    }
                }
            }
            if (recipients == 0) tokens.Add(prefix + "none");
            else if (field == "to" || field == "cc") tokens.Add(prefix + Bucket(recipients));
            if (unnamed > 0) tokens.Add(prefix + "no real name:" + Bucket(unnamed));
        }

        // Split outside quoted names, comments and angle brackets so a bad
        // mailbox does not discard the rest of the list. Allow group syntax.
        private static IEnumerable<string> SplitAddresses(string value)
        {
            bool quoted = false, angle = false;
            int comment = 0, start = 0;
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (c == '\\' && (quoted || comment > 0)) { i++; continue; }
                if (c == '"' && comment == 0) quoted = !quoted;
                if (quoted) continue;
                if (c == '(') comment++;
                if (comment > 0) { if (c == ')') comment--; continue; }
                if (c == '<') angle = true;
                if (c == '>') angle = false;
                if (angle) continue;
                if (c == ':') start = i + 1;
                if (c == ',' || c == ';')
                {
                    if (i > start) yield return value.Substring(start, i - start).Trim();
                    start = i + 1;
                }
            }
            if (start < value.Length) yield return value.Substring(start).Trim();
        }

        // RFC 2047 encoded display names. Outlook supplies the decoded subject.
        private static string Decode(Match word, string prefix, List<string> tokens)
        {
            string charset = word.Groups[1].Value.ToLowerInvariant();
            string encoded = word.Groups[3].Value;
            try
            {
                byte[] bytes;
                if (word.Groups[2].Value.Equals("B", StringComparison.OrdinalIgnoreCase))
                    bytes = Convert.FromBase64String(encoded);
                else
                {
                    var data = new List<byte>();
                    for (int i = 0; i < encoded.Length; i++)
                    {
                        if (encoded[i] == '=')
                        {
                            if (i + 2 >= encoded.Length) throw new FormatException();
                            data.Add(byte.Parse(encoded.Substring(i + 1, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
                            i += 2;
                        }
                        else data.Add(encoded[i] == '_' ? (byte)32 : (byte)encoded[i]);
                    }
                    bytes = data.ToArray();
                }
                string name = Encoding.GetEncoding(charset).GetString(bytes);
                tokens.Add(prefix + "charset:" + charset);
                return name;
            }
            catch (FormatException) { }
            catch (ArgumentException) { }
            catch (NotSupportedException) { }
            tokens.Add(prefix + "charset:invalid");
            return "";
        }

        private static void Routing(string line, List<string> tokens)
        {
            foreach (Match complaint in Complaint.Matches(line))
                tokens.Add("received:" + complaint.Value);
            Match host = Host.Match(line);
            if (host.Success && host.Groups[1].Length <= 255)
            {
                string name = host.Groups[1].Value;
                for (int start = 0; start < name.Length; )
                {
                    tokens.Add("received:" + name.Substring(start));
                    int dot = name.IndexOf('.', start);
                    if (dot < 0) break;
                    start = dot + 1;
                }
            }
            Match address = Address.Match(line);
            if (address.Success)
            {
                string ip = address.Groups[1].Value;
                for (int i = 0; i < ip.Length; ++i)
                    if (ip[i] == '.') tokens.Add("received:" + ip.Substring(0, i));
                tokens.Add("received:" + ip);
            }
        }
    }
}
