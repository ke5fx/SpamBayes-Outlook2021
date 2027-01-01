using System;
using System.Collections.Generic;
using System.IO;
using System.Net.Mail;
using System.Text;

namespace PstFind
{
    internal sealed class Program
    {
        private readonly PstFile pst;
        private readonly string target;
        private readonly Dictionary<uint, Node> folders = new Dictionary<uint, Node>();
        private readonly Dictionary<uint, string> names = new Dictionary<uint, string>();
        private int warnings, matches, unresolved, checkedMail;

        private Program(FileStream file, string address)
        {
            pst = new PstFile(file);
            target = address;
        }

        private static int Main(string[] args)
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            if (args.Length != 2 || string.IsNullOrWhiteSpace(args[0]) || !ValidAddress(args[1]))
            {
                Console.Error.WriteLine("Usage: PstFind.exe \"C:\\Mail\\Archive.pst\" sender@example.com");
                return 2;
            }
            try
            {
                // One read-only handle for the entire scan. Deny concurrent writers.
                using (var file = new FileStream(args[0], FileMode.Open, FileAccess.Read,
                                                 FileShare.Read, 4096, FileOptions.RandomAccess))
                    return new Program(file, args[1].Trim()).Search();
            }
            catch (Exception ex)
            {
                if (ex is IOException && ((ex.HResult & 0xffff) == 32 || (ex.HResult & 0xffff) == 33))
                    Console.Error.WriteLine("PST is in use. Close Outlook completely or use an offline copy.");
                else Console.Error.WriteLine("Search failed: " + ex.Message);
                return 1;
            }
        }

        private static bool ValidAddress(string arg)
        {
            if (string.IsNullOrWhiteSpace(arg)) return false;
            try { return new MailAddress(arg.Trim()).Address == arg.Trim(); }
            catch (FormatException) { return false; }
        }

        private int Search()
        {
            // Resolve folder IDs independently of the order of the node records.
            bool store = false;
            foreach (Node n in pst.Nodes())
            {
                if (n.Id == 0x21)
                {
                    PstFile.Check(new Properties(pst, n).Number(0x67FF) == 0,
                                  "Password-protected PSTs are unsupported.");
                    store = true;
                }
                if (n.Type == 2) folders.Add(n.Id, n);
            }
            PstFile.Check(store && folders.ContainsKey(0x122), "Missing PST message store or root folder.");

            Console.WriteLine("Date (local)\tFolder\tSubject");
            foreach (Node n in pst.Nodes())
            {
                if (n.Type != 4) continue; // Normal messages, excluding folder-associated metadata.
                try
                {
                    var mail = new Properties(pst, n);
                    if (!IsMail(mail.Text(0x001A))) continue;
                    ++checkedMail;
                    if (!Matches(mail)) continue;
                    string date = "", subject = "";
                    try
                    {
                        date = mail.LocalTime(0x0E06);
                        if (date == "") date = mail.LocalTime(0x0039);
                        subject = mail.Text(0x0037);
                        if (subject.Length >= 2 && subject[0] == '\x01') subject = subject.Substring(2);
                    }
                    catch (InvalidDataException ex) { Warn(n.Id, ex.Message); }
                    Console.WriteLine("{0}\t{1}\t{2}", date, FolderPath(n.Parent), Clean(subject));
                    ++matches;
                }
                catch (InvalidDataException ex) { Warn(n.Id, ex.Message); }
            }
            Console.Error.WriteLine("Checked {0} mail {1}. Found {2} {3}. {4} without a usable sender address.",
                                    checkedMail, checkedMail == 1 ? "item" : "items",
                                    matches, matches == 1 ? "match" : "matches", unresolved);
            if (warnings == 0) return 0;
            Console.Error.WriteLine("Incomplete results. {0} problem(s) reading items or folders.", warnings);
            return 3;
        }

        private void Warn(uint id, string message)
        {
            if (++warnings <= 10) Console.Error.WriteLine("Node 0x{0:X8}: {1}", id, message);
        }

        private static bool IsMail(string messageClass)
        {
            // Contacts, calendar appointments, notes and tasks share the message node type.
            return messageClass == "" || messageClass.Equals("IPM", StringComparison.OrdinalIgnoreCase) ||
                   messageClass.StartsWith("IPM.Note", StringComparison.OrdinalIgnoreCase) ||
                   messageClass.StartsWith("IPM.Schedule.", StringComparison.OrdinalIgnoreCase) ||
                   messageClass.StartsWith("REPORT.", StringComparison.OrdinalIgnoreCase);
        }

        private bool Matches(Properties mail)
        {
            // Sender is the submitting mailbox. SentRepresenting is the visible From mailbox.
            string sender = Address(mail, 0x5D01, 0x0C1F, 0x0C1D);
            string from = Address(mail, 0x5D02, 0x0065, 0x003B);
            if (target.Equals(sender, StringComparison.OrdinalIgnoreCase) ||
                target.Equals(from, StringComparison.OrdinalIgnoreCase)) return true;
            if (sender != "" && from != "") return false;

            bool known = sender != "" || from != "";
            foreach (string address in HeaderAddresses(mail.Text(0x007D)))
            {
                known = true;
                if (target.Equals(address, StringComparison.OrdinalIgnoreCase)) return true;
            }
            if (!known) ++unresolved;
            return false;
        }

        private static string Address(Properties mail, ushort smtp, ushort email, ushort key)
        {
            string address = mail.Text(smtp).Trim();
            if (address.IndexOf('@') < 1) address = mail.Text(email).Trim();
            if (address.StartsWith("SMTP:", StringComparison.OrdinalIgnoreCase)) address = address.Substring(5);
            if (address.IndexOf('<') >= 0)
            {
                try { address = new MailAddress(address).Address; }
                catch (FormatException) { address = ""; }
            }
            if (address.StartsWith("/", StringComparison.Ordinal) || address.IndexOf('@') < 1)
                address = mail.SmtpKey(key);
            return address;
        }

        private static IEnumerable<string> HeaderAddresses(string headers)
        {
            using (var reader = new StringReader(headers))
            {
                string line = reader.ReadLine();
                while (!string.IsNullOrEmpty(line))
                {
                    bool wanted = line.StartsWith("From:", StringComparison.OrdinalIgnoreCase) ||
                                  line.StartsWith("Sender:", StringComparison.OrdinalIgnoreCase);
                    var field = wanted ? new StringBuilder(line.Substring(line.IndexOf(':') + 1).Trim()) : null;
                    line = reader.ReadLine();
                    while (!string.IsNullOrEmpty(line) && (line[0] == ' ' || line[0] == '\t'))
                    {
                        if (wanted) field.Append(' ').Append(line.Trim());
                        line = reader.ReadLine();
                    }
                    if (field == null || field.Length == 0) continue;
                    var addresses = new MailAddressCollection();
                    try { addresses.Add(field.ToString().Trim()); }
                    catch (FormatException) { continue; }
                    catch (ArgumentException) { continue; }
                    foreach (MailAddress address in addresses) yield return address.Address;
                }
            }
        }

        private string FolderPath(uint id)
        {
            var parts = new Stack<string>();
            var seen = new HashSet<uint>();
            while (id != 0x122)
            {
                Node folder;
                if (!seen.Add(id) || !folders.TryGetValue(id, out folder))
                {
                    Warn(id, "Missing or circular folder path.");
                    parts.Push("[folder " + id.ToString("X8") + "]");
                    break;
                }
                string name;
                if (!names.TryGetValue(id, out name))
                {
                    name = "";
                    try { name = Clean(new Properties(pst, folder).Text(0x3001)); }
                    catch (InvalidDataException ex) { Warn(id, ex.Message); }
                    if (name == "") name = "[folder " + id.ToString("X8") + "]";
                    names.Add(id, name);
                }
                parts.Push(name);
                id = folder.Parent;
            }
            return "\\" + string.Join("\\", parts);
        }

        private static string Clean(string value)
        {
            var text = new StringBuilder(value.Length);
            foreach (char c in value) text.Append(char.IsControl(c) ? ' ' : c);
            return text.ToString().Trim();
        }
    }
}
