using System;
using System.Collections.Generic;
using System.Text;

namespace PstFind
{
    // MS-PST sections 2.3.1-2.3.3. Index the property records, then fetch
    // only the values needed for the search. No body or attachment traversal.
    internal sealed class Properties
    {
        private readonly PstFile pst;
        private readonly Node node;
        private readonly IEnumerator<byte[]> blocks;
        private readonly List<byte[]> pages = new List<byte[]>();
        private readonly Dictionary<ushort, Property> records = new Dictionary<ushort, Property>();

        private struct Property
        {
            public ushort Type;
            public uint Value;
        }

        public Properties(PstFile pst, Node node)
        {
            this.pst = pst;
            this.node = node;
            blocks = pst.DataBlocks(node.Data).GetEnumerator();
            byte[] first = Page(0);
            PstFile.Check(first.Length >= 12 && first[2] == 0xEC && first[3] == 0xBC,
                          "Invalid property context.");
            byte[] header = Allocation(BitConverter.ToUInt32(first, 4));
            PstFile.Check(header.Length >= 8 && header[0] == 0xB5 && header[1] == 2 &&
                          header[2] == 6 && header[3] <= 8, "Invalid property index.");
            uint root = BitConverter.ToUInt32(header, 4);
            if (root != 0) ReadIndex(root, header[3], new HashSet<uint>());
        }

        private byte[] Page(int index)
        {
            while (pages.Count <= index)
            {
                PstFile.Check(pages.Count < 1024 && blocks.MoveNext(), "Missing or oversized property heap.");
                pages.Add(blocks.Current);
            }
            return pages[index];
        }

        // A heap ID contains a zero-based page and a one-based allocation.
        private byte[] Allocation(uint hid)
        {
            int index = (int)((hid >> 5) & 0x7ff);
            byte[] page = Page((int)(hid >> 16));
            PstFile.Check(page.Length >= 4 && (hid & 31) == 0 && index > 0, "Invalid heap ID.");
            int map = BitConverter.ToUInt16(page, 0);
            int pos = map + 4 + 2 * (index - 1);
            PstFile.Check(pos + 4 <= page.Length && index <= BitConverter.ToUInt16(page, map),
                          "Invalid heap allocation map.");
            int start = BitConverter.ToUInt16(page, pos), end = BitConverter.ToUInt16(page, pos + 2);
            PstFile.Check(start <= end && end <= map, "Invalid heap allocation.");
            byte[] bytes = new byte[end - start];
            Buffer.BlockCopy(page, start, bytes, 0, bytes.Length);
            return bytes;
        }

        private void ReadIndex(uint hid, int level, HashSet<uint> seen)
        {
            PstFile.Check(seen.Add(hid) && seen.Count <= 4096, "Invalid property tree.");
            byte[] data = Allocation(hid);
            int stride = level == 0 ? 8 : 6;
            PstFile.Check(data.Length % stride == 0, "Invalid property record size.");
            for (int p = 0; p < data.Length; p += stride)
            {
                if (level > 0) ReadIndex(BitConverter.ToUInt32(data, p + 2), level - 1, seen);
                else records[BitConverter.ToUInt16(data, p)] = new Property {
                    Type = BitConverter.ToUInt16(data, p + 2), Value = BitConverter.ToUInt32(data, p + 4)
                };
            }
        }

        private byte[] Bytes(uint id)
        {
            if (id == 0) return new byte[0];
            return (id & 31) == 0 ? Allocation(id) : pst.Subnode(node.Subnodes, id);
        }

        public uint Number(ushort tag)
        {
            Property p;
            return records.TryGetValue(tag, out p) && p.Type == 3 ? p.Value : 0;
        }

        public string Text(ushort tag)
        {
            Property p;
            if (!records.TryGetValue(tag, out p)) return "";
            Encoding encoding;
            if (p.Type == 0x001F) encoding = Encoding.Unicode;
            else if (p.Type == 0x001E)
            {
                uint cp = Number(0x3FFD);
                if (cp == 0) cp = Number(0x3FDE);
                try { encoding = cp == 0 ? Encoding.Default : Encoding.GetEncoding((int)cp); }
                catch (ArgumentException) { encoding = Encoding.Default; }
                catch (NotSupportedException) { encoding = Encoding.Default; }
            }
            else return "";
            return encoding.GetString(Bytes(p.Value)).TrimEnd('\0');
        }

        public byte[] Binary(ushort tag)
        {
            Property p;
            return records.TryGetValue(tag, out p) && p.Type == 0x0102 ? Bytes(p.Value) : null;
        }

        public string SmtpKey(ushort tag)
        {
            Property p;
            if (!records.TryGetValue(tag, out p) || p.Type != 0x0102) return "";
            string key = Encoding.ASCII.GetString(Bytes(p.Value)).TrimEnd('\0');
            return key.StartsWith("SMTP:", StringComparison.OrdinalIgnoreCase) ? key.Substring(5) : "";
        }

        public string LocalTime(ushort tag)
        {
            Property p;
            if (!records.TryGetValue(tag, out p) || p.Type != 0x0040) return "";
            byte[] bytes = Bytes(p.Value);
            if (bytes.Length != 8) return "";
            long time = BitConverter.ToInt64(bytes, 0);
            if (time <= 0 || time > DateTime.MaxValue.ToFileTimeUtc()) return "";
            return DateTime.FromFileTime(time).ToString("yyyy-MM-dd HH:mm:ss",
                                                        System.Globalization.CultureInfo.InvariantCulture);
        }
    }
}
