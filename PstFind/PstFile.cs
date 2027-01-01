using System;
using System.Collections.Generic;
using System.IO;

namespace PstFind
{
    internal struct Node
    {
        public uint Id, Parent;
        public ulong Data, Subnodes;
        public uint Type { get { return Id & 31; } }
    }

    // Read-only subset of the MS-PST node database. Walk the node index, but
    // look up blocks on demand so a large archive need not fit in memory.
    internal sealed class PstFile
    {
        private readonly FileStream file;
        private readonly int width, pageInfo;
        private readonly ulong nodeRoot, blockRoot;
        private readonly bool permuted;
        private readonly Dictionary<ulong, byte[]> blockPages = new Dictionary<ulong, byte[]>();

        public PstFile(FileStream input)
        {
            file = input;
            byte[] header = ReadAt(0, 564);
            Check(BitConverter.ToUInt32(header, 0) == 0x4E444221 &&
                  BitConverter.ToUInt16(header, 8) == 0x4D53, "Not an Outlook PST file.");
            int version = BitConverter.ToUInt16(header, 10);
            bool ansi = version == 14 || version == 15;
            Check(ansi || version == 23 || version == 37, "Unsupported PST version " + version + ".");
            width = ansi ? 4 : 8;
            pageInfo = ansi ? 496 : 488;
            nodeRoot = Word(header, ansi ? 188 : 224);
            blockRoot = Word(header, ansi ? 196 : 240);
            int encoding = header[ansi ? 461 : 513];
            Check(encoding == 0 || encoding == 1, "Unsupported or protected PST encoding " + encoding + ".");
            permuted = encoding == 1;
        }

        internal static void Check(bool valid, string error)
        {
            if (!valid) throw new InvalidDataException(error);
        }

        private byte[] ReadAt(ulong offset, int count)
        {
            Check(offset <= (ulong)file.Length && count <= file.Length - (long)offset,
                  "Truncated PST or invalid file offset.");
            file.Position = (long)offset;
            var result = new byte[count];
            int read = 0;
            while (read < count)
            {
                int n = file.Read(result, read, count - read);
                if (n == 0) throw new EndOfStreamException("Unexpected end of PST.");
                read += n;
            }
            return result;
        }

        // BIDs and file offsets have different widths in ANSI and Unicode PSTs.
        private ulong Word(byte[] bytes, int pos)
        {
            return width == 8 ? BitConverter.ToUInt64(bytes, pos) : BitConverter.ToUInt32(bytes, pos);
        }

        private byte[] IndexPage(ulong offset, bool nodes, int expectedLevel)
        {
            byte[] page;
            if (nodes || !blockPages.TryGetValue(offset, out page))
            {
                Check(offset != 0 && offset % 512 == 0, "Invalid index page offset.");
                page = ReadAt(offset, 512);
                int trailer = width == 8 ? 496 : 500;
                int type = nodes ? 0x81 : 0x80;
                Check(page[trailer] == type && page[trailer + 1] == type, "Invalid PST index page.");
                int stride = page[pageInfo + 2];
                int minimum = (nodes && page[pageInfo + 3] == 0 ? 4 : 3) * width;
                Check(stride >= minimum && page[pageInfo] > 0 && stride * page[pageInfo] <= pageInfo,
                      "Invalid PST index entries.");
                if (!nodes)
                {
                    if (blockPages.Count >= 16384) blockPages.Clear();
                    blockPages.Add(offset, page);
                }
            }
            int level = page[pageInfo + 3];
            Check(level <= 16 && (expectedLevel < 0 || level == expectedLevel), "Invalid PST index level.");
            return page;
        }

        public IEnumerable<Node> Nodes()
        {
            return WalkNodes(nodeRoot, -1, new HashSet<ulong>());
        }

        private IEnumerable<Node> WalkNodes(ulong offset, int level, HashSet<ulong> visited)
        {
            Check(visited.Add(offset), "Repeated page in PST node index.");
            byte[] page = IndexPage(offset, true, level);
            int stride = page[pageInfo + 2];
            level = page[pageInfo + 3];
            for (int i = 0; i < page[pageInfo]; ++i)
            {
                int p = i * stride;
                if (level > 0)
                {
                    foreach (Node node in WalkNodes(Word(page, p + 2 * width), level - 1, visited))
                        yield return node;
                }
                else
                {
                    yield return new Node {
                        Id = BitConverter.ToUInt32(page, p),
                        Data = Word(page, p + width),
                        Subnodes = Word(page, p + 2 * width),
                        Parent = BitConverter.ToUInt32(page, p + 3 * width)
                    };
                }
            }
        }

        private byte[] Block(ulong id)
        {
            id &= ~1UL; // The low bit is reserved and ignored for block lookup.
            ulong offset = blockRoot;
            int level = -1;
            while (true)
            {
                byte[] page = IndexPage(offset, false, level);
                int stride = page[pageInfo + 2];
                level = page[pageInfo + 3];
                int p = (page[pageInfo] - 1) * stride;
                while (p > 0 && (Word(page, p) & ~1UL) > id) p -= stride;
                if (level > 0)
                {
                    offset = Word(page, p + 2 * width);
                    --level;
                    continue;
                }
                Check((Word(page, p) & ~1UL) == id, "Missing PST data block.");
                int size = BitConverter.ToUInt16(page, p + 2 * width);
                Check(size > 0 && size <= 8192, "Invalid PST block size.");
                byte[] data = ReadAt(Word(page, p + width), size);
                if (permuted && (id & 2) == 0)
                    for (int i = 0; i < size; ++i) data[i] = Decode[data[i]];
                return data;
            }
        }

        // A node can be one external block or a tree of XBLOCKs / XXBLOCKs.
        public IEnumerable<byte[]> DataBlocks(ulong id, int expectedLevel = -1)
        {
            Check(id != 0, "Missing node data.");
            byte[] data = Block(id);
            if ((id & 2) == 0)
            {
                Check(expectedLevel <= 0, "Missing internal data block.");
                yield return data;
                yield break;
            }
            Check(data.Length >= 8 && data[0] == 1, "Invalid data tree.");
            int level = data[1], count = BitConverter.ToUInt16(data, 2);
            Check((level == 1 || level == 2) && (expectedLevel < 0 || level == expectedLevel) &&
                  count > 0 && 8 + count * width <= data.Length, "Invalid data tree entries.");
            for (int i = 0; i < count; ++i)
                foreach (byte[] child in DataBlocks(Word(data, 8 + i * width), level - 1))
                    yield return child;
        }

        // Large properties, e.g. transport headers, can live in a local subnode.
        public byte[] Subnode(ulong root, uint nid)
        {
            for (int depth = 0; depth <= 1; ++depth)
            {
                Check((root & 2) != 0, "Missing property subnode index.");
                byte[] data = Block(root);
                Check(data.Length >= width && data[0] == 2 && data[1] <= 1, "Invalid subnode index.");
                bool leaf = data[1] == 0;
                int stride = (leaf ? 3 : 2) * width, count = BitConverter.ToUInt16(data, 2);
                Check(count > 0 && width + count * stride <= data.Length, "Invalid subnode entries.");
                int p = width + (count - 1) * stride;
                while (p > width && BitConverter.ToUInt32(data, p) > nid) p -= stride;
                root = Word(data, p + width);
                if (!leaf) continue;
                Check(BitConverter.ToUInt32(data, p) == nid, "Missing property subnode.");
                using (var value = new MemoryStream())
                {
                    foreach (byte[] block in DataBlocks(root))
                    {
                        Check(value.Length + block.Length <= 4 * 1024 * 1024, "Oversized mail property.");
                        value.Write(block, 0, block.Length);
                    }
                    return value.ToArray();
                }
            }
            throw new InvalidDataException("Invalid subnode index depth.");
        }

        // Standard NDB_CRYPT_PERMUTE byte mapping (MS-PST section 5.1).
        private static readonly byte[] Decode = new byte[] {
             71, 241, 180, 230,  11, 106, 114,  72, 133,  78, 158, 235, 226, 248, 148,  83,
            224, 187, 160,   2, 232,  90,   9, 171, 219, 227, 186, 198, 124, 195,  16, 221,
             57,   5, 150,  48, 245,  55,  96, 130, 140, 201,  19,  74, 107,  29, 243, 251,
            143,  38, 151, 202, 145,  23,   1, 196,  50,  45, 110,  49, 149, 255, 217,  35,
            209,   0,  94, 121, 220,  68,  59,  26,  40, 197,  97,  87,  32, 144,  61, 131,
            185,  67, 190, 103, 210,  70,  66, 118, 192, 109,  91, 126, 178,  15,  22,  41,
             60, 169,   3,  84,  13, 218,  93, 223, 246, 183, 199,  98, 205, 141,   6, 211,
            105,  92, 134, 214,  20, 247, 165, 102, 117, 172, 177, 233,  69,  33, 112,  12,
            135, 159, 116, 164,  34,  76, 111, 191,  31,  86, 170,  46, 179, 120,  51,  80,
            176, 163, 146, 188, 207,  25,  28, 167,  99, 203,  30,  77,  62,  75,  27, 155,
             79, 231, 240, 238, 173,  58, 181,  89,   4, 234,  64,  85,  37,  81, 229, 122,
            137,  56, 104,  82, 123, 252,  39, 174, 215, 189, 250,   7, 244, 204, 142,  95,
            239,  53, 156, 132,  43,  21, 213, 119,  52,  73, 182,  18,  10, 127, 113, 136,
            253, 157,  24,  65, 125, 147, 216,  88,  44, 206, 254,  36, 175, 222, 184,  54,
            200, 161, 128, 166, 153, 152, 168,  47,  14, 129, 101, 115, 228, 194, 162, 138,
            212, 225,  17, 208,   8, 139,  42, 242, 237, 154, 100,  63, 193, 108, 249, 236,
        };
    }
}
