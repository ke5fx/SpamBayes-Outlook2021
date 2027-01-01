"""Exercise the compiled EXE against synthetic PST structures, never an Outlook profile."""
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from struct import pack, pack_into
from tempfile import TemporaryDirectory
import stat
import subprocess

EXE = Path(__file__).resolve().parents[1] / "dist" / "PstFind.exe"
TARGET = "Sam.Example@example.org"
# Forward mapping from MS-PST 5.1, independent of the reader's reverse table.
ENCODE = bytes.fromhex(
    "41361362a8216ebbf416cc047f64e85d1ef2cb2a74c55e35d295479e962d9a88"
    "4c7d843fdbac31b6485ff6c4d8398be7233b388ec8c1df25b120a546604e9cfb"
    "aad35651457c550007c92b9d859b09a08fadb30f63ab894bd7a7155a716642bf"
    "264a6b98faea7753b270052cfd593a867ece06eb827857c78d43afb41cd45bcd"
    "e2e9274fc3087280cfb0eff5286dbe304d3492d50e3c2232e5e4f99fc2d10a81"
    "12e1ee918376e397e6618a1779a4b7dc907a5c8c02a6ca69de501a1193b95287"
    "58fced1d37491b6ae0293399bd6cd994f340546ff0c673b8d63e6518441fdd67"
    "10f10c19ecae03a1147ba90bfff8a3c0a201f72ebc2468750dfeba2fb5d0da3d"
)


def heap(items, first=True):
    page = bytearray.fromhex("0000ecbc2000000000000000" if first else "00000000")
    offsets = [len(page)]
    for data in items:
        page.extend(data)
        offsets.append(len(page))
    if len(page) % 2:
        page.append(0)
    pack_into("<H", page, 0, len(page))
    return page + pack("<HH", len(items), 0) + pack("<" + "H" * len(offsets), *offsets)


class Sample:
    """Minimal test input for NDB and PC reads. No allocation maps or Outlook profile."""
    def __init__(self, ansi=False, permute=False, password=0):
        self.ansi, self.permute = ansi, permute
        self.w = 4 if ansi else 8
        self.file = bytearray(8192)
        self.blocks, self.nodes = [], []
        pack_into("<4sI2sH", self.file, 0, b"!BDN", 0, b"SM", 15 if ansi else 23)
        self.file[460 if ansi else 512] = 128
        self.file[461 if ansi else 513] = int(permute)
        self.add(0x21, 0, {0x67ff: (3, password)})
        self.add(0x122, 0x122, {0x3001: "Root"})
        self.add(0x8022, 0x122, {0x3001: "Mail"})
        self.add(0x8042, 0x8022, {0x3001: "Inbox"})
        self.add(0x8062, 0x8042, {0x3001: "Café"})
        self.add(0x8082, 0x8022, {0x3001: "Deleted Items"})

    def words(self, *values):
        return pack("<" + ("I" if self.ansi else "Q") * len(values), *values)

    def block(self, data, internal=False):
        bid = 4 * (len(self.blocks) + 1) + (2 if internal else 0)
        self.blocks.append(self.words(bid, len(self.file)) + pack("<HH", len(data), 2).ljust(self.w, b"\0"))
        self.file.extend(data.translate(ENCODE) if self.permute and not internal else data)
        self.file.extend(bytes((-len(self.file) - 16) % 64 + 16))
        return bid

    def tree(self, ids, length, level=1):
        return self.block(pack("<BBHI", 1, level, len(ids), length) + self.words(*ids), True)

    def add(self, nid, parent, props, extended=False, sub=0):
        alloc = [pack("<BBBBI", 0xb5, 2, 6, int(extended), 64), b""]
        leaf = bytearray()
        for tag, value in sorted(props.items()):
            if isinstance(value, str):
                kind = 0x1f
                value = value.encode("utf-16le")
            else:
                kind, value = value
            if isinstance(value, bytes):
                alloc.append(value)
                value = len(alloc) << 5
            leaf.extend(pack("<HHI", tag, kind, value))
        if extended:
            alloc[1] = pack("<HI", min(props), 0x10020)
            a, b = heap(alloc), heap([leaf], False)
            size = len(a) + len(b)
            x = self.tree([self.block(a), self.block(b)], size)
            bid = self.tree([x], size, 2)
        else:
            alloc[1] = leaf
            bid = self.block(heap(alloc))
        self.nodes.append(self.words(nid, bid, sub, parent))

    def index(self, rows, typ, start):
        def page(pos, entries, level):
            data = bytearray(512)
            stride = len(entries[0])
            info = 496 if self.ansi else 488
            assert len(entries) * stride <= info
            data[:len(entries) * stride] = b"".join(entries)
            pack_into("<BBBB", data, info, len(entries), info // stride, stride, level)
            pack_into("BB", data, 500 if self.ansi else 496, typ, typ)
            self.file[pos:pos + 512] = data

        rows.sort(key=lambda row: int.from_bytes(row[:self.w], "little"))
        pointers = []
        for i in range(0, len(rows), 10):
            offset = start + 512 * (len(pointers) + 1)
            page(offset, rows[i:i + 10], 0)
            pointers.append(rows[i][:self.w] + self.words(offset // 512, offset))
        page(start, pointers, 1)

    def finish(self):
        self.index(self.nodes, 0x81, 1024)
        self.index(self.blocks, 0x80, 3584)
        ptr = 184 if self.ansi else 216
        self.file[ptr:ptr + 4 * self.w] = self.words(2, 1024, 7, 3584)
        return self.file


def mailbox(ansi, permute):
    s = Sample(ansi, permute)
    ticks = 133485408000000000  # 2024-01-01 UTC
    s.add(0x200004, 0x8062, {0x1a: "IPM.Note", 0x37: "\x01\x01Résumé\t1", 0x5d01: TARGET,
                             0x0e06: (0x40, pack("<Q", ticks))}, extended=True)
    s.add(0x200024, 0x8082, {0x37: "On behalf", 0x0c1f: "other@example.org", 0x5d02: TARGET})
    s.add(0x200044, 0x8042, {0x37: "Recipient only", 0x0c1f: "not" + TARGET, 0x0c1a: TARGET,
                             0x007d: "From: other@example.org\r\nTo: " + TARGET + "\r\n\r\nFrom: " + TARGET})
    s.add(0x200064, 0x8042, {0x37: "Search key", 0x0c1d: (0x102, b"SMTP:" + TARGET.upper().encode() + b"\0")})
    s.add(0x200084, 0x8042, {0x37: (0x1e, b"Ren\xe9"), 0x3ffd: (3, 1252), 0x0065: (0x1e, TARGET.encode())})
    s.add(0x2000a4, 0x8042, {0x37: "Calendar", 0x1a: "IPM.Appointment", 0x5d01: TARGET})
    s.add(0x2000c4, 0x8042, {0x37: "Unresolved", 0x0c1f: "/O=EX/OU=USERS/CN=SAM"})
    h = ("X-Test: " + "a" * 4900 + "\r\nFrom: Sam\r\n <" + TARGET + ">\r\n").encode("utf-16le")
    headers = s.tree([s.block(h[:8100]), s.block(h[8100:])], len(h))
    sl = s.block(pack("<BBH", 2, 0, 1).ljust(s.w, b"\0") + s.words(0x41f, headers, 0), True)
    si = s.block(pack("<BBH", 2, 1, 1).ljust(s.w, b"\0") + s.words(0x41f, sl), True)
    s.add(0x2000e4, 0x8062, {0x37: "Folded From", 0x7d: (0x1f, 0x41f)}, sub=si)
    s.add(0x200104, 0x8042, {0x37: "Direct", 0xc1f: TARGET})
    return s


def run(code, *args):
    result = subprocess.run([EXE, *args], capture_output=True, text=True, encoding="utf-8", timeout=10)
    assert result.returncode == code, (result.returncode, result.stdout, result.stderr)
    return result


def test(path):
    run(2)
    run(2, path, "not-an-address")
    run(1, path, TARGET)
    assert not path.exists()
    for ansi, permute in [(False, True), (False, False), (True, True), (True, False)]:
        data = mailbox(ansi, permute).finish()
        path.write_bytes(data)
        before = path.stat().st_mtime_ns
        path.chmod(stat.S_IREAD)
        try:
            hits = run(0, path, TARGET.lower())
            date = datetime.fromtimestamp(1704067200).strftime("%Y-%m-%d %H:%M:%S")
            assert hits.stdout.splitlines() == [
                "Date (local)\tFolder\tSubject",
                date + "\t\\Mail\\Inbox\\Café\tRésumé 1",
                "\t\\Mail\\Deleted Items\tOn behalf",
                "\t\\Mail\\Inbox\tSearch key",
                "\t\\Mail\\Inbox\tRené",
                "\t\\Mail\\Inbox\\Café\tFolded From",
                "\t\\Mail\\Inbox\tDirect",
            ], (hits.stdout, hits.stderr)
            assert "Checked 8 mail items. Found 6 matches. 1 without" in hits.stderr
            assert "0 matches" in run(0, path, "no@example.org").stderr
            assert path.stat().st_mtime_ns == before
            assert sha256(path.read_bytes()).digest() == sha256(data).digest()
        finally:
            path.chmod(stat.S_IREAD | stat.S_IWRITE)
    with path.open("r+b"):
        assert "Close Outlook" in run(1, path, TARGET).stderr
    alternate = Sample()
    alternate.add(0x200004, 0x8042, {0x37: "Header sender", 0x7d: "From: other@example.org\r\nSender: " + TARGET})
    alternate.add(0x200024, 0x8082, {0x37: "Display name", 0xc1f: "Sam <" + TARGET + ">"})
    alternate.add(0x200044, 0x8042, {0x37: "Reply-To only", 0x7d: "Reply-To: " + TARGET})
    path.write_bytes(alternate.finish())
    result = run(0, path, TARGET)
    assert "2 matches" in result.stderr and "Reply-To only" not in result.stdout
    assert "Header sender" in result.stdout and "Display name" in result.stdout
    alternate.add(0x80a2, 0x80a2, {0x3001: "Loop"})
    alternate.add(0x200064, 0x80a2, {0x37: "Cyclic folder", 0xc1f: TARGET})
    path.write_bytes(alternate.finish())
    result = run(3, path, TARGET)
    assert "circular folder" in result.stderr and "Cyclic folder" in result.stdout
    path.write_bytes(Sample(password=1).finish())
    assert "Password-protected" in run(1, path, TARGET).stderr
    testfile = mailbox(False, False)
    testfile.add(0x200124, 0x8042, {0xc1f: (0x1f, 0x7fe0)})
    path.write_bytes(testfile.finish())
    partial = run(3, path, TARGET)
    assert "Incomplete results" in partial.stderr and "Direct" in partial.stdout
    path.write_bytes(b"not a PST" * 100)
    assert "Not an Outlook PST" in run(1, path, TARGET).stderr
    path.write_bytes(data[:200])
    assert "Truncated" in run(1, path, TARGET).stderr


if __name__ == "__main__":
    with TemporaryDirectory() as directory:
        test(Path(directory) / "Test archive.pst")
    print("PstFind tests passed.")
