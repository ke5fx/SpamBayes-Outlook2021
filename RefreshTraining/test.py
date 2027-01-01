"""Black-box tests with synthetic protected profiles and PSTs. No Outlook instance."""
from base64 import b64encode
from io import BytesIO
from pathlib import Path
from struct import pack, unpack
from subprocess import run
from sys import argv, path
from tempfile import TemporaryDirectory
import stat

import win32crypt

ROOT = Path(__file__).resolve().parents[1]
path.insert(0, str(ROOT / "PstFind"))
from test import Sample

EXE = Path(argv[1]).resolve() if len(argv) > 1 else ROOT / "dist" / "RefreshTraining.exe"
SETTINGS = b"""<Settings xmlns="http://schemas.datacontract.org/2004/07/SpamBayes">
<GoodLimit>4</GoodLimit><MineReceived>true</MineReceived>
<SpamAt>90</SpamAt><SpamLimit>3</SpamLimit><UnsureAt>20</UnsureAt>
<Watch><Id>1</Id><Path>Inbox</Path><StoreId>Store</StoreId></Watch></Settings>"""


def key(number):
    return pack("<I", number) + b"\xff\x00"


def string(value):
    raw = value.encode()
    assert len(raw) < 128
    return bytes([len(raw)]) + raw


def record(rows, legacy=True):
    data = pack("<ii", 1, len(rows)) if legacy else pack("<iii?i", 2, 4, 3, False, len(rows))
    for number, spam, words in rows:
        data += string(b64encode(key(number)).decode()) + pack("<?i", spam, -1 if words is None else len(words))
        data += b"".join(map(string, words or []))
    blob = win32crypt.CryptProtectData(data, None, None, None, None, 0)
    return pack("<i", len(blob)) + blob


def read_snapshot(data, limits):
    result = {}
    source = BytesIO(data)
    more = True
    while more:
        size, = unpack("<i", source.read(4))
        buf = BytesIO(win32crypt.CryptUnprotectData(source.read(size), None, None, None, 0)[1])
        version, good, spam, more, count = unpack("<iii?i", buf.read(17))
        assert version == 2 and (good, spam) == limits

        def text():
            length = 0
            for shift in range(0, 35, 7):
                b = buf.read(1)[0]
                length |= (b & 127) << shift
                if b < 128:
                    return buf.read(length).decode()
            raise AssertionError("Bad string size")

        for _ in range(count):
            identifier = text()
            assert identifier not in result
            label, n = unpack("<?i", buf.read(5))
            result[identifier] = label, None if n == -1 else [text() for _ in range(n)]
        assert buf.read() == b""
    assert source.read() == b""
    return result


def pst(identifiers, ansi=False):
    sample = Sample(ansi=ansi, permute=True)
    for i, (number, sender) in enumerate(identifiers):
        properties = {0x1a: "IPM.Note", 0x300b: (0x0102, key(number))}
        if sender:
            header = ("Received: from mx.example ([192.0.2.7]) by smtp.example\r\n" +
                      "From: " + sender + "@example.org\r\nMessage-ID: <unique@id.example>")
            properties[0x7d] = (0x1e, header.encode()) if ansi else header
        sample.add(0x200004 + i * 32, 0x8082 if i % 2 else 0x8062, properties)
    return sample.finish()


def invoke(directory, *args, code=0):
    result = run([EXE, "--data-dir", directory, *args], capture_output=True, text=True,
                 encoding="utf-8", timeout=30)
    assert result.returncode == code, (result.stdout, result.stderr)
    return result.stdout + result.stderr


def test(directory):
    db, config = directory / "training.sb", directory / "settings.xml"
    primary, other = directory / "my mail.pst", directory / "other.pst"
    primary.write_bytes(pst([(1, "expired"), (2, "two"), (3, None), (4, "four"),
                             (6, "first"), (7, "seven"), (8, "new"), (100, "untrained")]))
    other.write_bytes(pst([(2, "two"), (6, "different"), (7, "seven")], True))
    invoke(directory, code=2)
    invoke(directory, primary, "--apply", code=1)
    assert not db.exists()
    original = record([(1, False, ["expired"]), (2, False, ["from:addr:old", "body", "attachment:.doc"]),
                       (3, False, ["missing-header"]), (4, True, ["wrong"]), (5, False, ["missing-mail"]),
                       (6, True, ["ambiguous"]), (7, True, ["subject:Test"]),
                       (8, True, ["content-type:text/html", "message-id:@old.example"])])
    original += record([(4, False, ["corrected"])])
    db.write_bytes(original)
    config.write_bytes(SETTINGS)
    lastgood = directory / "training.sb.lastgood"
    lastgood.write_bytes(b"keep")
    times = {f: (f.read_bytes(), f.stat().st_mtime_ns) for f in directory.iterdir()}
    preview = invoke(directory, primary, other)
    assert "Header clues will wait for at least 20" in preview
    assert ("Good - headers after refresh: 2 of 4 active (0 existing, 2 matched).\n"
            "  Not found: 1. No usable headers: 1. Conflicting copies: 0.") in preview
    assert ("Spam - headers after refresh: 2 of 3 active (1 existing, 1 matched).\n"
            "  Not found: 0. No usable headers: 0. Conflicting copies: 1.") in preview
    assert "Matched for update: 3" in preview and "Conflicting copies: 1" in preview
    assert "Not found: 1" in preview and "No usable headers: 1" in preview
    assert all(v == (f.read_bytes(), f.stat().st_mtime_ns) for f, v in times.items())
    with primary.open("r+b"):
        invoke(directory, primary, "--apply", code=1)
    with db.open("r+b"):
        invoke(directory, primary, "--apply", code=1)
    # The database can be read, but an existing handle denies replacement.
    with db.open("rb"):
        invoke(directory, primary, "--apply", code=1)
    assert db.read_bytes() == original and not list(directory.glob("*.tmp"))
    invoke(directory, primary, directory / "nonexistent.pst", "--apply", code=1)
    config.write_bytes(b"broken xml")
    invoke(directory, primary, "--apply", code=1)
    config.write_bytes(SETTINGS)
    assert db.read_bytes() == original
    db.write_bytes(original[:-1])
    invoke(directory, primary, "--apply", code=1)
    assert db.read_bytes() == original[:-1] and not list(directory.glob("*.bak"))
    db.write_bytes(original)
    primary.chmod(stat.S_IREAD)
    try:
        applied = invoke(directory, primary, other, "--apply")
        assert "Updated 3" in applied and "Good - headers after refresh: 2 of 4" in applied
        assert "Spam - headers after refresh: 2 of 3" in applied
    finally:
        primary.chmod(stat.S_IREAD | stat.S_IWRITE)
    backup, = directory.glob("*.bak")
    assert backup.read_bytes() == original and lastgood.read_bytes() == b"keep"
    assert config.read_bytes() == SETTINGS and not list(directory.glob("*.tmp"))
    for f in [primary, other]:
        assert times[f] == (f.read_bytes(), f.stat().st_mtime_ns)
    updated = db.read_bytes()
    assert b"example.org" not in updated
    rows = read_snapshot(updated, (4, 3))
    assert list(rows) == [b64encode(key(i)).decode() for i in (1, 2, 3, 5, 4, 6, 7, 8)]
    (a, b, c, d, e, f, g, h) = rows.values()
    assert a == (False, None) and c == (False, ["missing-header"]) and d == (False, ["missing-mail"])
    assert b[0] is False and "from:addr:two" in b[1] and "from:addr:old" not in b[1]
    assert b[1][-2:] == ["body", "attachment:.doc"] and "received:192.0.2" in b[1]
    assert e[0] is False and e[1][-1] == "corrected" and "wrong" not in e[1]
    assert f == (True, ["ambiguous"]) and g[0] is True and "from:addr:seven" in g[1]
    assert h == (True, ["content-type:text/html", "message-id:@old.example"])
    repeated = invoke(directory, other, primary, "--apply")
    assert "2 of 4 active (2 existing, 0 matched)" in repeated and "2 of 3 active (2 existing, 0 matched)" in repeated
    assert db.read_bytes() == updated and list(directory.glob("*.bak")) == [backup]


def test_large(directory):
    db = directory / "training.sb"
    primary = directory / "test.pst"
    primary.write_bytes(pst([(0, "archived"), (1, "spam"), (2002, "good")], True))
    db.write_bytes(record([(i, i % 2, ["word"]) for i in range(2003)]))
    invoke(directory, primary, "--apply")
    rows = read_snapshot(db.read_bytes(), (1000, 1000))
    assert len(rows) == 2003 and sum(words is None for label, words in rows.values()) == 3
    assert rows[b64encode(key(0)).decode()] == (False, None)
    words = rows[b64encode(key(2002)).decode()][1]
    assert "from:addr:good" in words and not any(w.startswith("received:") for w in words)
    # Reload a current-format database and update a different example.
    primary.write_bytes(pst([(2001, "more")]))
    invoke(directory, primary, "--apply")
    later = read_snapshot(db.read_bytes(), (1000, 1000))
    assert list(later) == list(rows) and len(list(directory.glob("*.bak"))) == 2
    assert "from:addr:more" in later[b64encode(key(2001)).decode()][1]
    assert later[b64encode(key(2002)).decode()][1] == words


def test_group_minimum(directory):
    db = directory / "training.sb"
    archive = directory / "empty.pst"
    archive.write_bytes(pst([]))
    rows = [(i, i % 2, ["message-id:invalid"]) for i in range(40)]
    db.write_bytes(record(rows[:-1]))
    assert "Header clues will wait for at least 20" in invoke(directory, archive)
    db.write_bytes(record(rows))
    assert "Header clues will contribute" in invoke(directory, archive)


if __name__ == "__main__":
    for scenario in (test, test_large, test_group_minimum):
        with TemporaryDirectory() as temp:
            scenario(Path(temp))
    print("RefreshTraining offline integration tests passed.")
