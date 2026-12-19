"""The differential download against packages laid out the way makeappx lays them out.

    python3 -m unittest discover -s tests -v

The real thing was checked against Store packages (1.4 GB, and 4.5 GB in
zip64): byte-identical, and the catalog's SHA-256.  These pin
the same rules on packages small enough to build here: every entry with a data
descriptor, every block deflated on its own, the block map beside them.
"""

import base64
import hashlib
import http.server
import importlib.util
import io
import os
import pathlib
import random
import struct
import tempfile
import threading
import unittest
import zlib

HERE = pathlib.Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("ms_store_download", str(HERE.parent / "ms_store_download.py"))
md = importlib.util.module_from_spec(spec)
spec.loader.exec_module(md)

BLOCK = md._BLOCK
EXE_FROM = "App/Binaries/App.exe"
EXE_TO = "App/Binaries/App-Renamed.exe"


def b64sha(data):
    return base64.b64encode(hashlib.sha256(data).digest()).decode()


def make_package(files, zip64=False):
    """An MSIX as makeappx writes one: files is [(name, data, method)]."""
    out = bytearray()
    central = []
    blockmap = ['<?xml version="1.0" encoding="UTF-8"?>'
                '<BlockMap xmlns="http://schemas.microsoft.com/appx/2010/blockmap" '
                'HashMethod="http://www.w3.org/2001/04/xmlenc#sha256">']

    def add(name, data, method, descriptor=True, in_map=True):
        raw = name.encode()
        if method == 8:
            pieces = [md._deflate_block(data[i:i + BLOCK]) for i in range(0, len(data), BLOCK)]
            body = b"".join(pieces) + md._DEFLATE_END
        else:
            pieces, body = None, data
        crc = zlib.crc32(data)
        flag = 8 if descriptor else 0
        offset = len(out)
        out.extend(struct.pack("<IHHHHHIIIHH", 0x04034B50, 45, flag, method, 0x5D88, 0x33DB,
                               0 if descriptor else crc, 0 if descriptor else len(body),
                               0 if descriptor else len(data), len(raw), 0) + raw)
        out.extend(body)
        if descriptor:
            out.extend(struct.pack("<IIQQ", 0x08074B50, crc, len(body), len(data)))
        central.append((raw, flag, method, crc, len(body), len(data), offset))
        if in_map:
            blocks = "".join(
                '<Block Hash="%s"%s/>' % (b64sha(data[i:i + BLOCK]),
                                          ' Size="%d"' % len(pieces[k]) if pieces else "")
                for k, i in enumerate(range(0, len(data), BLOCK)))
            blockmap.append('<File Name="%s" Size="%d" LfhSize="%d">%s</File>'
                            % (name.replace("/", "\\"), len(data), 30 + len(raw), blocks))

    for name, data, method in files:
        add(name, data, method)
    blockmap.append("</BlockMap>")
    bm = "".join(blockmap).encode()
    add("AppxBlockMap.xml", bm, 8, in_map=False)
    add("AppxSignature.p7x", os.urandom(3000), 8, descriptor=False, in_map=False)

    cd_off = len(out)
    for raw, flag, method, crc, csize, usize, offset in central:
        extra = b""
        if zip64:
            extra = struct.pack("<HHQQQ", 1, 24, usize, csize, offset)
            usize = csize = offset = 0xFFFFFFFF
        out.extend(struct.pack("<IHHHHHHIIIHHHHHII", 0x02014B50, 45, 45, flag, method, 0x5D88,
                               0x33DB, crc, csize, usize, len(raw), len(extra), 0, 0, 0, 0, offset)
                   + raw + extra)
    cd_size = len(out) - cd_off
    if zip64:
        rec = len(out)
        out.extend(struct.pack("<IQHHIIQQQQ", 0x06064B50, 44, 45, 45, 0, 0,
                               len(central), len(central), cd_size, cd_off))
        out.extend(struct.pack("<IIQI", 0x07064B50, 0, rec, 1))
        out.extend(struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, 0xFFFF, 0xFFFF,
                               0xFFFFFFFF, 0xFFFFFFFF, 0))
    else:
        out.extend(struct.pack("<IHHHHIIH", 0x06054B50, 0, 0, len(central), len(central),
                               cd_size, cd_off, 0))
    return bytes(out), bm


def install(root, files, blockmap):
    """A game directory as the updater leaves one: unpacked flat, exe renamed."""
    for name, data, _method in files:
        p = root / (EXE_TO if name == EXE_FROM else name)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(data)
    (root / "AppxBlockMap.xml").write_bytes(blockmap)


class FileRange:
    def __init__(self, data):
        self.data, self.size, self.fetched, self.requests = data, len(data), 0, 0

    def read(self, a, b, sink):
        self.requests += 1
        self.fetched += b - a
        sink(self.data[a:b])

    def get(self, a, b):
        out = []
        self.read(a, b, out.append)
        return b"".join(out)

    def close(self):
        pass


def rnd(n, seed):
    return random.Random(seed).randbytes(n)


def text(n, seed):
    """Compressible, unlike rnd(): deflate has something to do."""
    r = random.Random(seed)
    words = [bytes(r.choice(b"abcdefghij") for _ in range(r.randint(2, 9))) for _ in range(300)]
    out = bytearray()
    while len(out) < n:
        out += r.choice(words) + b" "
    return bytes(out[:n])


class Delta(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = pathlib.Path(self.tmp.name)
        self.game = self.root / "game"
        self.part = self.root / "new.msix.part"
        pak = rnd(40 * BLOCK + 123, 1)
        self.old = [
            ("Assets/logo.png", rnd(5000, 2), 0),
            ("App/Content/data.pak", pak, 0),
            (EXE_FROM, text(9 * BLOCK + 77, 3), 8),
            ("Engine/notes.txt", text(3 * BLOCK, 4), 8),
            ("AppxManifest.xml", b"<Package>old</Package>", 8),
        ]
        changed = bytearray(pak)
        changed[5 * BLOCK:5 * BLOCK + 10] = b"0123456789"
        changed[30 * BLOCK + 7] ^= 0xFF
        exe = bytearray(self.old[2][1])
        exe[2 * BLOCK:2 * BLOCK + 4] = b"exe!"
        self.new = [
            ("Assets/logo.png", self.old[0][1], 0),
            ("App/Content/data.pak", bytes(changed), 0),
            (EXE_FROM, bytes(exe), 8),
            ("Engine/notes.txt", self.old[3][1], 8),
            ("Engine/empty.ini", b"", 8),
            ("New/file.bin", rnd(2 * BLOCK, 5), 0),
            ("AppxManifest.xml", b"<Package>new</Package>", 8),
        ]
        _, old_bm = make_package(self.old)
        install(self.game, self.old, old_bm)
        self.logs = []

    def tearDown(self):
        self.tmp.cleanup()

    def build(self, package, src=None):
        src = src or FileRange(package)
        fetched, size, digest = md._build(src, str(self.part), str(self.game), {EXE_FROM: EXE_TO},
                                          None, self.logs.append)
        self.assertEqual(self.part.read_bytes(), package)
        self.assertEqual(digest, b64sha(package))
        self.assertEqual(size, len(package))
        return src

    def test_reuses_what_the_game_has(self):
        package, _ = make_package(self.new)
        src = self.build(package)
        # Changed: two pak blocks, one exe block, the new file, the manifest,
        # the footprint files and the central directory -- not the rest.
        self.assertLess(src.fetched, 8 * BLOCK)
        self.assertLess(src.fetched, len(package) / 5)

    def test_zip64(self):
        package, _ = make_package(self.new, zip64=True)
        src = self.build(package)
        self.assertLess(src.fetched, len(package) / 5)

    def test_a_zlib_that_compresses_differently(self):
        package, _ = make_package(self.new)
        real = md._deflate_block
        md._deflate_block = lambda data: real(data) + b"\x00"
        try:
            src = self.build(package)
        finally:
            md._deflate_block = real
        self.assertTrue(any("zlib" in line for line in self.logs))
        # Deflated blocks come over the network; stored ones are still made here.
        self.assertLess(src.fetched, len(package) * 2 / 3)

    def test_an_installed_file_changed_since(self):
        exe = self.game / EXE_TO
        data = bytearray(exe.read_bytes())
        data[7 * BLOCK] ^= 1
        exe.write_bytes(bytes(data))
        package, _ = make_package(self.new)
        self.build(package)

    def test_an_installed_file_missing(self):
        (self.game / "App/Content/data.pak").unlink()
        package, _ = make_package(self.new)
        src = self.build(package)
        self.assertGreater(src.fetched, 40 * BLOCK)

    def test_resumes_a_part_left_behind(self):
        package, _ = make_package(self.new)
        for cut in (1, 30 * BLOCK + 5, len(package) - 10):
            self.part.write_bytes(package[:cut])
            self.build(package)

    def test_a_game_with_no_block_map(self):
        (self.game / "AppxBlockMap.xml").unlink()
        package, _ = make_package(self.new)
        with self.assertRaises(OSError):
            md._build(FileRange(package), str(self.part), str(self.game), {}, None, lambda line: None)

    def test_progress_can_stop_it(self):
        package, _ = make_package(self.new)

        class Stop(Exception):
            pass

        def progress(fetched, to_fetch):
            if fetched > to_fetch / 2:
                raise Stop()
        with self.assertRaises(Stop):
            md._build(FileRange(package), str(self.part), str(self.game), {EXE_FROM: EXE_TO}, progress,
                      lambda line: None)
        self.assertEqual(package[:self.part.stat().st_size], self.part.read_bytes())
        self.build(package)

    def test_a_failed_build_keeps_none_of_what_it_deflated(self):
        package, _ = make_package(self.new)
        first_deflated = package.index(EXE_FROM.encode()) - 30
        new_file = package.index(b"New/file.bin") - 30

        class Broken(FileRange):
            def read(self, a, b, sink):
                if new_file <= a < new_file + 2 * BLOCK:
                    raise md.StoreError("network down")
                super().read(a, b, sink)

            def get(self, a, b):
                out = []
                FileRange.read(self, a, b, out.append)
                return b"".join(out)

        with self.assertRaises(md.StoreError):
            md._build(Broken(package), str(self.part), str(self.game), {EXE_FROM: EXE_TO}, None,
                      lambda line: None)
        self.assertLessEqual(self.part.stat().st_size, first_deflated + 30 + len(EXE_FROM) + BLOCK)
        self.assertEqual(package[:self.part.stat().st_size], self.part.read_bytes())
        self.build(package)

    def test_an_installed_file_unreadable(self):
        package, _ = make_package(self.new)
        real = os.pread

        def pread(fd, n, off):
            if n == BLOCK:
                raise OSError(5, "Input/output error")
            return real(fd, n, off)
        os.pread = pread
        try:
            src = self.build(package)
        finally:
            os.pread = real
        self.assertGreater(src.fetched, 40 * BLOCK)


class Moved(unittest.TestCase):
    """The chunk index: data that moved, which block hashes cannot find."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = pathlib.Path(self.tmp.name)
        self.game = self.root / "game"
        self.part = self.root / "new.msix.part"
        pak = rnd(60 * BLOCK, 11)
        # Random, like compiled code and Oodle data: text() has no anchors.
        old = [("Paks/pak.pak", pak, 0), ("Bin/game.dll", rnd(20 * BLOCK, 12), 8)]
        _, old_bm = make_package(old)
        install(self.game, old, old_bm)
        # A few bytes in near the front: every block after them moves.
        new_pak = pak[:3 * BLOCK] + b"inserted" + pak[3 * BLOCK:40 * BLOCK] + rnd(1000, 13) + pak[40 * BLOCK:]
        dll = old[1][1]
        new_dll = dll[:BLOCK + 5] + b"!" + dll[BLOCK + 5:]
        self.package, _ = make_package([("Paks/pak.pak", new_pak, 0), ("Bin/game.dll", new_dll, 8)])
        self.pkg_path = self.root / "new.msix"
        self.pkg_path.write_bytes(self.package)
        md.write_index(self.pkg_path)
        self.index = md.read_index((self.root / "new.msix.idx").read_bytes())
        self.logs = []

    def tearDown(self):
        self.tmp.cleanup()

    def build(self, index):
        src = FileRange(self.package)
        _, _, digest = md._build(src, str(self.part), str(self.game), {}, None, self.logs.append, index)
        self.assertEqual(self.part.read_bytes(), self.package)
        self.assertEqual(digest, b64sha(self.package))
        self.part.unlink()
        return src.fetched

    def test_finds_what_moved(self):
        without = self.build(None)
        with_index = self.build(self.index)
        self.assertGreater(without, 55 * BLOCK)
        # The blocks around the two edits, and the footprint.
        self.assertLess(with_index, 8 * BLOCK)

    def test_round_trip(self):
        self.assertEqual(self.index["sha256"], b64sha(self.package))
        self.assertEqual(self.index["size"], len(self.package))
        self.assertEqual(set(self.index["files"]), {"Paks/pak.pak", "Bin/game.dll"})
        for name, (size, chunks) in self.index["files"].items():
            self.assertEqual(sum(ln for _, ln, _ in chunks), size)
            self.assertTrue(all(ln <= md._CHUNKING["max"] for _, ln, _ in chunks))

    def test_an_index_for_another_package(self):
        self.index["size"] += 1
        self.build(self.index)
        self.assertTrue(any("another package" in line for line in self.logs))

    def test_a_wrong_hash_in_the_index(self):
        size, chunks = self.index["files"]["Paks/pak.pak"]
        off, ln, _ = chunks[20]
        chunks[20] = (off, ln, b"\0" * 8)
        # Some blocks are fetched, not wrongly made: still the exact package.
        self.build(self.index)

    def test_garbage(self):
        for data in (b"", b"MSIXIDX1", b"MSIXIDX1" + zlib.compress(b"\xff" * 10), os.urandom(100)):
            with self.assertRaises(md.StoreError):
                md.read_index(data)
        data = (self.root / "new.msix.idx").read_bytes()
        raw = zlib.decompress(data[8:])
        with self.assertRaises(md.StoreError):
            md.read_index(data[:8] + zlib.compress(raw[:-5]))

    def test_chunks_resynchronise(self):
        data = rnd(2 << 20, 14)
        a = {d for _, _, d in md._chunks(io.BytesIO(data), md._CHUNKING)}
        b = list(md._chunks(io.BytesIO(b"xyz" + data), md._CHUNKING))
        self.assertGreater(sum(ln for _, ln, d in b if d in a), len(data) - 2 * md._CHUNKING["max"])

    def test_chunks_across_reads(self):
        data = rnd(3 << 20, 15)
        whole = list(md._chunks(io.BytesIO(data), md._CHUNKING))
        window = md._WINDOW
        md._WINDOW = 100000
        try:
            self.assertEqual(list(md._chunks(io.BytesIO(data), md._CHUNKING)), whole)
        finally:
            md._WINDOW = window


class FetchIndex(unittest.TestCase):
    """Where the index comes from, and when not to use it."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = pathlib.Path(self.tmp.name)
        package, _ = make_package([("a.bin", rnd(4 * BLOCK, 21), 0)])
        self.pkg = self.root / "Pkg_1.0.0.0_x64.msix"
        self.pkg.write_bytes(package)
        self.digest = b64sha(package)
        (self.root / "idx").mkdir()
        md.write_index(self.pkg, self.root / "idx" / (self.pkg.name + ".idx"))
        self.logs = []

    def tearDown(self):
        self.tmp.cleanup()

    def fetch(self, source, digest=None):
        return md.fetch_index(source, self.pkg.name, digest or self.digest, self.logs.append)

    def test_from_a_directory(self):
        self.assertEqual(self.fetch(str(self.root / "idx"))["sha256"], self.digest)

    def test_for_another_package(self):
        self.assertIsNone(self.fetch(str(self.root / "idx"), b64sha(b"other")))

    def test_missing(self):
        self.assertIsNone(self.fetch(str(self.root / "nowhere")))
        self.assertEqual(len(self.logs), 1)

    def test_a_bad_url(self):
        self.assertIsNone(self.fetch("http://[bad"))


class Download(unittest.TestCase):
    """download_package(installed=...) against a server that redirects and honours Range."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = pathlib.Path(self.tmp.name)
        files = [("a.bin", rnd(10 * BLOCK, 7), 0), ("b.txt", text(4 * BLOCK, 8), 8)]
        _, old_bm = make_package(files)
        self.game = self.root / "game"
        install(self.game, files, old_bm)
        files[0] = ("a.bin", files[0][1][:BLOCK] + b"x" * BLOCK + files[0][1][2 * BLOCK:], 0)
        self.package, _ = make_package(files)
        package = self.package
        served = self.served = [0]

        class Handler(http.server.BaseHTTPRequestHandler):
            protocol_version = "HTTP/1.1"

            def do_GET(self):
                if self.path == "/start":
                    self.send_response(302)
                    self.send_header("Location", "/pkg.msix")
                    self.send_header("Content-Length", "0")
                    self.end_headers()
                    return
                rng = self.headers["Range"]
                if rng:
                    a, b = rng.split("=")[1].split("-")
                    a, b = int(a), min(int(b or len(package) - 1), len(package) - 1)
                    self.send_response(206)
                    self.send_header("Content-Range", "bytes %d-%d/%d" % (a, b, len(package)))
                else:
                    a, b = 0, len(package) - 1
                    self.send_response(200)
                self.send_header("Content-Length", str(b - a + 1))
                self.end_headers()
                self.wfile.write(package[a:b + 1])
                served[0] += b - a + 1

            def log_message(self, *a):
                pass

        self.server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.pkg = {"FileName": "pkg.msix", "Digest": b64sha(package),
                    "Url": "http://127.0.0.1:%d/start" % self.server.server_address[1]}
        self.logs = []

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join()
        self.tmp.cleanup()

    def download(self, **kw):
        kw.setdefault("installed", self.game)
        dest = md.download_package(self.pkg, self.root / "out", log=self.logs.append, **kw)
        self.assertEqual(dest.read_bytes(), self.package)
        return dest

    def test_only_what_changed(self):
        self.download()
        self.assertLess(self.served[0], len(self.package) / 2)

    def test_whole_without_a_block_map(self):
        (self.game / "AppxBlockMap.xml").unlink()
        self.download()
        self.assertGreaterEqual(self.served[0], len(self.package))

    def test_whole_without_a_digest(self):
        del self.pkg["Digest"]
        self.download()
        self.assertGreaterEqual(self.served[0], len(self.package))

    def test_whole_when_the_build_does_not_match(self):
        self.pkg["Digest"] = b64sha(b"other")
        with self.assertRaises(md.StoreError):
            self.download()
        self.assertTrue(any("does not match" in line for line in self.logs))
        self.assertFalse((self.root / "out" / "pkg.msix.part").exists())

    def test_whole_when_the_build_fails(self):
        real = md._plan

        def plan(*a, **kw):
            raise ValueError("unexpected")
        md._plan = plan
        try:
            self.download()
        finally:
            md._plan = real
        self.assertTrue(any("ValueError" in line for line in self.logs))

    def test_a_progress_callback_can_stop_it(self):
        class Stop(Exception):
            pass

        def progress(done, total):
            raise Stop()
        with self.assertRaises(Stop):
            self.download(progress_callback=progress)

    def test_with_an_index(self):
        (self.root / "idx").mkdir()
        (self.root / "pkg.msix").write_bytes(self.package)
        md.write_index(self.root / "pkg.msix", self.root / "idx" / "pkg.msix.idx")
        self.download(index_source=str(self.root / "idx"))
        self.assertTrue(any("chunk index found" in line for line in self.logs))


if __name__ == "__main__":
    unittest.main()
