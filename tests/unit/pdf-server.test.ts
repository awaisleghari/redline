/**
 * Unit tests for pdf-container/server.py's security and streaming hardening:
 *   - safe XML parsing of .rels (UTF-16, numeric XML entities, DTD/ENTITY)
 *   - forged ZIP file_size zip-bomb protection and duplicate-entry rejection
 *   - pre-semaphore slot acquisition (refusing busy requests before reading body)
 *   - Transfer-Encoding: chunked request support with byte-cap enforcement
 */
import { execFileSync } from 'node:child_process';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';

const root = join(dirname(fileURLToPath(import.meta.url)), '..', '..');
const serverDir = join(root, 'pdf-container');

function runPy(script: string): string {
  return execFileSync('python3', ['-B', '-c', script], {
    cwd: serverDir,
    encoding: 'utf8',
    timeout: 30_000,
  });
}

describe('pdf-container/server.py keep_inside() security', () => {
  it('strips UTF-16LE and UTF-16BE encoded aFChunk relationships', () => {
    const out = runPy(`
import io, os, tempfile, zipfile, xml.etree.ElementTree as ET
import server

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
rels_xml = f'''<?xml version="1.0" encoding="UTF-16"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="{R}/styles" Target="styles.xml"/>
  <Relationship Id="rIdBad" Type="{R}/aFChunk" Target="/tmp/victim.txt" TargetMode="External"/>
</Relationships>'''

for enc in ("utf-16", "utf-16-le", "utf-16-be"):
    raw = rels_xml.encode(enc)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("word/styles.xml", b"<w:styles/>")
        z.writestr("word/_rels/document.xml.rels", raw)
    with tempfile.TemporaryDirectory() as d:
        src = os.path.join(d, "in.docx")
        dst = os.path.join(d, "out.docx")
        with open(src, "wb") as f:
            f.write(buf.getvalue())
        server.keep_inside_file(src, dst)
        out_bytes = open(dst, "rb").read()
    with zipfile.ZipFile(io.BytesIO(out_bytes)) as z:
        cleaned = z.read("word/_rels/document.xml.rels")
    root = ET.fromstring(cleaned)
    ids = [el.attrib.get("Id") for el in root]
    assert ids == ["rId1"], f"{enc}: unexpected ids {ids}, raw={cleaned!r}"
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });

  it('rejects UTF-16 encoded DOCTYPE/ENTITY declarations in .rels', () => {
    const out = runPy(`
import io, os, tempfile, zipfile
import server

dtd_xml = '''<?xml version="1.0" encoding="UTF-16"?>
<!DOCTYPE Relationships [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'''

for enc in ("utf-16", "utf-16-le", "utf-16-be"):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("word/_rels/document.xml.rels", dtd_xml.encode(enc))
    rejected = False
    with tempfile.TemporaryDirectory() as d:
        src = os.path.join(d, "in.docx")
        dst = os.path.join(d, "out.docx")
        with open(src, "wb") as f:
            f.write(buf.getvalue())
        try:
            server.keep_inside_file(src, dst)
        except RuntimeError:
            rejected = True
    assert rejected, f"{enc}: DOCTYPE was not rejected"
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });

  it('strips relationships disguised with numeric XML character entities (&#x61;FChunk, &#47;tmp, &#69;xternal)', () => {
    const out = runPy(`
import io, os, tempfile, zipfile, xml.etree.ElementTree as ET
import server

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
rels_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdOk" Type="{R}/styles" Target="styles.xml"/>
  <Relationship Id="rIdLink" Type="{R}/hyperlink" Target="https://example.com/" TargetMode="External"/>
  <Relationship Id="rIdHex" Type="{R}/&#x61;FChunk" Target="styles.xml"/>
  <Relationship Id="rIdDec" Type="{R}/&#97;FChunk" Target="styles.xml"/>
  <Relationship Id="rIdTarget" Type="{R}/image" Target="&#47;tmp&#47;victim.txt" TargetMode="&#69;xternal"/>
  <Relationship Id="rIdFileLink" Type="{R}/hyperlink" Target="file:///tmp/victim.txt" TargetMode="External"/>
</Relationships>'''

buf = io.BytesIO()
with zipfile.ZipFile(buf, "w") as z:
    z.writestr("word/styles.xml", b"<w:styles/>")
    z.writestr("word/_rels/document.xml.rels", rels_xml.encode("utf-8"))
with tempfile.TemporaryDirectory() as d:
    src = os.path.join(d, "in.docx")
    dst = os.path.join(d, "out.docx")
    with open(src, "wb") as f:
        f.write(buf.getvalue())
    server.keep_inside_file(src, dst)
    out_bytes = open(dst, "rb").read()
with zipfile.ZipFile(io.BytesIO(out_bytes)) as z:
    cleaned = z.read("word/_rels/document.xml.rels")
root = ET.fromstring(cleaned)
ids = [el.attrib.get("Id") for el in root]
assert ids == ["rIdOk", "rIdLink"], f"unexpected ids {ids}, raw={cleaned!r}"
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });

  it('aborts on a zip bomb whose ZIP header file_size is forged smaller than actual decompressed bytes or exceeds MAX_UNPACKED', () => {
    const out = runPy(`
import io, os, struct, tempfile, zipfile
import server

# 1. Build a real compressed zip containing 200 KB of 'A', then forge its reported file_size down to 10 bytes.
buf = io.BytesIO()
with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("word/document.xml", b"A" * (200 * 1024))
raw = bytearray(buf.getvalue())

orig_size = struct.pack("<I", 200 * 1024)
forged_size = struct.pack("<I", 10)
assert raw[22:26] == orig_size
raw[22:26] = forged_size
cd = raw.index(b"PK\\x01\\x02")
assert raw[cd + 24:cd + 28] == orig_size
raw[cd + 24:cd + 28] = forged_size

server.MAX_UNPACKED = 64 * 1024
with tempfile.TemporaryDirectory() as d:
    src = os.path.join(d, "bomb.docx")
    dst = os.path.join(d, "out.docx")
    with open(src, "wb") as f:
        f.write(raw)
    rejected_forged = False
    try:
        server.keep_inside_file(src, dst)
    except (RuntimeError, zipfile.BadZipFile):
        rejected_forged = True
    assert rejected_forged, "forged zip bomb was not rejected"

    # 2. Honest-header zip bomb exceeding MAX_UNPACKED is rejected cleanly.
    src2 = os.path.join(d, "big.docx")
    dst2 = os.path.join(d, "out2.docx")
    with open(src2, "wb") as f:
        f.write(buf.getvalue())
    rejected_big = False
    try:
        server.keep_inside_file(src2, dst2)
    except RuntimeError as exc:
        if "too large" in str(exc):
            rejected_big = True
    assert rejected_big, "oversized unpacked zip was not rejected"
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });

  it('rejects duplicate ZIP entry names (zip shadowing attack)', () => {
    const out = runPy(`
import io, os, tempfile, zipfile
import server

buf = io.BytesIO()
with zipfile.ZipFile(buf, "w") as z:
    z.writestr("word/document.xml", b"<w:document/>")
    z.writestr("word/document.xml", b"<w:document/>")
rejected = False
with tempfile.TemporaryDirectory() as d:
    src = os.path.join(d, "dup.docx")
    dst = os.path.join(d, "out.docx")
    with open(src, "wb") as f:
        f.write(buf.getvalue())
    try:
        server.keep_inside_file(src, dst)
    except RuntimeError:
        rejected = True
assert rejected, "duplicate ZIP entry was not rejected"
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });
});

describe('pdf-container/server.py HTTP concurrency and streaming', () => {
  it('acquires SLOTS before reading upload body so busy requests get 503 immediately without buffering', () => {
    const out = runPy(`
import socket, threading
import server

server.SLOT_WAIT_SECONDS = 0.2
srv = server.QuietServer(("127.0.0.1", 0), server.Handler)
port = srv.server_address[1]
t = threading.Thread(target=srv.serve_forever, daemon=True)
t.start()

# Exhaust both conversion slots so the next request must get 503 BEFORE reading the 10 MB body we never send.
assert server.SLOTS.acquire(blocking=False)
assert server.SLOTS.acquire(blocking=False)
try:
    s = socket.create_connection(("127.0.0.1", port), timeout=3)
    s.sendall(
        f"POST /convert HTTP/1.1\\r\\nHost: localhost\\r\\nContent-Type: {server.DOCX}\\r\\nContent-Length: 10000000\\r\\n\\r\\n".encode()
    )
    resp = s.recv(4096)
    s.close()
    assert resp.startswith(b"HTTP/1.1 503 "), f"expected 503 before body read, got {resp!r}"
finally:
    server.SLOTS.release()
    server.SLOTS.release()
    srv.shutdown()
    srv.server_close()
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });

  it('supports Transfer-Encoding: chunked uploads, rejecting non-PK with 400 and oversized streams with 413', () => {
    const out = runPy(`
import socket, threading
import server

server.MAX_BYTES = 1024
srv = server.QuietServer(("127.0.0.1", 0), server.Handler)
port = srv.server_address[1]
t = threading.Thread(target=srv.serve_forever, daemon=True)
t.start()
try:
    # 1. Chunked non-PK body -> 400
    s = socket.create_connection(("127.0.0.1", port), timeout=3)
    s.sendall(
        f"POST /convert HTTP/1.1\\r\\nHost: localhost\\r\\nContent-Type: {server.DOCX}\\r\\nTransfer-Encoding: chunked\\r\\n\\r\\n"
        "5\\r\\nhello\\r\\n0\\r\\n\\r\\n".encode()
    )
    resp1 = s.recv(4096)
    s.close()
    assert resp1.startswith(b"HTTP/1.1 400 "), f"expected 400 for non-PK chunked, got {resp1!r}"

    # 2. Chunked PK body exceeding MAX_BYTES (1024) -> 413
    s2 = socket.create_connection(("127.0.0.1", port), timeout=3)
    chunk1 = b"PK" + b"x" * 600
    chunk2 = b"y" * 600
    payload = (
        f"POST /convert HTTP/1.1\\r\\nHost: localhost\\r\\nContent-Type: {server.DOCX}\\r\\nTransfer-Encoding: chunked\\r\\n\\r\\n".encode()
        + f"{len(chunk1):x}\\r\\n".encode() + chunk1 + b"\\r\\n"
        + f"{len(chunk2):x}\\r\\n".encode() + chunk2 + b"\\r\\n0\\r\\n\\r\\n"
    )
    s2.sendall(payload)
    resp2 = s2.recv(4096)
    s2.close()
    assert resp2.startswith(b"HTTP/1.1 413 "), f"expected 413 for oversized chunked, got {resp2!r}"
finally:
    srv.shutdown()
    srv.server_close()
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });

  it('strips relationships with whitespace-padded Type or TargetMode and drops unknown TargetMode values', () => {
    const out = runPy(`
import io, os, tempfile, zipfile, xml.etree.ElementTree as ET
import server

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
rels_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdOk" Type="{R}/styles" Target="styles.xml"/>
  <Relationship Id="rIdSpacedType" Type="{R}/aFChunk " Target="styles.xml"/>
  <Relationship Id="rIdSpacedMode" Type="{R}/header" Target="/tmp/victim.xml" TargetMode=" External "/>
  <Relationship Id="rIdWeirdMode" Type="{R}/header" Target="styles.xml" TargetMode="Bogus"/>
  <Relationship Id="rIdSpacedLink" Type="{R}/hyperlink" Target="https://example.com/" TargetMode=" External "/>
</Relationships>'''

buf = io.BytesIO()
with zipfile.ZipFile(buf, "w") as z:
    z.writestr("word/styles.xml", b"<w:styles/>")
    z.writestr("tmp/victim.xml", b"<x/>")
    z.writestr("word/_rels/document.xml.rels", rels_xml.encode("utf-8"))
with tempfile.TemporaryDirectory() as d:
    src = os.path.join(d, "in.docx")
    dst = os.path.join(d, "out.docx")
    with open(src, "wb") as f:
        f.write(buf.getvalue())
    server.keep_inside_file(src, dst)
    out_bytes = open(dst, "rb").read()
with zipfile.ZipFile(io.BytesIO(out_bytes)) as z:
    cleaned = z.read("word/_rels/document.xml.rels")
root = ET.fromstring(cleaned)
items = [(el.attrib.get("Id"), el.attrib.get("TargetMode")) for el in root]
assert items == [("rIdOk", None), ("rIdSpacedLink", "External")], f"unexpected items {items}, raw={cleaned!r}"
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });

  it('rejects chunked framing abuse (non-RFC hex, huge declared chunk, truncated trailers, unbounded trailers) and duplicate/non-digit Content-Length', () => {
    const out = runPy(`
import socket, threading
import server

server.MAX_BYTES = 1024
srv = server.QuietServer(("127.0.0.1", 0), server.Handler)
port = srv.server_address[1]
t = threading.Thread(target=srv.serve_forever, daemon=True)
t.start()

def send(raw: bytes) -> bytes:
    s = socket.create_connection(("127.0.0.1", port), timeout=3)
    s.sendall(raw)
    s.shutdown(socket.SHUT_WR)
    chunks = []
    while True:
        data = s.recv(4096)
        if not data:
            break
        chunks.append(data)
    s.close()
    return b"".join(chunks)

try:
    hdr_chunked = f"POST /convert HTTP/1.1\\r\\nHost: localhost\\r\\nContent-Type: {server.DOCX}\\r\\nTransfer-Encoding: chunked\\r\\n\\r\\n".encode()

    # 1. Non-RFC hex chunk size (0x4) -> 400
    r = send(hdr_chunked + b"0x4\\r\\nPK\\x03\\x04\\r\\n0\\r\\n\\r\\n")
    assert r.startswith(b"HTTP/1.1 400 "), f"non-RFC hex: {r!r}"

    # 2. Declared chunk larger than MAX_BYTES -> 413 immediately without needing the body bytes
    r = send(hdr_chunked + b"ffffff\\r\\n")
    assert r.startswith(b"HTTP/1.1 413 "), f"huge declared chunk: {r!r}"

    # 3. Truncated EOF after 0\\r\\n (missing terminating blank line) -> 400
    r = send(hdr_chunked + b"4\\r\\nPK\\x03\\x04\\r\\n0\\r\\n")
    assert r.startswith(b"HTTP/1.1 400 "), f"truncated trailers: {r!r}"

    # 4. Unbounded trailer flood (100 trailer lines) -> 400
    trailers = b"X-Pad: y\\r\\n" * 100
    r = send(hdr_chunked + b"4\\r\\nPK\\x03\\x04\\r\\n0\\r\\n" + trailers + b"\\r\\n")
    assert r.startswith(b"HTTP/1.1 400 "), f"trailer flood: {r!r}"

    # 5. Duplicate Content-Length headers -> 400
    r = send(f"POST /convert HTTP/1.1\\r\\nHost: localhost\\r\\nContent-Type: {server.DOCX}\\r\\nContent-Length: 4\\r\\nContent-Length: 4\\r\\n\\r\\nPK\\x03\\x04".encode())
    assert r.startswith(b"HTTP/1.1 400 "), f"duplicate CL: {r!r}"

    # 6. Non-ASCII-digit Content-Length (+4 or 1_0) -> 400
    r = send(f"POST /convert HTTP/1.1\\r\\nHost: localhost\\r\\nContent-Type: {server.DOCX}\\r\\nContent-Length: +4\\r\\n\\r\\nPK\\x03\\x04".encode())
    assert r.startswith(b"HTTP/1.1 400 "), f"signed CL: {r!r}"
finally:
    srv.shutdown()
    srv.server_close()
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });

  it('enforces a total upload deadline so a slow-drip client cannot pin a conversion slot indefinitely', () => {
    const out = runPy(`
import socket, threading, time
import server

server.UPLOAD_TIMEOUT_SECONDS = 0.4
server.SOCKET_TIMEOUT_SECONDS = 5.0
srv = server.QuietServer(("127.0.0.1", 0), server.Handler)
port = srv.server_address[1]
t = threading.Thread(target=srv.serve_forever, daemon=True)
t.start()
try:
    started = time.monotonic()
    s = socket.create_connection(("127.0.0.1", port), timeout=3)
    s.sendall(f"POST /convert HTTP/1.1\\r\\nHost: localhost\\r\\nContent-Type: {server.DOCX}\\r\\nContent-Length: 1000\\r\\n\\r\\nPK".encode())
    # Trickle 1 byte every 0.1s (well below SOCKET_TIMEOUT_SECONDS=5s, but exceeding UPLOAD_TIMEOUT_SECONDS=0.4s).
    for _ in range(15):
        time.sleep(0.1)
        try:
            s.sendall(b"x")
        except OSError:
            break
    # Wait for server to close connection cleanly after upload deadline.
    s.settimeout(2)
    try:
        while s.recv(4096):
            pass
    except OSError:
        pass
    elapsed = time.monotonic() - started
    s.close()
    assert elapsed < 2.0, f"slow-drip upload was not cut off by total deadline (elapsed={elapsed:.2f}s)"
finally:
    srv.shutdown()
    srv.server_close()
print("OK")
`);
    expect(out.trim()).toBe('OK');
  });
});
