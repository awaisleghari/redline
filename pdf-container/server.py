"""
PDF converter: POST a .docx to /convert, get the PDF back.
GET /state reports three counts (see state()) so that "it keeps nothing" can be
checked on the running service from outside.

Privacy rules (PLAN.md, "PDF step and privacy"):
  - each request works in its own temporary folder, which is deleted before the
    reply is sent, whether the conversion worked or not;
  - nothing is logged: no file names, no contents, no sizes, no request lines;
  - the file is never given a name derived from the request.
"""
import io
import os
import posixpath
import shutil
import signal
import socket
import subprocess
import tempfile
import threading
import time
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import unquote
from xml.parsers import expat
from xml.sax.saxutils import quoteattr

MAX_BYTES = 30 * 1024 * 1024      # a little above the page's 25 MB upload limit
TIMEOUT_SECONDS = float(os.environ.get("CONVERT_TIMEOUT_SECONDS", "120"))
SLOT_WAIT_SECONDS = 60.0
SOCKET_TIMEOUT_SECONDS = 30.0
UPLOAD_TIMEOUT_SECONDS = 60.0
MAX_CONNECTIONS = 16
CHUNK_SIZE = 64 * 1024
MAX_CHUNK_LINE = 4096
MAX_TRAILER_LINES = 64
HEX_BYTES = frozenset(b"0123456789abcdefABCDEF")

# Which program converts: OnlyOffice's converter (the default) or LibreOffice. Both are installed; this one
# setting chooses. Owner's decision, 2 December 2026, after both were run on 86 real contracts: OnlyOffice, with
# LibreOffice kept ready. To go back: set CONVERTER=libreoffice for the container (wrangler.jsonc, and here).
CONVERTER = os.environ.get("CONVERTER", "onlyoffice").strip().lower()
if CONVERTER not in ("onlyoffice", "libreoffice"):
    raise SystemExit("CONVERTER must be onlyoffice or libreoffice")
X2T = "/var/www/onlyoffice/documentserver/server/FileConverter/bin/x2t"
# The names the converting programs run under, for the count in GET /state.
OFFICE_PROCESSES = (b"soffice", b"x2t")

# LibreOffice settings written into each request's throwaway profile: never
# update links, and never load a linked picture or file from anywhere (a
# document must not be able to pull a file from this machine, or from the
# internet, into its PDF). OnlyOffice's converter is held to the same rule by
# keep_inside_file(), below.
PROFILE_SETTINGS = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Field" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Chart" oor:op="fuse"><value>false</value></prop></item>
</oor:items>
"""
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
# Converting is heavy; convert at most two documents at a time.
SLOTS = threading.BoundedSemaphore(2)

# For GET /state: every folder this account can write to, found by looking (not
# assumed) when the server starts, and what was in them then, so that only what
# has appeared since is counted.
# Kinds of mount that are live views of the running system (its processes and
# their open connections, kernel settings, terminals) and cannot keep a file.
# Deliberately short: anything else, whatever it is called, is searched.
SYSTEM_VIEWS = {"proc", "sysfs", "devpts"}


def mounts() -> list:
    """(mount point, kind) for everything mounted. A hosting platform may mount a second process list anywhere (Cloudflare does)."""
    found = []
    try:
        with open("/proc/self/mounts", encoding="utf-8") as handle:
            for line in handle:
                parts = line.split()
                if len(parts) >= 3:
                    found.append((parts[1].replace("\\040", " "), parts[2]))
    except OSError:
        pass
    return found


MOUNTS = mounts()
VIEWS = {"/proc", "/sys"} | {point for point, kind in MOUNTS if kind in SYSTEM_VIEWS}


def writable_roots() -> list:
    roots = []

    def search(top: str) -> None:
        for folder, folders, _files in os.walk(top):
            folders[:] = [name for name in folders if os.path.join(folder, name) not in VIEWS]
            if os.access(folder, os.W_OK):
                if not any(folder == root or folder.startswith(root.rstrip("/") + "/") for root in roots):
                    roots.append(folder)
                folders[:] = []  # everything beneath is walked by scratch_paths()

    search("/")
    # A real file system mounted inside a system view (which the search above steps over) is searched too.
    for point, kind in MOUNTS:
        if kind not in SYSTEM_VIEWS and any(point.startswith(view.rstrip("/") + "/") for view in VIEWS):
            search(point)
    return roots


SCRATCH = writable_roots()
ATTEMPTS = 0
ATTEMPTS_LOCK = threading.Lock()
ACTIVE_FOLDERS = set()


def scratch_paths() -> dict:
    """Everything in the writable folders: each path, with a file's size and time of last change."""
    found = {}
    for root in SCRATCH:
        for folder, folders, files in os.walk(root):
            folders[:] = [name for name in folders if os.path.join(folder, name) not in VIEWS]
            for name in folders:
                found[os.path.join(folder, name)] = None
            for name in files:
                path = os.path.join(folder, name)
                try:
                    info = os.lstat(path)
                    found[path] = (info.st_size, info.st_mtime_ns)
                except OSError:
                    found[path] = None
    return found


def shared_memory() -> int:
    """Blocks of shared memory in existence: a place to keep data that is not a file."""
    try:
        with open("/proc/sysvipc/shm", encoding="utf-8") as handle:
            return max(0, len(handle.readlines()) - 1)
    except OSError:
        return 0


BASELINE = scratch_paths()
BASELINE_MEMORY = shared_memory()


def held(now: dict = None) -> set:
    """Paths that have appeared, or files whose content has changed, since the server started."""
    now = scratch_paths() if now is None else now
    return {path for path, signature in now.items() if path not in BASELINE or BASELINE[path] != signature}


def state() -> str:
    """
    Three numbers and nothing else: how many conversions this copy of the
    converter has attempted since it started, how many files or folders it is
    holding that were not there when it started (or whose content has changed
    since; shared memory counts too), and how many converter
    processes (OnlyOffice's or LibreOffice's) are running. Between conversions the last two must be 0. No name,
    size or content of anything is reported.
    """
    office = 0
    for entry in os.listdir("/proc"):
        if entry.isdigit():
            try:
                with open(f"/proc/{entry}/cmdline", "rb") as handle:
                    command = handle.read()
                    office += any(name in command for name in OFFICE_PROCESSES)
            except OSError:
                pass
    files = len(held()) + max(0, shared_memory() - BASELINE_MEMORY)
    return f"conversions={ATTEMPTS} files={files} office_processes={office}"


# What had already appeared, since the server started, at the moment the first
# conversion began (None until then): it tells files a conversion left behind
# apart from files the hosting platform put there while starting the machine.
BEFORE_FIRST = None


def state_detail() -> str:
    """Where the counted files are: a count per writable system folder. Still no names of files."""
    new = held()
    where = ",".join(f"{root}:{sum(1 for path in new if path.startswith(root.rstrip('/') + '/'))}" for root in SCRATCH)
    before = "none" if BEFORE_FIRST is None else len(BEFORE_FIRST)
    lasting = len(new - (BEFORE_FIRST or set()))
    return f"before_first={before} since_first={lasting} where={where}"


# For OnlyOffice's converter. LibreOffice is told by its settings (above) never to load a linked file. OnlyOffice's
# converter has no such setting, and reads whatever a document's relationships point at: a picture or an imported
# chunk whose target is a path on this machine would be read and printed in the PDF (found by the independent
# review of 2 December 2026). So before it sees a document, every relationship is parsed with a strict XML parser
# (handling UTF-8, UTF-16 and numeric character references, and rejecting DTD/ENTITY declarations) and every
# relationship that could lead outside the document itself is removed: anything marked external except a safe
# web/mailto/anchor hyperlink, anything that imports another file into the text, and anything whose target is
# not a part of this very package.
MAX_UNPACKED = 600 * 1024 * 1024
MAX_RELATIONSHIPS = 8 * 1024 * 1024
MAX_ENTRIES = 10_000
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
FORBIDDEN_REL_KINDS = frozenset({"afchunk", "subdocument", "attachedtemplate", "oleobject", "frame"})


def is_safe_external_hyperlink(target: str) -> bool:
    """Allow only ordinary web, mailto, or in-document anchor links as external hyperlinks."""
    cleaned = target.strip()
    if not cleaned or any(ord(ch) < 32 for ch in cleaned):
        return False
    lower = cleaned.lower()
    return lower.startswith(("http://", "https://", "mailto:", "#"))


def within_package(relationships_part: str, target: str, parts: set) -> bool:
    """Does this target name a part that is in the package? (A target is relative to the part the relationships belong to.)"""
    target = target.split("#", 1)[0].split("?", 1)[0]
    if not target or "\\" in target or ":" in target:
        return False
    folder = posixpath.dirname(posixpath.dirname(relationships_part))  # word/_rels/document.xml.rels -> word
    for name in {target, unquote(target)}:
        if not name or "\\" in name or ":" in name:
            continue
        path = posixpath.normpath(name[1:] if name.startswith("/") else posixpath.join(folder, name))
        if not path.startswith("../") and path != ".." and not path.startswith("/") and path in parts:
            return True
    return False


def sanitize_rels(raw: bytes, part: str, parts: set) -> bytes:
    """Parse a .rels part with Expat (UTF-8/UTF-16 safe, no DTD/entities) and emit only safe relationships."""
    kept = []
    depth = 0

    def forbid(*_args):
        raise RuntimeError("relationships are not plain")

    def on_start(name: str, attrs: dict) -> None:
        nonlocal depth
        local = name.rsplit(" ", 1)[-1]
        if depth == 0:
            if local != "Relationships":
                raise RuntimeError("relationships are not plain")
        elif depth == 1 and local == "Relationship":
            rel_id = attrs.get("Id", "")
            rel_type = attrs.get("Type", "").strip()
            target = attrs.get("Target", "")
            mode = attrs.get("TargetMode", "").strip().lower()
            kind = rel_type.rsplit("/", 1)[-1].lower()
            if kind in FORBIDDEN_REL_KINDS:
                pass
            elif mode == "external":
                if kind == "hyperlink" and is_safe_external_hyperlink(target):
                    kept.append((rel_id, rel_type, target.strip(), "External"))
            elif mode in ("", "internal"):
                if within_package(part, target, parts):
                    kept.append((rel_id, rel_type, target, ""))
        depth += 1

    def on_end(_name: str) -> None:
        nonlocal depth
        depth -= 1

    parser = expat.ParserCreate(namespace_separator=" ")
    parser.StartDoctypeDeclHandler = forbid
    parser.EntityDeclHandler = forbid
    parser.UnparsedEntityDeclHandler = forbid
    parser.NotationDeclHandler = forbid
    parser.ExternalEntityRefHandler = forbid
    parser.StartElementHandler = on_start
    parser.EndElementHandler = on_end
    try:
        parser.Parse(raw, True)
    except expat.ExpatError as exc:
        raise RuntimeError("relationships are not plain") from exc

    pieces = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{REL_NS}">']
    for rel_id, rel_type, target, target_mode in kept:
        attrs_xml = f" Id={quoteattr(rel_id)} Type={quoteattr(rel_type)} Target={quoteattr(target)}"
        if target_mode:
            attrs_xml += f" TargetMode={quoteattr(target_mode)}"
        pieces.append(f"<Relationship{attrs_xml}/>")
    pieces.append("</Relationships>")
    return "".join(pieces).encode("utf-8")


def keep_inside_file(src_path: str, dst_path: str) -> None:
    """
    Copy src_path to dst_path on disk with every unsafe relationship removed,
    counting actual decompressed bytes to stop forged-size zip bombs.
    """
    with zipfile.ZipFile(src_path, "r") as source:
        entries = source.infolist()
        if len(entries) > MAX_ENTRIES:
            raise RuntimeError("too many parts in package")
        parts = set()
        parts_lower = set()
        header_total = 0
        for entry in entries:
            name = entry.filename
            key = name.lower()
            if key in parts_lower:
                raise RuntimeError("duplicate part in package")
            parts.add(name)
            parts_lower.add(key)
            if name.startswith("/") or ".." in name.split("/") or "\\" in name:
                raise RuntimeError("a part is named outside the package")
            if ((entry.external_attr >> 16) & 0o170000) == 0o120000:
                raise RuntimeError("a part is a symbolic link")
            header_total += entry.file_size
            if header_total > MAX_UNPACKED:
                raise RuntimeError("too large when unpacked")

        total_unpacked = 0
        with zipfile.ZipFile(dst_path, "w", zipfile.ZIP_DEFLATED) as copy:
            for entry in entries:
                name = entry.filename
                if entry.is_dir():
                    copy.writestr(name, b"")
                    continue
                if name.lower().endswith(".rels"):
                    if entry.file_size > MAX_RELATIONSHIPS:
                        raise RuntimeError("relationships too large")
                    chunks = []
                    rel_size = 0
                    with source.open(entry) as reader:
                        while True:
                            limit = min(CHUNK_SIZE, MAX_RELATIONSHIPS - rel_size + 1, MAX_UNPACKED - total_unpacked + 1)
                            chunk = reader.read(limit)
                            if not chunk:
                                break
                            rel_size += len(chunk)
                            total_unpacked += len(chunk)
                            if rel_size > MAX_RELATIONSHIPS:
                                raise RuntimeError("relationships too large")
                            if total_unpacked > MAX_UNPACKED:
                                raise RuntimeError("too large when unpacked")
                            chunks.append(chunk)
                    if rel_size != entry.file_size:
                        raise RuntimeError("relationships size mismatch")
                    copy.writestr(name, sanitize_rels(b"".join(chunks), name, parts))
                else:
                    entry_size = 0
                    with source.open(entry) as reader, copy.open(name, "w", force_zip64=True) as writer:
                        while True:
                            limit = min(CHUNK_SIZE, MAX_UNPACKED - total_unpacked + 1)
                            chunk = reader.read(limit)
                            if not chunk:
                                break
                            entry_size += len(chunk)
                            total_unpacked += len(chunk)
                            if total_unpacked > MAX_UNPACKED:
                                raise RuntimeError("too large when unpacked")
                            writer.write(chunk)
                    if entry_size != entry.file_size:
                        raise RuntimeError("part size mismatch")


def keep_inside(docx: bytes) -> bytes:
    """In-memory wrapper around keep_inside_file() for callers that pass bytes directly."""
    with tempfile.TemporaryDirectory(prefix="ki-") as folder:
        src = os.path.join(folder, "raw.docx")
        dst = os.path.join(folder, "in.docx")
        with open(src, "wb") as handle:
            handle.write(docx)
        keep_inside_file(src, dst)
        with open(dst, "rb") as handle:
            return handle.read()


def convert_file(folder: str, raw_path: str) -> bytes:
    """Convert raw_path inside the caller's private temporary folder and stop all child processes before returning."""
    global ATTEMPTS, BEFORE_FIRST
    with ATTEMPTS_LOCK:
        if ATTEMPTS == 0:
            active_prefixes = tuple((path, path.rstrip("/") + "/") for path in (ACTIVE_FOLDERS | {folder}))
            BEFORE_FIRST = {
                path for path in held()
                if not any(path == root or path.startswith(prefix) for root, prefix in active_prefixes)
            }
        ATTEMPTS += 1
    process = None
    try:
        source = os.path.join(folder, "in.docx")
        if CONVERTER == "onlyoffice":
            keep_inside_file(raw_path, source)
            os.unlink(raw_path)
        else:
            os.replace(raw_path, source)
        # Everything the converter writes, including its own scratch files, goes inside the folder.
        private = {"HOME": folder, "TMPDIR": folder, "TMP": folder, "TEMP": folder, "XDG_RUNTIME_DIR": folder,
                   "PATH": os.environ.get("PATH", "/usr/bin:/bin"), "LANG": "C.UTF-8"}
        if CONVERTER == "onlyoffice":
            command = [X2T, source, os.path.join(folder, "in.pdf")]
        else:
            os.makedirs(os.path.join(folder, "profile", "user"))
            with open(os.path.join(folder, "profile", "user", "registrymodifications.xcu"), "w", encoding="utf-8") as handle:
                handle.write(PROFILE_SETTINGS)
            command = [
                "soffice",
                "--headless", "--norestore", "--nolockcheck", "--nodefault", "--nofirststartwizard",
                # A profile of its own inside the temporary folder: nothing is remembered between requests.
                f"-env:UserInstallation=file://{folder}/profile",
                # Read the file strictly as a Word document, whatever it claims to be.
                "--infilter=MS Word 2007 XML",
                "--convert-to", "pdf:writer_pdf_Export",
                "--outdir", folder,
                source,
            ]
        process = subprocess.Popen(
            command,
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            cwd=folder,
            env=private,
            # Its own process group, so that every process it starts can be stopped with it.
            start_new_session=True,
        )
        if process.wait(timeout=TIMEOUT_SECONDS) != 0:
            raise RuntimeError("conversion failed")
        with open(os.path.join(folder, "in.pdf"), "rb") as handle:
            pdf = handle.read()
        if not pdf.startswith(b"%PDF-"):
            raise RuntimeError("no PDF produced")
        return pdf
    finally:
        # Stop the converter and everything it started before the caller deletes the folder.
        if process is not None:
            try:
                os.killpg(process.pid, signal.SIGKILL)
            except (ProcessLookupError, PermissionError):
                pass
            try:
                process.wait(timeout=10)
            except Exception:
                pass
            # Wait until every process of that group has really gone (they hold files and a socket open until then).
            deadline = time.monotonic() + 10
            while time.monotonic() < deadline:
                try:
                    os.killpg(process.pid, 0)
                except (ProcessLookupError, PermissionError):
                    break
                time.sleep(0.05)


def convert(docx: bytes) -> bytes:
    """Convert in a private temporary folder and delete it afterwards, always."""
    folder = tempfile.mkdtemp(prefix="c-")
    with ATTEMPTS_LOCK:
        ACTIVE_FOLDERS.add(folder)
    try:
        raw_path = os.path.join(folder, "raw.docx")
        with open(raw_path, "wb") as handle:
            handle.write(docx)
        return convert_file(folder, raw_path)
    finally:
        shutil.rmtree(folder, ignore_errors=True)
        with ATTEMPTS_LOCK:
            ACTIVE_FOLDERS.discard(folder)
        remove_dead_sockets()


def remove_dead_sockets() -> None:
    """
    LibreOffice keeps a small socket file in /tmp while it runs and removes it
    when it finishes normally. One that was stopped leaves its socket behind.
    Delete every such socket that nothing is listening on any more (a socket
    still in use belongs to a conversion that is running, and is left alone).
    """
    try:
        names = [name for name in os.listdir(tempfile.gettempdir()) if name.startswith("OSL_PIPE_")]
    except OSError:
        return
    for name in names:
        path = os.path.join(tempfile.gettempdir(), name)
        probe = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        probe.settimeout(1)
        try:
            probe.connect(path)
        except (ConnectionRefusedError, FileNotFoundError):
            try:
                os.unlink(path)
            except OSError:
                pass
        except OSError:
            pass
        finally:
            probe.close()


def stream_body_to_file(rfile, dst_path: str, is_chunked: bool, content_length: int, conn=None) -> tuple:
    """
    Stream the HTTP upload body directly to dst_path in chunks, validating the
    PK header, enforcing MAX_BYTES, and enforcing a total upload deadline
    without holding the upload in RAM.
    Returns ("ok", 0, "") or ("error", status, message).
    """
    head = bytearray()
    total = 0
    deadline = time.monotonic() + UPLOAD_TIMEOUT_SECONDS

    def apply_deadline() -> None:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            raise TimeoutError("upload deadline exceeded")
        if conn is not None:
            conn.settimeout(min(SOCKET_TIMEOUT_SECONDS, remaining))

    def record(handle, data: bytes) -> tuple:
        nonlocal total
        if not data:
            return ("ok", 0, "")
        total += len(data)
        if total > MAX_BYTES:
            return ("error", 413, "The file is too large to convert.")
        if len(head) < 2:
            head.extend(data[: 2 - len(head)])
            if len(head) == 2 and bytes(head) != b"PK":
                return ("error", 400, "The file is not a Word document.")
        handle.write(data)
        return ("ok", 0, "")

    try:
        with open(dst_path, "wb") as handle:
            if is_chunked:
                while True:
                    apply_deadline()
                    line = rfile.readline(MAX_CHUNK_LINE)
                    if not line or not line.endswith(b"\r\n"):
                        return ("error", 400, "The file is not a Word document.")
                    size_token = line[:-2].split(b";", 1)[0].strip()
                    if not size_token or not all(b in HEX_BYTES for b in size_token):
                        return ("error", 400, "The file is not a Word document.")
                    chunk_len = int(size_token, 16)
                    if chunk_len > MAX_BYTES - total:
                        return ("error", 413, "The file is too large to convert.")
                    if chunk_len == 0:
                        # Consume bounded trailer headers up to the terminating blank CRLF line.
                        terminated = False
                        for _ in range(MAX_TRAILER_LINES + 1):
                            apply_deadline()
                            trailer = rfile.readline(MAX_CHUNK_LINE)
                            if not trailer or not trailer.endswith(b"\r\n"):
                                return ("error", 400, "The file is not a Word document.")
                            if trailer == b"\r\n":
                                terminated = True
                                break
                        if not terminated:
                            return ("error", 400, "The file is not a Word document.")
                        break
                    remaining = chunk_len
                    while remaining > 0:
                        apply_deadline()
                        piece = rfile.read(min(remaining, CHUNK_SIZE))
                        if not piece:
                            return ("error", 400, "The file is not a Word document.")
                        status, code, msg = record(handle, piece)
                        if status != "ok":
                            return (status, code, msg)
                        remaining -= len(piece)
                    apply_deadline()
                    crlf = rfile.read(2)
                    if crlf != b"\r\n":
                        return ("error", 400, "The file is not a Word document.")
            else:
                remaining = content_length
                while remaining > 0:
                    apply_deadline()
                    piece = rfile.read(min(remaining, CHUNK_SIZE))
                    if not piece:
                        return ("error", 400, "The file is not a Word document.")
                    status, code, msg = record(handle, piece)
                    if status != "ok":
                        return (status, code, msg)
                    remaining -= len(piece)
    finally:
        if conn is not None:
            try:
                conn.settimeout(SOCKET_TIMEOUT_SECONDS)
            except OSError:
                pass

    if total == 0:
        return ("error", 400, "No file was sent.")
    if bytes(head) != b"PK":
        return ("error", 400, "The file is not a Word document.")
    return ("ok", 0, "")


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    server_version = "converter"
    sys_version = ""

    def log_message(self, *_args):  # nothing is logged, ever
        pass

    def reply(self, status: int, body: bytes, content_type: str) -> None:
        self.close_connection = True
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Connection", "close")
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        try:
            self.end_headers()
            self.wfile.write(body)
        except OSError:  # the caller went away; there is nobody to tell
            self.close_connection = True

    def refuse(self, status: int, message: str) -> None:
        self.reply(status, message.encode(), "text/plain; charset=utf-8")

    def do_GET(self):  # noqa: N802
        if self.path == "/health":
            self.reply(200, b"ok", "text/plain; charset=utf-8")
        elif self.path == "/state":
            self.reply(200, state().encode(), "text/plain; charset=utf-8")
        elif self.path == "/state-detail":
            self.reply(200, state_detail().encode(), "text/plain; charset=utf-8")
        else:
            self.refuse(404, "Not found.")

    def do_POST(self):  # noqa: N802
        if self.path != "/convert":
            return self.refuse(404, "Not found.")
        if self.headers.get("Content-Type", "").split(";")[0].strip() != DOCX:
            return self.refuse(415, "Only Word documents (.docx) can be converted.")

        te_headers = self.headers.get_all("Transfer-Encoding") or []
        cl_headers = self.headers.get_all("Content-Length") or []
        te_tokens = [part.strip().lower() for header in te_headers for part in header.split(",") if part.strip()]
        if te_headers:
            if te_tokens != ["chunked"]:
                return self.refuse(400, "Unsupported transfer encoding.")
            if cl_headers:
                return self.refuse(400, "Conflicting length headers.")
            is_chunked = True
            length = 0
        else:
            is_chunked = False
            if not cl_headers:
                return self.refuse(411, "The size of the file must be stated.")
            if len(cl_headers) > 1:
                return self.refuse(400, "Conflicting length headers.")
            raw_len = cl_headers[0].strip()
            if not (raw_len and raw_len.isascii() and raw_len.isdigit()):
                return self.refuse(400, "Invalid content length.")
            length = int(raw_len)
            if length <= 0:
                return self.refuse(400, "No file was sent.")
            if length > MAX_BYTES:
                # Read past a moderately oversized upload (without keeping it) so that the
                # refusal reaches the sender; anything far larger is simply cut off.
                if length <= 4 * MAX_BYTES:
                    remaining = length
                    try:
                        while remaining > 0:
                            chunk = self.rfile.read(min(remaining, 1024 * 1024))
                            if not chunk:
                                break
                            remaining -= len(chunk)
                    except OSError:
                        pass
                return self.refuse(413, "The file is too large to convert.")

        # Acquire a conversion slot BEFORE reading the upload body so concurrent requests cannot OOM the container.
        if not SLOTS.acquire(timeout=SLOT_WAIT_SECONDS):
            return self.refuse(503, "The converter is busy. Please try again in a moment.")

        pdf = None
        refusal = None
        disconnected = False
        try:
            folder = tempfile.mkdtemp(prefix="c-")
            with ATTEMPTS_LOCK:
                ACTIVE_FOLDERS.add(folder)
            try:
                raw_path = os.path.join(folder, "raw.docx")
                try:
                    status, code, msg = stream_body_to_file(self.rfile, raw_path, is_chunked, length, conn=self.connection)
                except OSError:
                    disconnected = True
                    status, code, msg = ("error", 0, "")
                if not disconnected:
                    if status != "ok":
                        refusal = (code, msg)
                    else:
                        try:
                            pdf = convert_file(folder, raw_path)
                        except Exception:  # the reason is deliberately not reported or logged: it could describe the document
                            refusal = (422, "The document could not be converted to PDF.")
            finally:
                # Delete the temporary folder completely BEFORE sending the reply, so /state always reads 0 files afterwards.
                shutil.rmtree(folder, ignore_errors=True)
                with ATTEMPTS_LOCK:
                    ACTIVE_FOLDERS.discard(folder)
                remove_dead_sockets()
        finally:
            SLOTS.release()

        if disconnected:
            self.close_connection = True
            return
        if refusal is not None:
            return self.refuse(refusal[0], refusal[1])
        self.reply(200, pdf, "application/pdf")


class QuietServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True

    def __init__(self, server_address, RequestHandlerClass):
        self._conn_slots = threading.BoundedSemaphore(MAX_CONNECTIONS)
        super().__init__(server_address, RequestHandlerClass)

    def process_request(self, request, client_address):
        if not self._conn_slots.acquire(blocking=False):
            self.shutdown_request(request)
            return
        try:
            request.settimeout(SOCKET_TIMEOUT_SECONDS)
            super().process_request(request, client_address)
        except Exception:
            self._conn_slots.release()
            self.shutdown_request(request)

    def process_request_thread(self, request, client_address):
        try:
            super().process_request_thread(request, client_address)
        finally:
            self._conn_slots.release()

    def handle_error(self, request, client_address):  # noqa: ARG002
        # The default prints a traceback (with the caller's address) when a connection
        # drops. Nothing is logged here, ever.
        pass


if __name__ == "__main__":
    QuietServer(("0.0.0.0", int(os.environ.get("PORT", "8080"))), Handler).serve_forever()
