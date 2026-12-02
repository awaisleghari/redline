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
import re
import shutil
import signal
import socket
import subprocess
import tempfile
import threading
import time
import zipfile
from urllib.parse import unquote
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

MAX_BYTES = 30 * 1024 * 1024      # a little above the page's 25 MB upload limit
TIMEOUT_SECONDS = float(os.environ.get("CONVERT_TIMEOUT_SECONDS", "120"))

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
# keep_inside(), below.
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
# review of 2 December 2026). So before it sees a document, every relationship is removed that could lead outside
# the document itself: anything marked external except a hyperlink (which is only ever text to click), anything
# that imports another file into the text, and anything whose target is not a part of this very package.
MAX_UNPACKED = 600 * 1024 * 1024
MAX_RELATIONSHIPS = 8 * 1024 * 1024
RELATIONSHIP = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?Relationship\b[^>]*?(?:/>|>\s*</(?:[A-Za-z_][\w.-]*:)?Relationship\s*>)", re.S)
ATTRIBUTE = re.compile(rb"""\b(Type|Target|TargetMode)\s*=\s*(?:"([^"]*)"|'([^']*)')""")


def unescape(value: str) -> str:
    return value.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&")


def within_package(relationships_part: str, target: str, parts: set) -> bool:
    """Does this target name a part that is in the package? (A target is relative to the part the relationships belong to.)"""
    target = target.split("#", 1)[0].split("?", 1)[0]
    if not target or "\\" in target or ":" in target:
        return False
    folder = posixpath.dirname(posixpath.dirname(relationships_part))  # word/_rels/document.xml.rels -> word
    for name in {target, unquote(target)}:
        path = posixpath.normpath(name[1:] if name.startswith("/") else posixpath.join(folder, name))
        if not path.startswith("../") and path != ".." and not path.startswith("/") and path in parts:
            return True
    return False


def keep_inside(docx: bytes) -> bytes:
    """The same document with every relationship removed that leads outside it. Raises if it cannot be read safely."""
    with zipfile.ZipFile(io.BytesIO(docx)) as source:
        entries = source.infolist()
        if sum(entry.file_size for entry in entries) > MAX_UNPACKED:
            raise RuntimeError("too large when unpacked")
        parts = {entry.filename for entry in entries}
        result = io.BytesIO()
        with zipfile.ZipFile(result, "w", zipfile.ZIP_DEFLATED) as copy:
            for entry in entries:
                name = entry.filename
                if name.startswith("/") or ".." in name.split("/") or "\\" in name:
                    raise RuntimeError("a part is named outside the package")
                if name.lower().endswith(".rels"):
                    if entry.file_size > MAX_RELATIONSHIPS:
                        raise RuntimeError("relationships too large")
                    text = source.read(entry)
                    if b"<!DOCTYPE" in text or b"<!ENTITY" in text:
                        raise RuntimeError("relationships are not plain")

                    def checked(match, part=name):
                        found = {key.decode(): unescape((double or single).decode("utf-8", "replace")) for key, double, single in ATTRIBUTE.findall(match.group(0))}
                        kind = found.get("Type", "").rsplit("/", 1)[-1].lower()
                        if kind in ("afchunk", "subdocument", "attachedtemplate", "oleobject", "frame"):
                            return b""
                        if found.get("TargetMode", "").lower() == "external":
                            return match.group(0) if kind == "hyperlink" else b""
                        return match.group(0) if within_package(part, found.get("Target", ""), parts) else b""

                    copy.writestr(entry.filename, RELATIONSHIP.sub(checked, text))
                else:
                    with source.open(entry) as reader, copy.open(entry.filename, "w", force_zip64=True) as writer:
                        shutil.copyfileobj(reader, writer, 1024 * 1024)
        return result.getvalue()


def convert(docx: bytes) -> bytes:
    """Convert in a private temporary folder and delete it afterwards, always."""
    global ATTEMPTS, BEFORE_FIRST
    with ATTEMPTS_LOCK:
        if ATTEMPTS == 0:
            BEFORE_FIRST = held()
        ATTEMPTS += 1
    folder = tempfile.mkdtemp(prefix="c-")
    process = None
    try:
        source = os.path.join(folder, "in.docx")
        with open(source, "wb") as handle:
            handle.write(keep_inside(docx) if CONVERTER == "onlyoffice" else docx)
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
        # Stop the converter and everything it started before deleting, so nothing can write the folder back.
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
        shutil.rmtree(folder, ignore_errors=True)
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


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    server_version = "converter"
    sys_version = ""

    def log_message(self, *_args):  # nothing is logged, ever
        pass

    def reply(self, status: int, body: bytes, content_type: str) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        try:
            self.end_headers()
            self.wfile.write(body)
        except OSError:  # the caller went away; there is nobody to tell
            self.close_connection = True

    def refuse(self, status: int, message: str) -> None:
        self.close_connection = True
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
        try:
            length = int(self.headers.get("Content-Length", ""))
        except ValueError:
            return self.refuse(411, "The size of the file must be stated.")
        if length <= 0:
            return self.refuse(400, "No file was sent.")
        if length > MAX_BYTES:
            # Read past a moderately oversized upload (without keeping it) so that the
            # refusal reaches the sender; anything far larger is simply cut off.
            if length <= 4 * MAX_BYTES:
                remaining = length
                while remaining > 0:
                    chunk = self.rfile.read(min(remaining, 1024 * 1024))
                    if not chunk:
                        break
                    remaining -= len(chunk)
            return self.refuse(413, "The file is too large to convert.")
        if self.headers.get("Content-Type", "").split(";")[0].strip() != DOCX:
            return self.refuse(415, "Only Word documents (.docx) can be converted.")
        try:
            docx = self.rfile.read(length)
        except OSError:
            self.close_connection = True
            return
        if len(docx) != length or not docx.startswith(b"PK"):
            return self.refuse(400, "The file is not a Word document.")
        if not SLOTS.acquire(timeout=60):
            return self.refuse(503, "The converter is busy. Please try again in a moment.")
        try:
            pdf = convert(docx)
        except Exception:  # the reason is deliberately not reported or logged: it could describe the document
            return self.refuse(422, "The document could not be converted to PDF.")
        finally:
            SLOTS.release()
        self.reply(200, pdf, "application/pdf")


class QuietServer(ThreadingHTTPServer):
    daemon_threads = True

    def handle_error(self, request, client_address):  # noqa: ARG002
        # The default prints a traceback (with the caller's address) when a connection
        # drops. Nothing is logged here, ever.
        pass


if __name__ == "__main__":
    QuietServer(("0.0.0.0", int(os.environ.get("PORT", "8080"))), Handler).serve_forever()
