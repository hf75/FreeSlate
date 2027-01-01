"""Opt-in reuse for the read-only, file-based PdfCheck probes in tests."""
import atexit
import json
import os
from pathlib import Path
import struct
import subprocess
import tempfile
import threading

_HEADER = struct.Struct("<iii")
_SIZE = struct.Struct("<i")
_session = None
_lock = threading.Lock()


class Session:
    def __init__(self, check):
        self.check = tuple(check)
        self.calls = 0
        self.errors = tempfile.TemporaryFile()
        try:
            self.process = subprocess.Popen([*check, "check-session"], stdin=subprocess.PIPE,
                                            stdout=subprocess.PIPE, stderr=self.errors)
        except BaseException:
            self.errors.close()
            raise

    def close(self):
        try:
            try:
                self.process.stdin.close()
                self.process.wait(timeout=5)
            except (BrokenPipeError, subprocess.TimeoutExpired):
                self.process.kill()
                self.process.wait()
        finally:
            self.process.stdout.close()
            self.errors.close()

    def call(self, cmd, timeout):
        self.calls += 1
        process = self.process
        timed_out = threading.Event()

        def terminate():
            timed_out.set()
            process.kill()

        def receive(size):
            data = process.stdout.read(size)
            if len(data) != size:
                self.errors.seek(0)
                raise subprocess.CalledProcessError(process.poll() or 1, cmd, stderr=self.errors.read())
            return data

        watchdog = threading.Timer(timeout, terminate)
        watchdog.daemon = True
        watchdog.start()
        try:
            args = [str(x) for x in cmd[len(self.check):]]
            process.stdin.write(json.dumps(args, ensure_ascii=True).encode("ascii") + b"\n")
            process.stdin.flush()
            code, outlen, errlen = _HEADER.unpack(receive(_HEADER.size))
            if min(outlen, errlen) < 0:
                raise ValueError("Invalid probe result length")
            result = subprocess.CompletedProcess(cmd, code, receive(outlen), receive(errlen))
            if args[0] == "check-page" and code == 0:
                sizes = _HEADER.unpack(receive(_HEADER.size))
                if min(sizes) < 0 or sum(sizes) > 80 * 1024 * 1024:
                    raise ValueError("Invalid probe page size")
                result.page = tuple(receive(size) for size in sizes)
            if args[0] in ("check-revision", "check-full-copy", "check-edit", "check-word", "check-workbook", "check-slides") and code == 0:
                size, = _SIZE.unpack(receive(_SIZE.size))
                if not 0 < size <= 16 * 1024 * 1024:
                    raise ValueError("Invalid probe revision size")
                result.revision = receive(size)
            return result
        finally:
            watchdog.cancel()
            watchdog.join()
            if timed_out.is_set():
                raise subprocess.TimeoutExpired(cmd, timeout)


@atexit.register
def close():
    global _session
    if _session is not None:
        previous, _session = _session, None
        previous.close()


_INSPECTION = frozenset("""
    --assistive --expand --reset --areas --lang --visible-pages --config --usage --zoom
    --layer-name --layer-title --layer-org --layer --activate-layer --activate --set
    --select --edit --edit-selection --preview-edit --rich --input --note --appearance --event
""".split())


def _enabled(source):
    return (os.environ.get("FREESLATE_PDF_REUSE") == "1"
            and not any(k.startswith("FREESLATE_") and k.endswith(("_PASSWORD", "_PEM")) for k in os.environ)
            and Path(source).is_absolute() and Path(source).is_file()
            and Path(source).stat().st_size <= 8 * 1024 * 1024)


def _cached(check, cmd, timeout):
    global _session
    with _lock:
        if _session is not None and (_session.calls >= 128 or _session.check != tuple(check)):
            close()
        if _session is None:
            _session = Session(check)
        try:
            return _session.call(cmd, timeout)
        except BaseException:
            close()
            raise


def probe(check, verb, source, *extra, timeout):
    """Reopen all inputs per job. Passwords, custom policy or output options
    and large files keep their own processes in either mode."""
    cmd = [*check, verb, source, *extra]
    simple = ((verb in ("validate", "requirements") and not extra) or
              (verb == "history" and extra in ((), ("--validate",))) or
              (verb in ("items", "comments", "links", "bookmarks", "controls", "settings") and len(extra) <= 126 and
               all(str(x).isdecimal() for x in extra)) or
              (verb == "versions" and len(extra) in (1, 2) and Path(extra[0]).is_absolute() and Path(extra[0]).is_file() and not (len(extra) == 2 and Path(extra[1]).is_file())) or
              (verb == "replay" and 2 <= len(extra) <= 126 and
               all(not str(x).startswith("--") for x in extra)) or
              (verb == "inspect" and len(extra) <= 126 and
               all(not str(x).startswith("--") or x in _INSPECTION for x in extra)) or
              (verb == "structure-layout" and len(extra) == 1 and Path(extra[0]).is_absolute()
               and Path(extra[0]).suffix.lower() == ".json" and Path(extra[0]).is_file()
               and Path(extra[0]).stat().st_size <= 8 * 1024 * 1024))
    if simple and _enabled(source):
        result = _cached(check, cmd, timeout)
        # Match the exact CLI exit and stderr on unsupported options or an
        # unhandled exception. Also supports older test binaries.
        if result.returncode not in (2, -(1 << 31)):
            return result
    return subprocess.run(cmd, capture_output=True, timeout=timeout)


def revision(check, source, changes, *, timeout, verb="check-revision"):
    """Build a candidate in memory. Publication and error cases use the separate CLI."""
    if (Path(changes).suffix.lower() == ".json" and _enabled(source) and _enabled(changes)):
        result = _cached(check, [*check, verb, source, changes], timeout)
        if result.returncode == 0:
            return result
    return None


def display(check, source, page, *, timeout):
    """Request a normal 72 dpi page. The worker receives no output directory."""
    if type(page) is int and page > 0 and _enabled(source):
        result = _cached(check, [*check, "check-page", source, str(page)], timeout)
        if result.returncode == 0:
            return result
    return None
