"""Read an upload in a separate Python process, so that nothing in the file can stop the program that asked (the
portal), whatever the file holds.

python-calamine reads a sheet as one block from its first to its last cell with a value. When it cannot allocate that
block (a value in A1 and one in XFD1048576 need 550 GB) the process dies at once: there is no Python exception to catch.
next_so measures every sheet before calamine reads it (see excel.py), so a normal file never gets that far, and the
error says what to do. But a ZIP archive can be built so that Python and calamine read different bytes, and a few KB
can ask for gigabytes in other ways. So the portal calls the functions here instead: they run next_so in a child
process that may commit only so much memory and must answer within a time limit. When the child dies, or runs out of
memory or of time, the answer is "no Next report" (is_order_file) or ReaderStopped (extract_orders); the portal goes on.
Every child that gives no answer is logged (logger "next_so.isolated"), with its exit code and the end of its stderr.

    from next_so import isolated
    isolated.is_order_file(data)                         # True / False (Busy when no child can be started in time)
    report = isolated.extract_orders(data, name="report.xlsx")
"""

from __future__ import annotations

import faulthandler
import json
import logging
import os
import re
import subprocess
import sys
import threading
import time
import traceback
from typing import Any

from .errors import InputFileError, NextError, UnreadableFile

log = logging.getLogger(__name__)

CHECK_SECONDS = 5                  # is_order_file: a child takes some 0.3 s to start; the check itself much less
EXTRACT_SECONDS = 120              # extract_orders
CHECK_MEMORY = 256 * 1024 ** 2     # the bytes a child may commit. Checking a report of 69,300 lines takes 125 MB ...
EXTRACT_MEMORY = 512 * 1024 ** 2   # ... and reading it 185 MB (the sample: 14 MB)
XLS_MEMORY = 1536 * 1024 ** 2      # an old .xls: calamine reads its sheets whole before they can be measured (Excel's
                                   # largest, 65,536 x 256 cells, takes some 1.2 GB; the portal opens it so too, as before)
CHECK_PART = 8 * 1024 ** 2         # the check measures sheets of at most this much XML (a Next report has some 0.2 MB) ...
CHECK_TOTAL = 16 * 1024 ** 2       # ... and this much in all: more is no report it looks for (the reading takes more)
MAX_CHILDREN = 3                   # child processes at the same time: more callers wait for one to end ...
WAIT_SECONDS = 60                  # ... at most this long (then Busy)
MAX_ANSWER = 64 * 1024 ** 2        # the biggest answer a child sends (99,000 lines with long descriptions: 34 MB)
_GRACE = 15                        # seconds more for the child to end by itself, before the caller stops waiting
_MARK = b"\n@@next_so.isolated answer@@"     # the answer comes after this (what the child may print before it does not count)
_WATCHDOG = re.compile(rb"^Timeout \(", re.M)   # faulthandler's watchdog ended the child
_READING = b"@@next_so.isolated reading@@"     # the child writes this to stderr once it has the file: from then on
_OLE2 = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"     # a failure is the file's, not the setup's

ADVICE = ("This happens with a value far outside the table (in Excel, Ctrl+End goes to the last cell) or with a "
          "damaged file: delete stray values, save the file again in Excel and use the saved file.")

_slots = threading.BoundedSemaphore(MAX_CHILDREN)
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
_uncapped_told = False
# the program of the child (python -I -c ...): the standard library only, until the import path is the caller's
_BOOT = ("import json, sys\n"
         "header = json.loads(sys.stdin.buffer.readline())\n"
         "sys.path[:0] = header['path']\n"
         "from next_so.isolated import _child\n"
         "_child(header)\n")


class ReaderStopped(UnreadableFile):
    """The file could not be read in the child process: the child crashed, ran out of memory or of time, the Excel reader
    failed inside, or the report would be too big. ``kind``: "stopped", "timeout", "memory", "panic" or "too_big";
    ``details``: what happened, for a log (also logged here)."""

    def __init__(self, message: str, details: str = "", kind: str = "stopped"):
        super().__init__(message)
        self.details = details
        self.kind = kind


class Busy(NextError):
    """No child process could be started within WAIT_SECONDS: other files are being read. Try again later."""


class ChildError(RuntimeError):
    """The child process failed in a way no file causes (it could not be started, next_so could not be imported in it,
    or a bug): its traceback, when there is one, is in the exception's notes."""


def is_order_file(data: bytes, *, name: str | None = None, timeout: float = CHECK_SECONDS,
                  memory: int | None = None) -> bool:
    """next_so.is_order_file(data), in a child process (``name``: the file's name, for the log). False when the child
    fails in any way (logged; also a fault of the setup); Busy when no child could be started within WAIT_SECONDS."""
    try:
        return _run("is_order_file", data, {"name": name}, timeout, _memory(data, memory, CHECK_MEMORY)) is True
    except Busy:
        raise
    except Exception:
        return False


def extract_orders(data: bytes, *, name: str | None = None, timeout: float = EXTRACT_SECONDS,
                   memory: int | None = None) -> dict[str, Any]:
    """next_so.extract_orders(data, name=name), in a child process: the same report, or the same error (InputFileError
    ...). ReaderStopped (an UnreadableFile) when the file could not be read there, Busy when no child could be started
    within WAIT_SECONDS, ChildError for a fault of the setup (not of the file)."""
    return _run("extract_orders", data, {"name": name}, timeout, _memory(data, memory, EXTRACT_MEMORY))


def _memory(data: bytes, given: int | None, default: int) -> int:
    """The memory limit of a child: as given, else the default (XLS_MEMORY for an old .xls file)."""
    if given is not None:
        return given
    return max(default, XLS_MEMORY) if bytes(data[:8]) == _OLE2 else default


def _run(function: str, data: bytes, options: dict[str, Any], timeout: float, memory: int, *,
         boot: str = _BOOT) -> Any:
    """Run ``function`` of next_so on ``data`` in a child process: its answer, or its error raised here.

    The child ends itself once ``timeout`` seconds are up (faulthandler's watchdog, a thread of its own that runs even
    while calamine holds the GIL), so that it also ends when this process is stopped or stops waiting for it."""
    shown = options.get("name") or "upload.xlsx"
    header = {"function": function, "options": options, "memory": memory, "timeout": timeout, "max_answer": MAX_ANSWER,
              "path": [entry for entry in sys.path if isinstance(entry, str)]}
    payload = json.dumps(header).encode("utf-8") + b"\n" + bytes(data)
    if not _slots.acquire(timeout=WAIT_SECONDS):
        log.warning("next_so: no reader process free for %s of %r within %d s", function, shown, WAIT_SECONDS)
        raise Busy(f"'{shown}' is not read now: other files are being read.")
    started = time.perf_counter()
    late = False
    try:
        try:
            child = subprocess.Popen([sys.executable, "-I", "-c", boot], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                     stderr=subprocess.PIPE, creationflags=_NO_WINDOW)
        except OSError as exc:
            log.error("next_so: the reader process could not be started: %s", exc)
            raise ChildError(f"the reader process could not be started ({exc})") from exc
        try:
            stdout, stderr = child.communicate(payload, timeout=timeout + _GRACE)
        except subprocess.TimeoutExpired:
            late = True
            child.kill()
            try:
                stdout, stderr = child.communicate(timeout=_GRACE)
            except subprocess.TimeoutExpired:
                stdout, stderr = b"", b""
    finally:
        _slots.release()
    seconds = time.perf_counter() - started
    answer = None if late else _answer(child.returncode, stdout)
    if answer is None:
        text = stderr.decode("utf-8", "replace").strip()
        code = child.returncode
        details = f"{f'exit code {code:#x}' if isinstance(code, int) else 'still running'} after {seconds:.1f} s: {text[-500:]}"
        log.warning("next_so: the reader of %r (%s, %d bytes) gave no answer: %s", shown, function, len(data), details)
        if late or _WATCHDOG.search(stderr):
            raise ReaderStopped(f"'{shown}' is not read: reading it took more than {timeout:g} seconds.", details,
                                "timeout")
        if _READING not in stderr and "Traceback (most recent call last)" in text and "MemoryError" not in text:
            failure = ChildError(f"the reader process failed before it read the file ({text.splitlines()[-1][:300]})")
            failure.add_note(text[-4000:])
            raise failure
        out_of_memory = "memory allocation" in text or "MemoryError" in text
        raise ReaderStopped(f"'{shown}' is not read: the reader stopped while reading it"
                            f"{' (it ran out of memory)' if out_of_memory else ''}.", details,
                            "memory" if out_of_memory else "stopped")
    _told_uncapped(answer, memory)
    if answer.get("ok"):
        return answer.get("value")
    error = answer.get("error") or {}
    kind, message = error.get("kind"), str(error.get("message") or "")
    if kind == "unreadable":
        raise UnreadableFile(message)
    if kind == "input":
        raise InputFileError(message)
    if kind == "next":
        raise NextError(message)
    stopped = {
        "memory": f"'{shown}' is not read: reading it needs more memory than is allowed ({memory / 1024 ** 2:,.0f} MB).",
        "panic": f"'{shown}' is not read: the Excel reader could not read it.",
        "too_big": f"'{shown}' is not read: its report would be {_mb(message)}more than the {MAX_ANSWER / 1024 ** 2:,.0f} "
                   "MB of data that are taken (far too many order lines, or a text far too long).",
    }
    if kind in stopped:
        log.warning("next_so: the reader of %r (%s, %d bytes) stopped: %s %s", shown, function, len(data), kind, message)
        raise ReaderStopped(stopped[kind], f"{kind}: {message}", kind)
    log.error("next_so: the reader of %r (%s) failed: %s: %s\n%s", shown, function, error.get("type"), message,
              error.get("traceback") or "")
    failure = ChildError(f"{error.get('type') or 'Error'} in the reader process: {message}")
    if error.get("traceback"):
        failure.add_note(str(error["traceback"]))
    raise failure


def _answer(returncode: int | None, stdout: bytes) -> dict[str, Any] | None:
    """The child's answer; None when it gave none (it did not end normally, or wrote no whole answer)."""
    if returncode != 0 or _MARK not in stdout:
        return None
    try:
        answer = json.loads(stdout.rpartition(_MARK)[2])
    except ValueError:
        return None
    return answer if isinstance(answer, dict) and "ok" in answer else None


def _told_uncapped(answer: dict[str, Any], memory: int) -> None:
    """Log once when a child ran without its memory limit (the job object could not be set)."""
    global _uncapped_told
    if memory > 0 and answer.get("capped") is False and not _uncapped_told:
        _uncapped_told = True
        log.warning("next_so: the reader process runs without its memory limit (%d MB): it could not be set here; "
                    "a file that needs too much memory may slow the machine down", memory // 1024 ** 2)


def _mb(size: str) -> str:
    """'234881024' -> '224 MB of data, ' (the size of a report that is too big); '' when it is not known."""
    try:
        return f"{int(size) / 1024 ** 2:,.0f} MB of data, "
    except ValueError:
        return ""


# --- the child process ------------------------------------------------------------------------------------------

def _child(header: dict[str, Any]) -> None:
    """The child (see _BOOT): limit its time and memory, read the bytes, write its answer as JSON to stdout, end."""
    seconds = float(header.get("timeout") or 0)
    if seconds > 0:
        faulthandler.dump_traceback_later(seconds, exit=True)      # it then ends the process, even inside calamine
    capped = limit_memory(int(header.get("memory") or 0))
    try:
        data = sys.stdin.buffer.read()
        sys.stderr.buffer.write(_READING + b"\n")
        sys.stderr.buffer.flush()
        answer: dict[str, Any] = {"ok": True, "value": _call(header.get("function"), data, header.get("options") or {})}
    except UnreadableFile as exc:
        answer = _error("unreadable", exc)
    except InputFileError as exc:
        answer = _error("input", exc)
    except NextError as exc:
        answer = _error("next", exc)
    except MemoryError:
        answer = {"ok": False, "error": {"kind": "memory"}}
    except BaseException as exc:          # a bug; or a Rust panic inside python-calamine (which is no Exception)
        text = " ".join(str(exc).split())
        if type(exc).__name__ == "PanicException":    # ("PyObject pointer is null": no memory left for a Python value)
            answer = {"ok": False, "error": {"kind": "memory" if "pointer is null" in text else "panic", "message": text}}
        else:
            answer = {"ok": False, "error": {"kind": "bug", "type": type(exc).__name__, "message": str(exc)[:2000],
                                             "traceback": traceback.format_exc()[-8000:]}}
    answer["capped"] = capped
    limit = int(header.get("max_answer") or 0)
    try:
        out = json.dumps(answer, ensure_ascii=False).encode("utf-8")
        size = len(out)
    except MemoryError:                   # (the answer itself is too big for the memory left)
        out, size = b"", -1
    if size < 0 or (limit and size > limit):
        out = json.dumps({"ok": False, "error": {"kind": "too_big", "message": str(size) if size > 0 else ""},
                          "capped": capped}).encode("utf-8")
    sys.stdout.buffer.write(_MARK + out)
    sys.stdout.buffer.flush()
    os._exit(0)                           # (no clean-up: nothing in it can fail now)


def _call(function: Any, data: bytes, options: dict[str, Any]) -> Any:
    from . import builder, excel

    if function == "is_order_file":
        # (in this process only) a sheet of more XML is passed over at once: a file built to keep the check busy for
        # seconds costs it nothing
        excel._MAX_MEASURED, excel._MAX_WORKBOOK = CHECK_PART, CHECK_TOTAL
        return bool(builder.is_order_file(data))
    if function == "extract_orders":
        return builder.extract_orders(data, name=options.get("name"))
    raise ValueError(f"no function {function!r}")


def _error(kind: str, exc: BaseException) -> dict[str, Any]:
    return {"ok": False, "error": {"kind": kind, "message": str(exc)}}


def limit_memory(limit: int) -> bool:
    """Let this process commit at most ``limit`` bytes (on Windows a job object, elsewhere RLIMIT_AS): an allocation
    beyond it fails. True when the limit is set."""
    if limit <= 0:
        return False
    try:
        if sys.platform == "win32":
            return _job_limit(limit)
        import resource

        resource.setrlimit(resource.RLIMIT_AS, (limit, limit))
        return True
    except Exception:
        return False


def _job_limit(limit: int) -> bool:
    """Put this process in a new Windows job object whose processes may each commit at most ``limit`` bytes."""
    import ctypes
    from ctypes import wintypes

    class IoCounters(ctypes.Structure):
        _fields_ = [(name, ctypes.c_ulonglong) for name in (
            "ReadOperationCount", "WriteOperationCount", "OtherOperationCount", "ReadTransferCount",
            "WriteTransferCount", "OtherTransferCount")]

    class BasicLimits(ctypes.Structure):
        _fields_ = [("PerProcessUserTimeLimit", ctypes.c_longlong), ("PerJobUserTimeLimit", ctypes.c_longlong),
                    ("LimitFlags", wintypes.DWORD), ("MinimumWorkingSetSize", ctypes.c_size_t),
                    ("MaximumWorkingSetSize", ctypes.c_size_t), ("ActiveProcessLimit", wintypes.DWORD),
                    ("Affinity", ctypes.c_size_t), ("PriorityClass", wintypes.DWORD),
                    ("SchedulingClass", wintypes.DWORD)]

    class ExtendedLimits(ctypes.Structure):
        _fields_ = [("BasicLimitInformation", BasicLimits), ("IoInfo", IoCounters),
                    ("ProcessMemoryLimit", ctypes.c_size_t), ("JobMemoryLimit", ctypes.c_size_t),
                    ("PeakProcessMemoryUsed", ctypes.c_size_t), ("PeakJobMemoryUsed", ctypes.c_size_t)]

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateJobObjectW.restype = wintypes.HANDLE
    kernel32.CreateJobObjectW.argtypes = (ctypes.c_void_p, wintypes.LPCWSTR)
    kernel32.SetInformationJobObject.restype = wintypes.BOOL
    kernel32.SetInformationJobObject.argtypes = (wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD)
    kernel32.AssignProcessToJobObject.restype = wintypes.BOOL
    kernel32.AssignProcessToJobObject.argtypes = (wintypes.HANDLE, wintypes.HANDLE)
    kernel32.GetCurrentProcess.restype = wintypes.HANDLE
    job = kernel32.CreateJobObjectW(None, None)
    if not job:
        return False
    limits = ExtendedLimits()
    limits.BasicLimitInformation.LimitFlags = 0x00000100        # JOB_OBJECT_LIMIT_PROCESS_MEMORY
    limits.ProcessMemoryLimit = limit
    return bool(kernel32.SetInformationJobObject(job, 9, ctypes.byref(limits), ctypes.sizeof(limits))  # extended limits
                and kernel32.AssignProcessToJobObject(job, kernel32.GetCurrentProcess()))
