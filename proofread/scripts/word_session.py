"""Drive Word without touching the user's own Word.

Windows and Microsoft Word only, through pywin32; the proofreader needs it for the copy with
tracked changes, and for nothing else.

* **The Word process is dedicated and disposable.** `DispatchEx` starts a new one, so the
  user's own Word session is neither joined nor closed by our `Quit`.
* **Two bindings, in order of preference, and both start their own Word.** `DispatchEx` first;
  a late-bound binding behind it, which never consults the generated `gen_py` cache and so cannot
  inherit the stale-cache corruption that produces `AttributeError: Open.SaveAs`. The late-bound
  binding creates its Word with `CoCreateInstance` and only then wraps it: handed a name,
  `dynamic.Dispatch` first joins any running Word, and a later `Quit` would close the user's.
* **A Word that is not ours is never used and never quit.** A Word started by automation is
  hidden and has no document open. A binding that comes back visible, or with a document open,
  has joined the user's Word: it is refused before anything is set on it, and it is not quit.
* **Only a failure to get a Word falls through to the next binding.** A binding that cannot be
  created, or that joins, falls through; so does the stale-cache `AttributeError`, wherever it
  surfaces. Any other failure is the work's (a document Word cannot read, a post-condition), and
  after its retries it is reported, not handed to another binding.
* **Alerts are silenced before any document is opened,** since an unattended run has no one to
  dismiss a dialog.
* **Word is handed a copy, never the original,** so a document open in the user's Word, or
  mid-sync, cannot block the work.
* **`Quit` is in `finally`,** so no Word process is left behind.

The `app_factories` seam takes fakes, so none of this needs Office to test.
"""
from __future__ import annotations

import shutil
import tempfile
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Callable, Iterator, Sequence, TypeVar

WORD_PROGID = "Word.Application"

WD_ALERTS_NONE = 0
WD_DO_NOT_SAVE_CHANGES = 0
WD_COMPARE_DESTINATION_NEW = 2
WD_GRANULARITY_WORD = 1

#: What `compare` asks of Word unless a caller says otherwise: the words, not the formatting.
COMPARE_DEFAULTS = dict(
    Destination=WD_COMPARE_DESTINATION_NEW, Granularity=WD_GRANULARITY_WORD,
    CompareFormatting=False, CompareCaseChanges=True, CompareWhitespace=False, CompareTables=True,
    CompareHeaders=False, CompareFootnotes=True, CompareTextboxes=True, CompareFields=False,
    CompareComments=False, CompareMoves=True, IgnoreAllComparisonWarnings=True,
)

DEFAULT_ATTEMPTS = 3
RETRY_PAUSE_SECONDS = 1.0

T = TypeVar("T")


class WordUnavailable(RuntimeError):
    """Every binding failed, or the work failed on every attempt. Carries what each attempt said:
    the useful diagnosis is usually the first."""


class JoinedRunningWord(RuntimeError):
    """A binding came back attached to a Word that was already running (the user's). It is refused
    untouched and is never quit."""


class _WorkFailed(Exception):
    """The work failed in a Word that was ours: retried, never handed to another binding. Carries
    the original as `__cause__`."""


def dispatchex_factory():
    """A dedicated Word process."""
    import win32com.client as _w32
    return _w32.DispatchEx(WORD_PROGID)


def late_bound_factory():
    """A late-bound Word in a process of its own. The Word is created first, with
    `CoCreateInstance`, and the late binding wraps the object: given the name instead,
    `dynamic.Dispatch` joins a running Word before it would create one."""
    import pythoncom
    import pywintypes
    import win32com.client.dynamic as _dyn
    word = pythoncom.CoCreateInstance(pywintypes.IID(WORD_PROGID), None,
                                      pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch)
    return _dyn.Dispatch(word)


def word_app_factories() -> list[Callable[[], object]]:
    return [dispatchex_factory, late_bound_factory]


def refuse_if_joined(app: object) -> None:
    """Raise :class:`JoinedRunningWord` if `app` is a Word someone is using. Only these two
    properties are read; nothing is set on a Word that may be the user's."""
    visible = bool(app.Visible)
    open_docs = int(app.Documents.Count)
    if visible or open_docs:
        raise JoinedRunningWord(
            f"the binding joined a running Word (visible={visible}, documents open={open_docs}); "
            "it was left as it was and not quit")


@contextmanager
def word_session(app_factory: Callable[[], object]) -> Iterator[object]:
    """A Word of our own, alerts silenced, quit on the way out whatever happens. A Word that turns
    out not to be ours is refused, and neither changed nor quit."""
    app = app_factory()
    refuse_if_joined(app)
    try:
        app.DisplayAlerts = WD_ALERTS_NONE
        yield app
    finally:
        try:
            app.Quit()
        except Exception:                                      # noqa: BLE001
            pass


@contextmanager
def opened(app: object, path: Path, *, read_only: bool = True) -> Iterator[object]:
    """Open `path` hidden, read-only by default and kept out of the recent-documents list, and
    close it without saving."""
    doc = None
    try:
        doc = app.Documents.Open(str(path), ConfirmConversions=False, ReadOnly=read_only,
                                 AddToRecentFiles=False, Visible=False)
        yield doc
    finally:
        if doc is not None:
            try:
                doc.Close(WD_DO_NOT_SAVE_CHANGES)
            except Exception:                                  # noqa: BLE001
                pass


@contextmanager
def opened_copy(app: object, src: Path, *, read_only: bool = True) -> Iterator[object]:
    """Copy `src` to a temporary folder and open the copy; the folder goes with the context."""
    src = Path(src)
    tmpdir = Path(tempfile.mkdtemp(prefix="proofread-word-"))
    try:
        work = tmpdir / src.name
        shutil.copyfile(src, work)
        with opened(app, work, read_only=read_only) as doc:
            yield doc
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def compare(app: object, original: object, revised: object, author: str, **options: object) -> object:
    """Word's own comparison of two open documents, as a new document whose tracked changes are
    attributed to `author`. Word's user name is never changed. `options` override
    `COMPARE_DEFAULTS` by Word's own argument names. The caller closes the result."""
    return app.CompareDocuments(OriginalDocument=original, RevisedDocument=revised, RevisedAuthor=author,
                                **{**COMPARE_DEFAULTS, **options})


def with_word(
    fn: Callable[[object], T],
    *,
    app_factories: Sequence[Callable[[], object]] | None = None,
    attempts: int = DEFAULT_ATTEMPTS,
    pause: float = RETRY_PAUSE_SECONDS,
    fatal: tuple[type[BaseException], ...] = (),
) -> T:
    """Run `fn(app)` in a dedicated Word, across the binding ladder. Each binding gets `attempts`
    tries, since a busy Word rejects calls. A binding that cannot give us a Word of our own (it
    cannot be created, it joins a running Word, or the stale `gen_py` cache raises
    `AttributeError`) falls through to the next. A failure of the work itself does not: after its
    attempts it is reported, since another binding drives the same Word and would only fail the
    same way. `fatal` names exception types that abort at once instead of being retried. Raises
    :class:`WordUnavailable` with every failure."""
    factories = list(app_factories) if app_factories is not None else word_app_factories()
    failures: list[str] = []

    def _work(app: object) -> T:
        try:
            return fn(app)
        except fatal:
            raise
        except AttributeError:
            raise                      # the stale-cache signature: the binding's fault
        except Exception as exc:                               # noqa: BLE001
            raise _WorkFailed() from exc

    for factory in factories:
        label = getattr(factory, "__name__", repr(factory))
        work_failed = False
        for attempt in range(1, attempts + 1):
            try:
                with word_session(factory) as app:
                    return _work(app)
            except fatal:
                raise
            except _WorkFailed as wf:
                exc = wf.__cause__
                work_failed = True
                failures.append(f"{label} attempt {attempt}: {type(exc).__name__}: {exc}")
            except Exception as exc:                           # noqa: BLE001
                work_failed = False
                failures.append(f"{label} attempt {attempt}: {type(exc).__name__}: {exc}")
            if attempt < attempts:
                time.sleep(pause)
        if work_failed:
            raise WordUnavailable("the work failed in Word, so it was not passed to another binding:\n  "
                                  + "\n  ".join(failures))
    raise WordUnavailable("every Word binding failed:\n  " + "\n  ".join(failures))
