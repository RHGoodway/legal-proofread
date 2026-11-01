"""Drive Word without touching the user's own Word.

Windows and Microsoft Word only, through pywin32; the proofreader needs it for the copy with
tracked changes, and for nothing else.

* **The Word process is dedicated and disposable.** `DispatchEx` starts a new one, so the
  user's own Word session is neither joined nor closed by our `Quit`.
* **Two bindings, in order of preference.** `DispatchEx` first; a late-bound `dynamic.Dispatch`
  behind it, which never consults the generated `gen_py` cache and so cannot inherit the
  stale-cache corruption that produces `AttributeError: Open.SaveAs`.
* **Alerts are silenced before any document is opened,** since an unattended run has no one to
  dismiss a dialog.
* **Word is handed a copy, never the original,** so a document open in the user's Word, or
  mid-sync, cannot block the work.
* **`Quit` is in `finally`,** so no Word process is left behind.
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
    """Every binding failed. Carries what each one said: the useful diagnosis is usually the first."""


def dispatchex_factory():
    import win32com.client as _w32
    return _w32.DispatchEx(WORD_PROGID)


def late_bound_factory():
    import win32com.client.dynamic as _dyn
    return _dyn.Dispatch(WORD_PROGID)


def word_app_factories() -> list[Callable[[], object]]:
    return [dispatchex_factory, late_bound_factory]


@contextmanager
def word_session(app_factory: Callable[[], object]) -> Iterator[object]:
    """A Word application, alerts silenced, quit on the way out whatever happens."""
    app = app_factory()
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
    tries, since a busy Word rejects calls; an exhausted binding falls through to the next.
    `fatal` names exception types that abort at once instead of being retried. Raises
    :class:`WordUnavailable` with every failure if no binding works."""
    factories = list(app_factories) if app_factories is not None else word_app_factories()
    failures: list[str] = []
    for factory in factories:
        label = getattr(factory, "__name__", repr(factory))
        for attempt in range(1, attempts + 1):
            try:
                with word_session(factory) as app:
                    return fn(app)
            except fatal:
                raise
            except Exception as exc:                           # noqa: BLE001
                failures.append(f"{label} attempt {attempt}: {type(exc).__name__}: {exc}")
                if attempt < attempts:
                    time.sleep(pause)
    raise WordUnavailable("every Word binding failed:\n  " + "\n  ".join(failures))
