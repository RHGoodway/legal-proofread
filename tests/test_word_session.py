"""word_session.py: Word is driven in a process of its own, and the user's Word is never joined,
changed or quit. Every test hands in a fake Word through the `app_factories` seam; no Office is
needed."""
import importlib.util
import sys
import types
from pathlib import Path

import pytest

_P = Path(__file__).resolve().parents[1] / "proofread" / "scripts" / "word_session.py"
_spec = importlib.util.spec_from_file_location("test_word_session_mod", _P)
ws = importlib.util.module_from_spec(_spec)
sys.modules["test_word_session_mod"] = ws
_spec.loader.exec_module(ws)


class FakeDocument:
    def __init__(self, path, kwargs):
        self.path = path
        self.open_kwargs = kwargs
        self.closed_with = None

    def Close(self, how):
        self.closed_with = how


class FakeDocuments:
    def __init__(self, app):
        self._app = app

    @property
    def Count(self):
        return self._app.already_open + sum(d.closed_with is None for d in self._app.opened)

    def Open(self, path, **kwargs):
        self._app.alerts_when_opened = self._app.DisplayAlerts
        doc = FakeDocument(path, kwargs)
        self._app.opened.append(doc)
        return doc


class FakeWord:
    """Records what was done to it. A Word started by automation is hidden with nothing open; the
    user's own Word is visible, or has documents open."""

    def __init__(self, fail_on=None, *, visible=False, already_open=0):
        self.Visible = visible
        self.already_open = already_open
        self.DisplayAlerts = "unset"
        self.alerts_when_opened = None
        self.opened = []
        self.quit_calls = 0
        self.Documents = FakeDocuments(self)
        self._fail_on = fail_on

    def Quit(self):
        self.quit_calls += 1


def factory_for(app, name="fake"):
    def _factory():
        if app._fail_on == "dispatch":
            raise OSError("COM server unavailable")
        return app
    _factory.__name__ = name
    return _factory


@pytest.fixture
def src(tmp_path):
    p = tmp_path / "Draft agreement.docx"
    p.write_bytes(b"PK\x03\x04 not really a docx")
    return p


def test_the_session_runs_and_quit_is_always_called():
    app = FakeWord()
    assert ws.with_word(lambda a: "done", app_factories=[factory_for(app)]) == "done"
    assert app.quit_calls == 1


def test_quit_runs_even_when_the_work_raises():
    app = FakeWord()
    with pytest.raises(ws.WordUnavailable, match="boom"):
        ws.with_word(lambda a: (_ for _ in ()).throw(ValueError("boom")),
                     app_factories=[factory_for(app)], attempts=1, pause=0)
    assert app.quit_calls == 1


def test_word_is_given_a_copy_alerts_off_safe_flags_closed_unsaved(src):
    app = FakeWord()
    seen = {}

    def work(a):
        with ws.opened_copy(a, src) as doc:
            seen.update(path=doc.path, kwargs=doc.open_kwargs)
    ws.with_word(work, app_factories=[factory_for(app)])
    assert app.alerts_when_opened == ws.WD_ALERTS_NONE
    assert seen["path"] != str(src) and Path(seen["path"]).name == src.name
    assert str(src.parent) not in seen["path"]
    assert not Path(seen["path"]).parent.exists(), "the temporary copy was left behind"
    k = seen["kwargs"]
    assert k["ReadOnly"] is True and k["AddToRecentFiles"] is False
    assert k["Visible"] is False and k["ConfirmConversions"] is False
    assert app.opened[0].closed_with == ws.WD_DO_NOT_SAVE_CHANGES


def test_the_temporary_copy_goes_when_the_work_fails(src):
    app = FakeWord()
    seen = {}

    def work(a):
        with ws.opened_copy(a, src) as doc:
            seen.update(path=doc.path)
            raise ZeroDivisionError("no")
    with pytest.raises(ws.WordUnavailable):
        ws.with_word(work, app_factories=[factory_for(app)], attempts=1, pause=0)
    assert seen and not Path(seen["path"]).parent.exists()


def test_a_binding_that_cannot_be_created_falls_through_to_the_next():
    bad, good = FakeWord(fail_on="dispatch"), FakeWord()
    out = ws.with_word(lambda a: "second binding",
                       app_factories=[factory_for(bad, "dispatchex"), factory_for(good, "late_bound")],
                       attempts=2, pause=0)
    assert out == "second binding" and good.quit_calls == 1 and bad.quit_calls == 0


def test_every_binding_failing_raises_with_every_failure():
    b1, b2 = FakeWord(fail_on="dispatch"), FakeWord(fail_on="dispatch")
    with pytest.raises(ws.WordUnavailable) as ex:
        ws.with_word(lambda a: None, app_factories=[factory_for(b1, "one"), factory_for(b2, "two")],
                     attempts=2, pause=0)
    msg = str(ex.value)
    assert msg.count("attempt") == 4 and "one" in msg and "two" in msg


def test_one_comparison_the_words_by_default_the_callers_options_on_top():
    class Comparing:
        def CompareDocuments(self, **kw):
            self.kw = kw
            return "result"
    app = Comparing()
    assert ws.compare(app, "a", "b", "Proofread", CompareWhitespace=True) == "result"
    kw = app.kw
    assert (kw["OriginalDocument"], kw["RevisedDocument"], kw["RevisedAuthor"]) == ("a", "b", "Proofread")
    assert kw["CompareWhitespace"] is True and kw["CompareFormatting"] is False
    assert kw["Destination"] == ws.WD_COMPARE_DESTINATION_NEW and kw["IgnoreAllComparisonWarnings"] is True
    assert not hasattr(app, "UserName"), "Word's user name is never set"


@pytest.mark.parametrize("theirs", [dict(visible=True), dict(already_open=2)], ids=["visible", "documents open"])
def test_a_joined_word_is_refused_untouched_and_never_quit(theirs):
    users, ours = FakeWord(**theirs), FakeWord()
    out = ws.with_word(lambda a: "ours", app_factories=[factory_for(users, "joined"), factory_for(ours, "fresh")],
                       attempts=2, pause=0)
    assert out == "ours" and ours.quit_calls == 1
    assert users.quit_calls == 0, "the user's Word was quit"
    assert users.DisplayAlerts == "unset", "a setting was changed on the user's Word"
    assert users.opened == [], "a document was opened in the user's Word"


def test_joining_with_nothing_else_to_try_is_an_error_not_a_quit():
    users = FakeWord(already_open=1)
    with pytest.raises(ws.WordUnavailable, match="joined a running Word"):
        ws.with_word(lambda a: None, app_factories=[factory_for(users)], attempts=1, pause=0)
    assert users.quit_calls == 0


def test_a_failure_of_the_work_is_not_handed_to_another_binding():
    first, second = FakeWord(), FakeWord()

    def unreadable(app):
        raise OSError("Word was unable to read this document")
    with pytest.raises(ws.WordUnavailable) as ex:
        ws.with_word(unreadable, app_factories=[factory_for(first, "one"), factory_for(second, "two")],
                     attempts=2, pause=0)
    msg = str(ex.value)
    assert "unable to read" in msg and "two" not in msg
    assert first.quit_calls == 2 and second.quit_calls == 0


def test_the_stale_cache_attribute_error_still_falls_through():
    first, second = FakeWord(), FakeWord()

    def stale(app):
        if app is first:
            raise AttributeError("<unknown>.SaveAs")
        return "late bound"
    out = ws.with_word(stale, app_factories=[factory_for(first, "one"), factory_for(second, "two")],
                       attempts=1, pause=0)
    assert out == "late bound" and first.quit_calls == 1


def test_a_fatal_failure_is_raised_at_once():
    app = FakeWord()
    with pytest.raises(ImportError):
        ws.with_word(lambda a: (_ for _ in ()).throw(ImportError("no pywin32")),
                     app_factories=[factory_for(app), factory_for(FakeWord())], fatal=(ImportError,), pause=0)
    assert app.quit_calls == 1


def test_the_late_bound_binding_creates_its_own_word_and_never_joins_one(monkeypatch):
    """It must not pass the name to dynamic.Dispatch, which connects to a running Word first."""
    calls = {}
    fake_pythoncom = types.SimpleNamespace(
        CLSCTX_LOCAL_SERVER=4, IID_IDispatch="IID_IDispatch",
        CoCreateInstance=lambda clsid, outer, ctx, iid: calls.update(create=(clsid, ctx, iid)) or "new-word",
        connect=lambda *a: calls.update(connect=a))
    fake_pywintypes = types.SimpleNamespace(IID=lambda progid: f"clsid:{progid}")
    fake_dynamic = types.SimpleNamespace(Dispatch=lambda obj: calls.update(wrapped=obj) or "wrapped")
    fake_client = types.SimpleNamespace(dynamic=fake_dynamic)
    for name, mod in {"pythoncom": fake_pythoncom, "pywintypes": fake_pywintypes,
                      "win32com": types.SimpleNamespace(client=fake_client),
                      "win32com.client": fake_client, "win32com.client.dynamic": fake_dynamic}.items():
        monkeypatch.setitem(sys.modules, name, mod)
    assert ws.late_bound_factory() == "wrapped"
    assert calls["create"] == ("clsid:Word.Application", 4, "IID_IDispatch")
    assert calls["wrapped"] == "new-word" and "connect" not in calls
