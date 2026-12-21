import io
import json
import zipfile
from types import SimpleNamespace

import pytest
from openpyxl import load_workbook

from excel_coach.batch import export_feedback, export_results, grade_zip, student_from_filename
from excel_coach.checks import run_checks
from excel_coach.grading import grade_submission
from excel_coach.grading.claude import grade_with_claude
from excel_coach.grading.groq_grader import grade_with_groq
from excel_coach.inspect_workbook import inspect_workbook
from excel_coach.modules import build, from_code
from excel_coach.modules.base import parse_code
from excel_coach.samples import demo_class_zip, lookup_submission, summary_submission
from excel_coach.validation import validate_upload
from excel_coach.workbooks import csv_bundle, starter_workbook


@pytest.fixture(autouse=True)
def fresh_memory():
    from excel_coach.grading.memory import forget_all

    forget_all()


# ---------- generation ----------

def test_same_seed_same_assignment():
    a, b = build("M2", 4242), build("M2", 4242)
    assert a.prompt_markdown == b.prompt_markdown
    for name in a.tables:
        assert a.tables[name].equals(b.tables[name])


def test_whole_class_shares_one_assignment():
    a, b = from_code("M2-4242"), from_code("m2-4242")
    assert a.prompt_markdown == b.prompt_markdown and a.fingerprint_values == b.fingerprint_values
    assert build("M2", 4243).fingerprint_values != a.fingerprint_values


@pytest.mark.parametrize("module", ["M2", "M3"])
def test_prompt_never_names_a_method(module):
    for seed in range(20):
        text = build(module, seed).prompt_markdown.upper()
        for word in ("VLOOKUP", "XLOOKUP", "INDEX", "MATCH", "PIVOT", "SUMIFS"):
            assert word not in text


def test_lookup_module_always_has_unmatched_rows():
    for seed in range(30):
        assert len(build("M2", seed).orphan_keys) >= 3


def test_codes_round_trip_and_reject_garbage():
    assert parse_code("m2-123") == ("M2", 123)
    with pytest.raises(ValueError):
        parse_code("hello")
    with pytest.raises(ValueError):
        parse_code("M2-123-P")  # one assignment per class, no per-student codes


def test_downloads_open_cleanly():
    a = build("M3", 99)
    wb = load_workbook(io.BytesIO(starter_workbook(a)))
    assert wb.sheetnames == ["Instructions", "Sales"]
    names = zipfile.ZipFile(io.BytesIO(csv_bundle(a))).namelist()
    assert "Sales.csv" in names


# ---------- validation ----------

@pytest.mark.parametrize("name,data,needle", [
    ("work.csv", b"a,b\n1,2\n", "CSV"),
    ("work.xls", b"\xd0\xcf\x11\xe0junk", "97-2003"),
    ("work.xlsx", b"\xd0\xcf\x11\xe0junk", "password"),
    ("work.xlsx", b"not a zip at all", "not a real Excel"),
    ("work.xlsx", b"", "empty"),
])
def test_bad_uploads_are_rejected_with_a_reason(name, data, needle):
    result = validate_upload(name, data)
    assert not result.ok and needle in result.errors[0]


def test_work_for_another_assignment_is_warned():
    mine, other = build("M2", 7), build("M2", 8)
    result = validate_upload("w.xlsx", lookup_submission(other, "vlookup"), mine)
    assert result.ok and any("does not seem to contain" in w for w in result.warnings)


# ---------- checks and offline grading ----------

@pytest.fixture(scope="module")
def m2():
    return build("M2", 12345)


def _grade(assignment, style):
    return grade_submission(assignment, f"{style}.xlsx", lookup_submission(assignment, style), use_ai=False).report


def test_any_correct_method_gets_full_marks_on_results(m2):
    for style in ("vlookup", "xlookup"):
        report = _grade(m2, style)
        scores = {c.key: c for c in report.criteria}
        assert scores["row_results"].points == scores["row_results"].max_points
        assert scores["summary"].points == scores["summary"].max_points
        assert scores["missing_keys"].points == scores["missing_keys"].max_points


def test_ranking_matches_quality(m2):
    totals = {s: _grade(m2, s).total for s in ("vlookup", "indexmatch", "pasted", "wrongmath")}
    assert totals["vlookup"] > totals["indexmatch"] > totals["pasted"] > totals["wrongmath"]


def test_raw_na_errors_are_noticed(m2):
    data = lookup_submission(m2, "indexmatch")
    checks = run_checks(m2, inspect_workbook(data, {k: list(v.columns) for k, v in m2.tables.items()}))
    assert checks.error_cells > 0 and checks.orphans_flagged is False


def test_pasted_values_are_not_live(m2):
    report = _grade(m2, "pasted")
    assert {c.key: c.points for c in report.criteria}["live_work"] == 0


def test_summary_module_grades():
    a = build("M3", 555)
    good = grade_submission(a, "g.xlsx", summary_submission(a, "sumifs"), use_ai=False).report
    pasted = grade_submission(a, "p.xlsx", summary_submission(a, "pasted"), use_ai=False).report
    assert all(c.points == c.max_points for c in good.criteria if c.key in ("region_totals", "monthly", "top_reps"))
    assert good.total > pasted.total


# ---------- batch ----------

def test_student_id_comes_from_filename():
    assert student_from_filename("folder/asu1234_final v2.xlsx") == "asu1234"
    assert student_from_filename("solo.xlsx") == "solo"


def test_batch_grades_a_class():
    code = "M2-24680"
    data = demo_class_zip(from_code(code))
    rows = grade_zip(code, data, use_ai=False, workers=2)
    by_student = {r.student: r.result for r in rows}
    assert len(rows) == 6
    assert by_student["asu1006"].report is None  # the CSV
    assert by_student["asu1001"].report.percent > 90
    assert not by_student["asu1001"].validation.warnings
    assert load_workbook(io.BytesIO(export_results(rows))).sheetnames == ["Grades", "Feedback"]
    assert len(zipfile.ZipFile(io.BytesIO(export_feedback(rows))).namelist()) == 6


# ---------- AI grader (with a stand-in client, no network) ----------

class FakeClient:
    def __init__(self, payload, stop_reason="end_turn"):
        self.calls = []
        self._payload, self._stop = payload, stop_reason
        self.beta = SimpleNamespace(messages=SimpleNamespace(create=self._create))

    def _create(self, **kwargs):
        self.calls.append(kwargs)
        return SimpleNamespace(stop_reason=self._stop, model=kwargs["model"],
                               content=[SimpleNamespace(type="text", text=json.dumps(self._payload))])


def test_claude_grader_clamps_scores_and_sends_evidence(m2):
    data = lookup_submission(m2, "xlookup")
    evidence = inspect_workbook(data, {k: list(v.columns) for k, v in m2.tables.items()})
    checks = run_checks(m2, evidence)
    payload = {
        "criteria": [{"key": c.key, "points": 999, "comment": "ok"} for c in m2.rubric[:-1]],
        "summary": "Nice work.", "strengths": ["a"], "next_steps": ["b"],
        "method_detected": "XLOOKUP", "needs_human_review": False, "review_reason": "",
    }
    client = FakeClient(payload)
    report = grade_with_claude(m2, evidence, checks, client=client)
    sent = client.calls[0]
    assert sent["model"] == "claude-opus-5-5"
    assert "XLOOKUP" in sent["messages"][0]["content"]  # the workbook dump reached the model
    assert sent["output_config"]["format"]["type"] == "json_schema"
    assert all(c.points <= c.max_points for c in report.criteria)
    assert report.needs_review  # the last criterion was skipped, so a human should look


def test_refusal_falls_back_to_offline_grader(m2):
    client = FakeClient({}, stop_reason="refusal")
    result = grade_submission(m2, "x.xlsx", lookup_submission(m2, "vlookup"), provider="claude", client=client)
    assert result.report.grader.startswith("Offline")
    assert result.report.needs_review and "declined" in result.report.review_reason


# ---------- Groq grader (with a stand-in client, no network) ----------

class FakeGroq:
    """Mimics groq.Groq. Optionally rejects strict JSON schema like models that lack support."""

    def __init__(self, reply, reject_schema=False, finish="stop"):
        self.calls = []
        self._reply, self._reject, self._finish = reply, reject_schema, finish
        self.chat = SimpleNamespace(completions=SimpleNamespace(create=self._create))

    def _create(self, **kwargs):
        import groq
        import httpx

        self.calls.append(kwargs)
        if self._reject and kwargs["response_format"]["type"] == "json_schema":
            req = httpx.Request("POST", "https://api.groq.com/openai/v1/chat/completions")
            raise groq.BadRequestError("json_schema not supported", response=httpx.Response(400, request=req),
                                       body=None)
        msg = SimpleNamespace(content=self._reply)
        return SimpleNamespace(model=kwargs["model"], choices=[SimpleNamespace(message=msg, finish_reason=self._finish)])


def _payload(rubric, points=10):
    return {
        "criteria": [{"key": c.key, "points": points, "comment": "ok"} for c in rubric],
        "summary": "Good job.", "strengths": ["s"], "next_steps": ["n"],
        "method_detected": "VLOOKUP", "needs_human_review": False, "review_reason": "",
    }


def _evidence(a, style):
    data = lookup_submission(a, style)
    ev = inspect_workbook(data, {k: list(v.columns) for k, v in a.tables.items()})
    return ev, run_checks(a, ev)


def test_groq_grader_uses_strict_schema_and_shortens_dump(m2, monkeypatch):
    monkeypatch.setenv("GROQ_MAX_PREVIEW_CHARS", "500")
    ev, checks = _evidence(m2, "vlookup")
    client = FakeGroq(json.dumps(_payload(m2.rubric)))
    report = grade_with_groq(m2, ev, checks, client=client)
    sent = client.calls[0]
    assert sent["model"] == "openai/gpt-oss-120b"
    assert sent["temperature"] == 0 and sent["seed"]  # repeat runs should agree
    assert sent["response_format"]["json_schema"]["strict"] is True
    assert "shortened to fit" in sent["messages"][1]["content"]
    assert report.total == 10 * len(m2.rubric) and report.grader.startswith("Groq")


def test_groq_falls_back_to_json_mode_and_tolerates_extra_text(m2):
    ev, checks = _evidence(m2, "xlookup")
    reply = "Here you go:\n" + json.dumps(_payload(m2.rubric, points=5)) + "\nThanks!"
    client = FakeGroq(reply, reject_schema=True)
    report = grade_with_groq(m2, ev, checks, client=client)
    assert [c["response_format"]["type"] for c in client.calls] == ["json_schema", "json_object"]
    assert report.total == 5 * len(m2.rubric)


def test_groq_truncated_reply_falls_back_to_offline(m2):
    client = FakeGroq('{"criteria": [', finish="length")
    result = grade_submission(m2, "x.xlsx", lookup_submission(m2, "vlookup"), provider="groq", client=client)
    assert result.report.grader.startswith("Offline") and "cut off" in result.report.review_reason


def test_provider_auto_detection(monkeypatch):
    from excel_coach.grading import active_provider

    for var in ("EXCEL_COACH_PROVIDER", "GROQ_API_KEY", "ANTHROPIC_API_KEY", "ANTHROPIC_AUTH_TOKEN"):
        monkeypatch.delenv(var, raising=False)
    assert active_provider() == "offline"
    monkeypatch.setenv("ANTHROPIC_API_KEY", "x")
    assert active_provider() == "claude"
    monkeypatch.setenv("GROQ_API_KEY", "x")
    assert active_provider() == "groq"
    monkeypatch.setenv("EXCEL_COACH_PROVIDER", "offline")
    assert active_provider() == "offline"


def test_typed_values_are_capped_even_if_the_model_is_generous(m2):
    ev, checks = _evidence(m2, "pasted")
    generous = {**_payload(m2.rubric), "criteria": [{"key": c.key, "points": c.points, "comment": "great"}
                                                    for c in m2.rubric]}
    report = grade_with_groq(m2, ev, checks, client=FakeGroq(json.dumps(generous)))
    scores = {c.key: c for c in report.criteria}
    assert scores["row_results"].points == 17.5 and "Capped" in scores["row_results"].comment
    assert scores["summary"].points == 12.5
    assert scores["live_work"].points == 0


def test_hiding_errors_with_zero_is_not_flagging(m2):
    _, checks = _evidence(m2, "wrongmath")  # uses IFERROR(..., 0)
    assert checks.error_cells == 0 and checks.orphans_flagged is False


# ---------- API settings ----------

@pytest.fixture
def clean_settings(tmp_path, monkeypatch):
    from excel_coach import settings

    monkeypatch.setattr(settings, "CONFIG_PATH", tmp_path / "config.json")
    for var in ("EXCEL_COACH_PROVIDER", "GROQ_API_KEY", "GROQ_MODEL", "ANTHROPIC_API_KEY", "ANTHROPIC_AUTH_TOKEN"):
        monkeypatch.delenv(var, raising=False)
    return settings


def test_settings_priority_session_then_saved_then_env(clean_settings, monkeypatch):
    s = clean_settings
    assert s.resolve().provider == "offline"
    monkeypatch.setenv("GROQ_API_KEY", "env-key-1234")
    r = s.resolve()
    assert (r.provider, r.api_key, r.source, r.model) == ("groq", "env-key-1234", "environment", "openai/gpt-oss-120b")
    s.save("groq", "saved-key-5678", "openai/gpt-oss-20b")
    r = s.resolve()
    assert (r.api_key, r.source, r.model) == ("saved-key-5678", "saved on this computer", "openai/gpt-oss-20b")
    r = s.resolve({"provider": "groq", "groq": {"api_key": "typed-key-9999"}})
    assert (r.api_key, r.source) == ("typed-key-9999", "this session")
    assert s.mask(r.api_key) == "...9999"
    assert s.resolve({"provider": "offline"}).label == "Offline rule-based grader"


def test_saved_key_file_is_private_and_can_be_forgotten(clean_settings):
    import stat as st_mod

    s = clean_settings
    s.save("groq", "secret-abcdef", None)
    assert st_mod.S_IMODE(s.CONFIG_PATH.stat().st_mode) == 0o600
    s.forget()
    assert not s.CONFIG_PATH.exists() and s.resolve().provider == "offline"


def test_connection_check_reports_bad_model(clean_settings, monkeypatch):
    s = clean_settings
    fake = SimpleNamespace(models=SimpleNamespace(list=lambda: SimpleNamespace(
        data=[SimpleNamespace(id="openai/gpt-oss-120b"), SimpleNamespace(id="openai/gpt-oss-20b")])))
    monkeypatch.setattr(s, "make_client", lambda settings: fake)
    ok, msg = s.test_connection(s.AISettings("groq", "k", "openai/gpt-oss-120b", "this session"))
    assert ok
    ok, msg = s.test_connection(s.AISettings("groq", "k", "no-such-model", "this session"))
    assert not ok and "openai/gpt-oss-20b" in msg


# ---------- Canvas file names and the "nothing correct" limit ----------

def test_canvas_file_names():
    a = from_code("M2-24680")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("doejane_123_456_hw.xlsx", lookup_submission(a, "vlookup"))
        zf.writestr("roejohn_LATE_124_457_final-1.xlsx", lookup_submission(a, "xlookup"))
    rows = grade_zip("M2-24680", buf.getvalue(), use_ai=False)
    assert [r.student for r in rows] == ["doejane", "roejohn"]
    assert all(r.result.report.percent > 90 for r in rows)


def test_generous_model_is_limited_when_nothing_is_correct(m2):
    ev, checks = _evidence(m2, "wrongmath")
    generous = {**_payload(m2.rubric), "criteria": [{"key": c.key, "points": c.points, "comment": "great"}
                                                    for c in m2.rubric]}
    report = grade_with_groq(m2, ev, checks, client=FakeGroq(json.dumps(generous)))
    scores = {c.key: c.points for c in report.criteria}
    assert scores["row_results"] <= 35 * 0.25 and scores["summary"] == 5
    assert report.needs_review and "disagree" in report.review_reason


# ---------- case grading (with a stand-in client, no network) ----------

def _case_reply(quotes, level="good", **extra):
    from excel_coach.cases import FRAMEWORK_TASKS

    return json.dumps({"tasks": [{"key": t.key, "quote": q, "level": level, "comment": "ok"}
                                 for t, q in zip(FRAMEWORK_TASKS, quotes)],
                       "summary": "s", "strengths": [], "next_steps": [], "needs_human_review": False,
                       "review_reason": "", **extra})


def test_case_zip_combines_word_and_excel_per_student():
    from excel_coach.case_samples import SAMPLE_CASE, sample_case_zip
    from excel_coach.cases import grade_everyone

    client = FakeGroq(_case_reply(["", "", "", ""], level="none"))
    rows = grade_everyone(SAMPLE_CASE, [("class.zip", sample_case_zip())], "groq", client)
    assert [r.student for r in rows] == ["shortshay", "strongsam", "trickytaylor"]
    assert rows[1].result.report.method_detected == "Word + Excel"
    sent = client.calls[1]["messages"][1]["content"]
    assert "fell 18%" in sent and "Drop by cafe" in sent and "strongsam" not in sent
    assert load_workbook(io.BytesIO(export_results(rows))).sheetnames == ["Grades", "Feedback"]


def test_case_quotes_are_checked_against_the_work():
    from excel_coach.case_samples import SAMPLE_CASE, WEAK, _word
    from excel_coach.cases import grade_case

    real = "They should do more marketing on social media"
    client = FakeGroq(_case_reply([real, "a forecast with 95% confidence", "", real], level="full"))
    report = grade_case(SAMPLE_CASE, [("w.docx", _word(WEAK))], "groq", client).report
    assert all(c.points == 25 for c in report.criteria)  # full marks, worked out by code
    assert "Based on" in report.criteria[0].comment and "not found" in report.criteria[1].comment
    assert report.needs_review
    assert "quote not found for Analytical design" in report.review_reason
    assert "no quote given for Data strategy" in report.review_reason
    assert "Problem framing" not in report.review_reason


def test_long_case_retries_shorter_and_says_so():
    import groq
    import httpx
    from excel_coach.case_samples import SAMPLE_CASE, _word
    from excel_coach.cases import grade_case

    fake = FakeGroq(_case_reply(["alpha beta"] * 4))
    answer = fake.chat.completions.create

    def picky(**kw):
        if len(kw["messages"][1]["content"]) > 15_000:
            fake.calls.append(kw)
            req = httpx.Request("POST", "https://api.groq.com")
            raise groq.APIStatusError("too large", response=httpx.Response(413, request=req), body=None)
        return answer(**kw)

    fake.chat.completions.create = picky
    report = grade_case(SAMPLE_CASE, [("w.docx", _word([("Text", "alpha beta " * 3000)]))], "groq", fake).report
    assert len(fake.calls) == 2 and report.needs_review and "read only the first" in report.review_reason


def test_case_bad_files_and_ai_failures_never_get_a_score():
    from excel_coach.case_samples import SAMPLE_CASE, WEAK, _word
    from excel_coach.cases import grade_case

    for name, data in [("a.pdf", b"%PDF"), ("a.docx", b"nope"), ("a.docx", b""), ("a.doc", b"x")]:
        result = grade_case(SAMPLE_CASE, [(name, data)], "groq", FakeGroq("{}"))
        assert result.report is None and result.validation.errors
    result = grade_case(SAMPLE_CASE, [("w.docx", _word(WEAK))], "groq", FakeGroq("{", finish="length"))
    assert result.report is None and "cut off" in result.validation.errors[0]


def test_no_rubric_needed_the_ai_suggests_one_list():
    from excel_coach.cases import Case, suggest_tasks

    reply = {"tasks": [{"title": "Clear problem", "points": 10, "looks_for": "a"},
                       {"title": "Sound analysis", "points": 10, "looks_for": "b"},
                       {"title": "Clear problem", "points": 10, "looks_for": "repeat"},
                       {"title": "Useful advice", "points": 10, "looks_for": "c"}]}
    client = FakeGroq(json.dumps(reply))
    tasks = suggest_tasks(Case("", "Why did sales fall?", []), "groq", client)
    assert [t.title for t in tasks] == ["Clear problem", "Sound analysis", "Useful advice"]
    assert sum(t.points for t in tasks) == 100
    assert "Why did sales fall?" in client.calls[0]["messages"][1]["content"]


def test_grading_any_assignment_uses_facts_and_no_answer_key(m2):
    from excel_coach.case_samples import SAMPLE_CASE
    from excel_coach.cases import grade_everyone

    client = FakeGroq(_case_reply(["", "", "", ""], level="none"))
    rows = grade_everyone(SAMPLE_CASE, [("a_1_2_x.xlsx", lookup_submission(m2, "indexmatch"))], "groq", client)
    system, user = (m["content"] for m in client.calls[0]["messages"])
    assert "There is no answer key" in system and "different method" in system
    assert "Excel functions used" in user and "show an Excel error" in user and "reference_notes" not in user
    assert rows[0].student == "a"


def test_assignment_can_come_from_files():
    from excel_coach.case_samples import _word
    from excel_coach.cases import assignment_text

    text, errors = assignment_text("Typed part", [("q.docx", _word([("Text", "Question from Word")])), ("x.docx", b"no")])
    assert "Typed part" in text and "Question from Word" in text and len(errors) == 1


def test_broken_zip_is_explained():
    from excel_coach.batch import read_uploads

    with pytest.raises(ValueError, match="could not be opened"):
        read_uploads([("class.zip", b"nope")])


def test_same_work_always_gets_exactly_the_same_score():
    from excel_coach.case_samples import SAMPLE_CASE, WEAK, _word
    from excel_coach.cases import Case, grade_case

    work = _word(WEAK)
    moody = [FakeGroq(_case_reply(["coffee"] * 4, level=level)) for level in ("weak", "full", "none", "good")]
    first = grade_case(SAMPLE_CASE, [("ann_1_2_x.docx", work)], "groq", moody[0]).report
    # Graded again, and handed in by someone else under another name: the changed mind never matters.
    for client, name in zip(moody[1:], ("ann_1_2_x.docx", "bob_3_4_y.docx", "cy_5_6_z.docx")):
        again = grade_case(SAMPLE_CASE, [(name, work)], "groq", client).report
        assert again == first and not client.calls
    # A different grading list is a new question, so it is graded fresh.
    other = Case("", SAMPLE_CASE.instructions, SAMPLE_CASE.tasks[:2])
    assert grade_case(other, [("ann_1_2_x.docx", work)], "groq", moody[1]).report.total == 50
    assert len(moody[1].calls) == 1


def test_failed_grading_is_not_kept():
    from excel_coach.case_samples import SAMPLE_CASE, WEAK, _word
    from excel_coach.cases import grade_case

    files = [("a.docx", _word(WEAK))]
    assert grade_case(SAMPLE_CASE, files, "groq", FakeGroq("{", finish="length")).report is None
    assert grade_case(SAMPLE_CASE, files, "groq", FakeGroq(_case_reply(["coffee"] * 4))).report.total == 75


def test_practice_assignments_also_keep_their_score(m2):
    data = lookup_submission(m2, "vlookup")
    one = grade_submission(m2, "a.xlsx", data, provider="groq", client=FakeGroq(json.dumps(_payload(m2.rubric, 5))))
    two = grade_submission(m2, "b.xlsx", data, provider="groq", client=FakeGroq(json.dumps(_payload(m2.rubric, 9))))
    assert one.report.total == two.report.total


# ---------- screens ----------

def test_every_page_opens(clean_settings):
    from streamlit.testing.v1 import AppTest

    app = AppTest.from_file("../app.py", default_timeout=60).run()
    assert not app.exception
    for page in app.sidebar.radio[0].options:
        app.sidebar.radio[0].set_value(page).run()
        assert not app.exception, page
