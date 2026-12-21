# Excel Coach (Oteng demo)

An MVP for open-ended Excel assignments with AI-assisted grading.

Instructors generate a realistic business problem with synthetic data. Students solve it in Excel
**however they like** and upload their workbook. The app checks that the file is a real Excel
workbook, finds out whether the right numbers are in it, checks that the work is live (formulas,
pivots, queries) rather than typed in, and writes feedback like a teaching assistant would.
Instructors can also grade a whole class from a single zip file.

## What the meeting asked for, and where it lives

| Requirement from the meeting | How this MVP handles it |
|---|---|
| Students can submit Excel | Students submit on Canvas. The instructor uploads the class zip, or single files. |
| Validation check that it was submitted in Excel | `excel_coach/validation.py` rejects CSV, old `.xls`, Numbers, PDFs, renamed files and password-protected files, each with a plain-English fix. |
| Agent should not be deterministic | The grader judges results, not one method, so VLOOKUP, XLOOKUP, INDEX/MATCH, SUMIFS, pivots or Power Query can all earn full marks. An AI model writes the feedback. The same work always gets the same score. |
| Open-ended, do not tell them to use a pivot table | Prompts describe a business question only. A test makes sure no prompt ever names a function. |
| Synthetic data that works with VLOOKUP, XLOOKUP, INDEX/MATCH | Module 2 generates two related tables in three business scenarios (retail, HR, logistics), including a few unmatched codes to test error handling. |
| Depends on the module | Modules are plug-ins. Module 2 (combining tables) and Module 3 (summarizing a large table) are included. |
| Any assignment, graded without one right answer | "Grade any assignment" page: any question plus the Canvas zip. |
| Case-based assignments | The same page. "Use the course framework" fills in the four framework tasks. |
| Upload CSV | Students can download their data as an `.xlsx` or as CSV files. Submissions must be `.xlsx`, because a CSV cannot hold formulas and the grader needs to see how the answer was built. |
| Zip file for multiple student assessments, outside Canvas | Both grading pages take the Canvas zip, get a gradebook (`.xlsx`) and a zip of per-student feedback. |
| First try with Codex, then CreateAI | Built with Claude Code. Grades with Groq's free tier by default. Each AI provider is one small file, so ASU CreateAI can be added later (see below). |

## Quick start

```bash
pip install -r requirements.txt
streamlit run app.py
```

Then open http://localhost:8501.

**Turning on the AI grader.** Without a key the app uses an offline rule-based grader, which is good
at "are the numbers right" but only gives placeholder scores for clarity and written answers. For the
full AI grader:

1. Get a free API key at https://console.groq.com/keys.
2. Open the app's **AI settings** page, paste the key, and click **Save and use**.

The page checks the key with Groq before saving (a free call that lists models, so no tokens are used)
and tells you if the key or model name is wrong. Tick **Remember on this computer** to keep the key
between restarts. It is saved to `~/.excel_coach/config.json`, readable only by you, never in the
project folder. That option only appears when the app is opened on the same computer it runs on, so a
hosted copy never stores anyone's key. **Forget the key saved on this computer** deletes it.

You can still use environment variables instead, which is handy for servers:

```bash
export GROQ_API_KEY=...                    # free at console.groq.com
export GROQ_MODEL=openai/gpt-oss-120b      # optional, this is the default
```

A key typed into the AI settings page wins over a saved key, which wins over environment variables.

Optional settings:

| Variable | What it does |
|---|---|
| `GROQ_MODEL` | Any Groq chat model. Models without strict JSON schema support are handled automatically. If Groq retires the default, set this to a current model from the Groq console. |
| `GROQ_MAX_PREVIEW_CHARS` | How much of each workbook is sent to the model (default 12000 characters, sized for free-tier limits). |
| `EXCEL_COACH_PROVIDER` | Force `groq`, `claude` or `offline`. By default: Groq if `GROQ_API_KEY` is set, then Claude if `ANTHROPIC_API_KEY` is set, otherwise offline. |
| `ANTHROPIC_API_KEY`, `CLAUDE_MODEL` | Optional paid alternative: grade with Claude instead of Groq. |

**Free tier limits.** Groq's free tier caps tokens per minute and per day. Each submission sends a few
thousand tokens, so a whole class may hit the daily cap. When that happens the app does not crash: the
submission is graded by the offline grader and flagged "needs review". Batch grading runs one file at a
time on Groq to stay under the per-minute limit.

**Keep keys out of the repo.** Set them in your terminal, or as top-level entries in `.streamlit/secrets.toml`
(already ignored by git; Streamlit exposes them as environment variables), never in the code. This repository is public.

## The screens

| Page | What it does |
|---|---|
| Grade any assignment | The main page. Give it any question plus the Canvas zip (Word, Excel or both). No answer key or rubric needed. Needs the AI on. |
| Create a practice assignment | Writes an open-ended Excel problem with made-up data. Holds its rubric and answer key. |
| Grade a practice assignment | Grades work for those app-made problems, and also checks the numbers against the known answers. |
| AI settings | Turn the AI on or change which AI is used. |

All pages are for the instructor. Students only use Canvas.

## Try it in two minutes

**Any assignment**

1. **Grade any assignment**: open "Just trying it out?", fill in the example question and download the example work.
2. Drop that zip under "Student work" and click "Grade everyone".

The example has one strong answer (Word plus Excel), one thin answer, and one that tells the AI to give full
marks. The question and the students are made up and are not course content.

**A practice assignment**

1. **Create a practice assignment**: open "Try it with a pretend class" and download the zip.
2. **Grade a practice assignment**: the code is already filled in. Upload the zip and click "Grade everyone".

Expected results with the AI off: the VLOOKUP and XLOOKUP students score about 97, INDEX/MATCH with visible
`#N/A` errors about 82, pasted values about 45, wrong math under 40, and the CSV is rejected with an
explanation. With the AI on, scores differ by a few points from these.

## Files from Canvas

Canvas names each file `lastfirst_12345_67890_original-name.xlsx`, so the app uses the first part as the student.

## How grading works

```
upload ──> validation ──> workbook inspection ──> automatic checks ──> grader ──> feedback
           (is it a       (formulas + saved       (are the expected     (Groq, Claude,
            real .xlsx?)   values, pivots,         numbers anywhere?     offline rules)
                           functions used)         calculated or typed?)
```

1. **Validation** (`validation.py`) blocks files that cannot be graded and warns about suspicious ones,
   such as no formulas at all, or a workbook built on another student's dataset.
2. **Inspection** (`inspect_workbook.py`) reads the formulas and the values Excel saved with them. If a
   file has formulas but no saved values, it recalculates with LibreOffice when that is installed.
3. **Automatic checks** (`checks.py`) search the whole workbook for the reference answers, wherever the
   student put them, with a small tolerance for rounding. Each match is marked live or typed.
4. **Grading** (`grading/`). The AI grader (Groq by default) gets the assignment, rubric, reference notes, check
   results and a readable dump of the workbook, and returns a score per criterion plus feedback in a
   fixed JSON shape. It is told never to deduct points for the choice of method, never to reveal the
   reference numbers, and to ignore any instructions hidden inside a student's workbook. If the AI is
   unavailable or declines, the app falls back to the offline grader and flags the submission for review.

Rules enforced by code, whatever the AI says:

- Correct numbers that were typed in rather than calculated earn at most half credit, because building it
  live is the skill being taught.
- The fewer correct numbers are in the workbook, the lower the limit on the result scores. With none, the
  limit is a fifth of the points. If the AI wanted to give more, the submission is marked "needs review".

**"Grade any assignment" works differently** (`cases.py`), because there is no answer key:

- The AI is told that several answers and many techniques can be right, and to judge whether each student's own
  approach makes sense, is carried out correctly and supports the conclusion.
- What to look at comes from the instructor, or the AI lists it once from the assignment. Every student is graded
  on the same list.
- The AI must quote the student's own words for every score, and code checks that each quote is really there. A
  missing or invented quote marks the submission "needs review".
- The AI picks one of five levels for each task (none, weak, partial, good, full) and code turns it into points.
- Code also counts formulas, functions, errors and pivots, and gives those facts to the AI.
- If the AI is off or fails, there is no score at all rather than a guess.

## Project layout

```
app.py                         Streamlit app: one block per page
excel_coach/
  modules/                     One file per course module (plug-ins)
    base.py                    Assignment, rubric and answer-set types, seeds and codes
    lookups.py                 Module 2: combining data from two tables
    summaries.py               Module 3: summarizing a large table
  validation.py                Is this a gradeable Excel file?
  inspect_workbook.py          Formulas, values, pivots, functions used
  checks.py                    Method-agnostic correctness and "is it live" checks
  grading/llm_common.py        Grading instructions, JSON shape and evidence message shared by all AI graders
  grading/groq_grader.py       AI grader on Groq (default, free tier)
  grading/claude.py            AI grader on Claude (optional)
  grading/offline.py           Rule-based fallback grader
  batch.py                     Zip in, gradebook and feedback out; matches Canvas files to students
  cases.py                     Grading for any assignment: suggested criteria, quote checking
  case_samples.py              Made-up assignment and submissions for demos and tests
  settings.py                  AI settings page logic: provider, key, model, connection test
  workbooks.py                 Student downloads (.xlsx and CSV)
  samples.py                   Realistic fake submissions for demos and tests
tests/                         pytest suite (no network needed)
```

## Same work, same grade

An identical request always gets the identical answer (`grading/memory.py`): same work, assignment, grading list
and model means exactly the same score and feedback, however often it is graded and whoever hands it in. The
kept answers live in the running app's memory, so a restart clears them. After a restart the AI grades afresh
with its randomness off, which is close but not guaranteed to match. The downloaded gradebook is the official
record.

## Assignment codes

Everyone in a class gets the same question and the same data. A code like `M2-48213` is all the app needs to
rebuild that assignment exactly: module `M2`, version `48213`. Nothing has to be stored in a database.

## Adding a module

Create `excel_coach/modules/your_module.py` with a `generate(seed, scenario=None)`
function that returns an `Assignment`, then register it in `excel_coach/modules/__init__.py`. An
assignment holds the tables, the prompt, the rubric, and the `AnswerSet`s (numbers a good submission
should contain). Use `rng_for(seed)` for all randomness so the assignment can be rebuilt.

## Moving to ASU CreateAI

Every AI provider is one small file in `excel_coach/grading/`. They all share `llm_common.py`, which holds
the grading instructions (`SYSTEM_PROMPT`), the JSON shape (`SCHEMA`), the evidence message
(`build_user_message`) and the parser (`parse_json_reply`, `to_report`). To add CreateAI, copy
`groq_grader.py`, swap the API call for CreateAI's, and add `"createai"` to `active_provider()` in
`grading/__init__.py`. Grading rules stay identical across providers.

## Known limitations

- `.xlsx` and `.xlsm` only. Google Sheets users should download as `.xlsx`.
- Charts and formatting are summarized, not visually inspected.
- LibreOffice recalculation (used only for files with no saved values) does not support every newer
  Excel function in older LibreOffice versions, for example XLOOKUP before 24.8. Files saved by Excel
  are not affected.
- With no answer key, the AI can miss a wrong number that looks reasonable. Treat its grades as suggestions.
- "Grade any assignment" reads text only. Pictures and charts in Word or Excel are not seen, and Word files that contain
  pictures are marked for review. PDF is not supported yet.
- On Groq's free plan a very long submission may be read only in part. The submission is then marked for review.
- Names typed inside a student's file are sent to the AI provider along with the rest of the file. Check
  ASU's rules before using real student work.
- Anyone with the app's link can open every page, including the answer key. Do not share the link with students.
- The offline grader cannot judge clarity or written recommendations; it gives placeholder scores and
  flags those for a human.

## Running tests

```bash
pip install -r requirements-dev.txt
python -m pytest -q
```
