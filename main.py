"""Class Helper - MGMT 642 Futures & Options homework helper.

FastAPI app: upload a screenshot of homework questions, get solutions on
screen (trained on the course PDFs), export a real Excel workbook with live
formulas (based on the black-scholes.xlsx / binomial.xlsx course templates),
and double-check any solution with a second model.

AI goes exclusively through the BRIGHTO gateway (Open WebUI):
  POST https://llm.brighto.io/api/chat/completions  (Bearer BRIGHTO_API_KEY)
Solving model : qwen4-35b-a3b            (env SOLVE_MODEL)
Checker model : deepseek-v4.1-flash-fast (env CHECK_MODEL)
No secrets are ever hardcoded; BRIGHTO_API_KEY must come from the environment.
"""

import base64
import json
import os
import pathlib
import re
import shutil
import tempfile
import urllib.parse

import httpx
import openpyxl
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles

APP_DIR = pathlib.Path(__file__).resolve().parent
TEXT_DIR = APP_DIR / "data" / "text"
TEMPLATE_DIR = APP_DIR / "templates"

BASE_URL = os.environ.get("BRIGHTO_BASE_URL", "https://llm.brighto.io")
SOLVE_MODEL = os.environ.get("SOLVE_MODEL", "deepseek-v4.1-flash-fast")
CHECK_MODEL = os.environ.get("CHECK_MODEL", "qwen4-35b-a3b")
MAX_GUIDE_CHARS = int(os.environ.get("MAX_GUIDE_CHARS", "400000"))

GUIDES: str | None = None


def load_guides() -> str:
    global GUIDES
    if GUIDES is not None:
        return GUIDES
    parts = []
    files = sorted(TEXT_DIR.glob("*.txt"))
    if not files:
        raise RuntimeError(f"No guide text found in {TEXT_DIR}")
    for f in files:
        parts.append(f"### {f.stem}\n\n{f.read_text(encoding='utf-8', errors='replace')}"[:MAX_GUIDE_CHARS])
    joined = "\n\n".join(parts)
    GUIDES = joined[:MAX_GUIDE_CHARS]
    return GUIDES


def require_key() -> str:
    key = os.environ.get("BRIGHTO_API_KEY", "")
    if not key:
        raise HTTPException(
            status_code=500,
            detail="BRIGHTO_API_KEY is not set. Add it in Railway -> Variables "
                   "(Ian enters the value himself; it is never committed).",
        )
    return key


SOLVE_SYSTEM = """You are the class helper for MGMT 642 Futures and Options. You are trained on
the complete course material below (weeks 1-5 pre-readings, homework and official solutions, plus
the two course Excel templates). A student uploads a screenshot of homework questions. Read the
questions from the screenshot carefully and answer ALL of them, matching the official solutions'
method and terminology wherever the question overlaps with course material.

Return ONLY a JSON object, no markdown fences, nothing before or after:
{
  "answers": [
    {
      "number": 1,                     // question number from the screenshot
      "question": "short restatement of the question",
      "solution": "full worked solution: reasoning, steps, numbers, units",
      "final_answer": "the concise final answer",
      "source": "which course file(s) this answer relies on, e.g. 'week_4_pre-reading.pdf (binomial tree section), week_4_homework_solutions.pdf Q3'",
      "excel": null                    // OR an excel spec, see below
    }
  ],
  "notes": "optional caveats"
}

EXCEL SPEC (only when the question benefits from an Excel worksheet; otherwise null):
{"kind": "template", "template": "blackscholes" | "binomial",
 "inputs": {"S": 2820, "X": 2875, "r": 0.03, "sigma": 0.2, "T": 0.25},
 "cells":  {"F11": "=S*EXP(-b*T)*N_d1-X*EXP(-r_*T)*N_d2"}}
  - "blackscholes": Black-Scholes worksheet. Named inputs: S, X, r (maps to cell C8/r_),
    b (C9), sigma (C10), T (C11). Cell keys like "C6" set raw values, "F11" may hold a formula.
  - "binomial": binomial tree worksheet (two sheets 'Call Option'/'Put Option'; inputs live on
    'Call Option': S=C3, X=C4, r=C5, sigma=C7, T=C8, N=steps=F3). Extra cells via "cells".
{"kind": "generic", "title": "Sheet title", "sheet_title": "Q3 - forward pricing",
 "variables": [{"name": "S0", "value": 100, "note": "spot price"}, {"name": "K", "value": 95, "note": "delivery price"},
               {"name": "r", "value": 0.05, "note": "interest rate"}, {"name": "t", "value": 0.25, "note": "years to expiry"}],
 "formulas": ["F = (S0 - K*e^(-r*t)) * e^(r*t)   (cost-of-carry forward value)"],
 "results":  [{"label": "Forward value F", "formula": "=({S0}-{K}*EXP(-{r}*{t}))*EXP({r}*{t})"}]}
  - ALWAYS use this three-section shape for numeric questions: list every variable from the
    question under "variables" (name/value/note), state the formula(s) as text under "formulas",
    then the worked steps under "results". In "results" formulas, reference variables with
    {NAME} tokens (e.g. "={S0}*EXP({r})"); each token is replaced by that variable's cell in the
    sheet, students see variables first, then formulas, then live Excel math.
  - Legacy shape also accepted: {"headers": [[...]], "rows": [["label", "value-or-=formula"]]}

Every answer must set "source" to the exact course file names (from the material above) it is
based on, with question/section references where applicable.

Prefer a template spec for anything Black-Scholes or binomial-tree related. Never emit markdown
inside JSON strings beyond plain text."""


CHECK_SYSTEM = """You are the double-checker for MGMT 642 Futures and Options. Another model solved
a homework screenshot and produced the solution below. Using the same course training material,
independently re-derive each answer and compare. Be strict on arithmetic and on which formula
applies (cost of carry, hedging ratios, option payoff bounds, binomial parameters u/d/q, Black-
Scholes d1/d2/N(d)). Reply ONLY with JSON:
{"verdict": "agree" | "partial" | "disagree",
 "per_question": [{"number": 1, "verdict": "...", "comment": "why", "corrected_final_answer": "only if different"}],
 "summary": "one or two sentences overall"}
If the candidate solution cites source files, check they actually match course material (flag wrong citations in the comment).
No markdown fences."""


import asyncio


def _require_key_and_chat(messages, model):
    key = require_key()
    body = {
        "model": model,
        "messages": messages,
        "stream": False,
        "thinking": {"type": "disabled"},
        "temperature": 0.2,
    }
    try:
        r = httpx.post(
            f"{BASE_URL}/api/chat/completions",
            headers={"Authorization": f"Bearer {key}"},
            json=body,
            timeout=300.0,
        )
    except httpx.HTTPError as e:
        raise HTTPException(502, f"BRIGHTO gateway unreachable: {e}")
    if r.status_code == 401:
        raise HTTPException(401, "Gateway rejected the key (401). Check BRIGHTO_API_KEY in Railway -> Variables.")
    if r.status_code != 200:
        raise HTTPException(502, f"BRIGHTO gateway returned {r.status_code}: {r.text[:400]}")
    try:
        content = r.json()["choices"][0]["message"]["content"]
    except (KeyError, IndexError, ValueError) as e:
        raise HTTPException(502, f"Unexpected gateway response shape: {e}: {r.text[:300]}")
    return content


async def chat(messages: list, model: str) -> str:
    # Sync httpx call offloaded to a thread so one slow AI request cannot
    # block the event loop (which would hang every other user's page).
    return await asyncio.to_thread(_require_key_and_chat, messages, model)


def extract_json(text: str):
    """Model output should be pure JSON; tolerate fences and prose around it."""
    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z]*\n?", "", text)
        text = re.sub(r"\n?```$", "", text.strip())
    start, end = text.find("{"), text.rfind("}")
    if start < 0 or end <= start:
        raise HTTPException(502, "Model did not return JSON. Raw start: " + text[:300])
    try:
        return json.loads(text[start:end + 1])
    except json.JSONDecodeError as e:
        raise HTTPException(502, f"Model returned invalid JSON: {e}. Raw start: {text[start:start+300]}")


BS_DEFAULT_CELLS = {  # completes the blanks the course template leaves for students
    "F8": "=NORM.S.DIST(F5,TRUE)",
    "F9": "=NORM.S.DIST(F6,TRUE)",
    "F11": "=S*EXP(-b*T)*F8-X*EXP(-r_*T)*F9",
    "F12": "=EXP(-b*T)*F8",
    "F14": "=X*EXP(-r_*T)*(1-F9)-S*EXP(-b*T)*(1-F8)",
    "F15": "=-EXP(-b*T)*(1-F8)",
}
INPUT_CELLS = {
    "blackscholes": {"S": "C6", "X": "C7", "r": "C8", "b": "C9", "sigma": "C10", "T": "C11"},
    "binomial": {"S": "C3", "X": "C4", "r": "C5", "sigma": "C7", "T": "C8", "N": "F3"},
}
TEMPLATE_FILES = {"blackscholes": "blackscholes.xlsx", "binomial": "binomial.xlsx"}
TEMPLATE_ALIASES = {
    "blackscholes": "blackscholes", "black_scholes": "blackscholes",
    "black-scholes": "blackscholes", "black scholes": "blackscholes",
    "bs": "blackscholes", "b_s": "blackscholes",
    "binomial": "binomial", "binomial_tree": "binomial", "binomial-tree": "binomial",
}


def _norm_template(name):
    return TEMPLATE_ALIASES.get(str(name or "").strip().lower().replace(" ", "_").replace("-", "_"))


def _build_structured_sheet(wb, spec):
    """Student-readable layout: GIVEN variables, FORMULAS used, SOLUTION whose
    Excel formulas embed the variable cells. Model writes results as
    '=...{name}...' tokens; we substitute each {name} with that variable's cell."""
    from openpyxl.styles import Font, PatternFill

    head_font = Font(bold=True, size=11)
    title_font = Font(bold=True, size=14)
    fill = PatternFill("solid", fgColor="DCE6F1")

    ws = wb.active
    ws.title = (spec.get("title") or "Solution")[:31]
    row = 1

    def section(text):
        nonlocal row
        c = ws.cell(row=row, column=1, value=text)
        c.font = head_font
        c.fill = fill
        row += 1

    if spec.get("title_on_sheet", True):
        ws.cell(row=row, column=1, value=spec.get("sheet_title") or "Solution").font = title_font
        row += 2

    # 1) Given variables
    vars_ = spec.get("variables") or []
    if vars_:
        section("GIVEN (from the question)")
        ws.cell(row=row, column=1, value="Variable").font = head_font
        ws.cell(row=row, column=2, value="Value").font = head_font
        ws.cell(row=row, column=3, value="Notes").font = head_font
        row += 1
        var_cells = {}
        for v in vars_:
            name = str(v.get("name", "")).strip()
            ws.cell(row=row, column=1, value=name)
            ws.cell(row=row, column=2, value=v.get("value"))
            if v.get("note"):
                ws.cell(row=row, column=3, value=str(v["note"]))
            var_cells[name.upper()] = f"$B${row}"
            row += 1
        row += 1
    else:
        var_cells = {}

    # 2) Formulas used
    formulas = spec.get("formulas") or []
    if formulas:
        section("FORMULAS USED")
        for f in formulas:
            ws.cell(row=row, column=1, value=str(f))
            row += 1
        row += 1

    # 3) Solution: labels + live formulas embedding the variable cells
    results = spec.get("results") or []
    if results:
        section("SOLUTION")
        ws.cell(row=row, column=1, value="Step").font = head_font
        ws.cell(row=row, column=2, value="Result").font = head_font
        row += 1
        for r_ in results:
            label = str(r_.get("label", ""))
            formula = str(r_.get("formula", ""))

            def sub(m):
                key = m.group(1).upper()
                if key not in var_cells:
                    raise HTTPException(400, f"Export references unknown variable '{m.group(1)}'.")
                return var_cells[key]

            formula = re.sub(r"\{(\w+)\}", sub, formula)
            ws.cell(row=row, column=1, value=label)
            ws.cell(row=row, column=2, value=formula)
            row += 1

    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 44
    return ws


app = FastAPI(title="Class Helper - MGMT 642")
app.mount("/static", StaticFiles(directory=APP_DIR / "static"), name="static")


@app.get("/")
def index():
    return FileResponse(APP_DIR / "static" / "index.html")


@app.get("/healthz")
def healthz():
    return {"ok": True, "models": {"solve": SOLVE_MODEL, "check": CHECK_MODEL}}


@app.post("/api/solve")
async def solve(image: UploadFile = File(...), question: str = Form("")):
    if not image.content_type or not image.content_type.startswith("image/"):
        raise HTTPException(400, "Upload a screenshot image (PNG/JPEG).")
    raw = await image.read()
    if len(raw) > 10 * 1024 * 1024:
        raise HTTPException(400, "Screenshot too large (max 10 MB).")
    b64 = base64.b64encode(raw).decode()
    mime = image.content_type

    guides = load_guides()
    user_msg = (
        f"[Course training material]\n\n{guides}\n\n"
        f"[Task] Answer every homework question visible in the attached screenshot.\n"
        f"{('Student note: ' + question) if question else ''}"
    )
    messages = [
        {"role": "system", "content": SOLVE_SYSTEM},
        {"role": "user", "content": [
            {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}"}},
            {"type": "text", "text": user_msg},
        ]},
    ]

    async def _solve_with(model):
        try:
            out = extract_json(await chat(messages, model))
            if not isinstance(out.get("answers"), list) or not out["answers"]:
                return None
            for a in out["answers"]:
                a.setdefault("excel", None)
            return out
        except Exception:
            # The checker run must never sink the whole request; surface its failure instead.
            return None

    ds_out, qw_out = await asyncio.gather(_solve_with(SOLVE_MODEL), _solve_with(CHECK_MODEL))
    if ds_out is None:
        raise HTTPException(502, "Primary solver returned no usable answers.")
    return {
        "solver_model": SOLVE_MODEL,
        "checker_model": CHECK_MODEL,
        "answers": ds_out["answers"],
        "notes": ds_out.get("notes"),
        "checker_answers": qw_out["answers"] if qw_out else None,
        "checker_failed": qw_out is None,
    }


@app.post("/api/doublecheck")
async def doublecheck(payload: dict):
    solution = payload.get("solution", "")
    if not solution:
        raise HTTPException(400, "Missing solution text.")
    guides = load_guides()
    messages = [
        {"role": "system", "content": CHECK_SYSTEM},
        {"role": "user", "content": [
            {"type": "text", "text":
                f"[Course training material]\n\n{guides}\n\n"
                f"[Candidate solution to verify]\n{solution[:60000]}"},
        ]},
    ]
    verdict = extract_json(await chat(messages, CHECK_MODEL))
    return {"verdict": verdict}


@app.post("/api/export")
def export(payload: dict):
    spec = payload.get("excel") or {}
    kind = spec.get("kind")
    label = re.sub(r"[^\w\-]+", "_", payload.get("label", "solution"))[:60] or "solution"

    # Template exports are matched leniently: accept kind missing, aliases, and
    # a bare {"template": "..."} shape. Anything else falls back to a generic
    # workbook built from the answer text, so export never dead-ends.
    tname = _norm_template(spec.get("template")) or (
        spec.get("template") if spec.get("template") in TEMPLATE_FILES else None
    )
    if tname is None and kind == "template":
        tname = _norm_template(spec.get("name"))

    if tname is not None:
        src = TEMPLATE_DIR / TEMPLATE_FILES[tname]
        tmp = pathlib.Path(tempfile.mkdtemp()) / "mgmt642_template.xlsx"
        shutil.copy(src, tmp)
        wb = openpyxl.load_workbook(tmp)
        ws = wb["BlackScholes"] if tname == "blackscholes" else wb["Call Option"]
        cells = INPUT_CELLS[tname]
        for name, cell in cells.items():
            v = (spec.get("inputs") or {}).get(name)
            if v is not None:
                ws[cell] = v
        extra = dict(spec.get("cells") or {})
        if tname == "blackscholes":
            for cell, f in BS_DEFAULT_CELLS.items():
                ws[cell] = extra.pop(cell, f)
        for cell, v in extra.items():
            ws[cell] = v
        wb.save(tmp)
    else:
        wb = openpyxl.Workbook()
        structured = any(spec.get(k) for k in ("variables", "formulas", "results"))
        if structured:
            _build_structured_sheet(wb, spec)
        else:
            rows = list(spec.get("rows") or [])
            headers = list(spec.get("headers") or [])
            if not headers and not rows:
                # Generic summary fallback from the answer itself.
                headers = [["item", "value"]]
                for k in ("question", "solution", "final_answer", "source"):
                    if payload.get(k):
                        rows.append([k, str(payload[k])[:3000]])
                if not rows:
                    raise HTTPException(400, "Nothing to export for this answer.")
            ws = wb.active
            ws.title = ((spec.get("title") or payload.get("title")) or "Solution")[:31]
            for row_ in headers:
                ws.append(row_)
            for row_ in rows:
                ws.append(row_)
        tmp = pathlib.Path(tempfile.mkdtemp()) / "mgmt642_solution.xlsx"
        wb.save(tmp)

    filename = f"MGMT642_{label}.xlsx"
    data = tmp.read_bytes()
    shutil.rmtree(tmp.parent, ignore_errors=True)
    quoted = urllib.parse.quote(filename)
    resp = Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    resp.headers["Content-Disposition"] = (
        f'attachment; filename="{filename}"; filename*=UTF-8\'\'{quoted}'
    )
    return resp
