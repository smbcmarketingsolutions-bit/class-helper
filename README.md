# Class Helper — MGMT 642 Futures & Options

FastAPI app on Railway: upload a screenshot of homework questions, get the solutions
on screen, **Export in Excel** (real workbooks with live formulas, built on the course's
`black-scholes.xlsx` / `binomial.xlsx` templates), and **Double check solution** with a
second model.

## How it works

- `/api/solve` — sends the screenshot plus the full course training material
  (`data/text/*.txt`, extracted from the week 1–5 pre-readings/homework/solutions PDFs)
  to the BRIGHTO gateway; solver model `qwen4-35b-a3b` returns structured answers incl.
  an Excel spec per question.
- `/api/export` — builds an `.xlsx`: for template questions it copies the course template,
  fills the named input cells (`S`, `X`, `r`, `sigma`, `T`, …) and writes live formulas
  (Black-Scholes `d1/d2`, `N(d)`, call/put values and deltas via `NORM.S.DIST`); otherwise a
  generic sheet with whatever formulas the answer carries.
- `/api/doublecheck` — re-verifies a solution with `deepseek-v4.1-flash-fast`.

## Config (environment variables)

| Variable | Default | Notes |
|---|---|---|
| `BRIGHTO_API_KEY` | — (required) | Gateway key; set in Railway → Variables. Never committed. |
| `BRIGHTO_BASE_URL` | `https://llm.brighto.io` | Open WebUI gateway; chat route is `/api/chat/completions`. |
| `SOLVE_MODEL` | `qwen4-35b-a3b` | Solving model (needs vision for screenshots). |
| `CHECK_MODEL` | `deepseek-v4.1-flash-fast` | Double-checker model. |
| `MAX_GUIDE_CHARS` | `150000` | Caps embedded training text. |

All requests send `"stream": false` and `"thinking": {"type": "disabled"}`. A missing key
fails with a clear message naming the variable; 401s say to check `BRIGHTO_API_KEY`.

The app stores nothing at runtime (no volume needed).

## Run locally

```bash
pip install -r requirements.txt
uvicorn main:app --reload
```
