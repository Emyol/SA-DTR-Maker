# Current State

> The project's working memory. Read this first at the start of every session; update it at the end of every meaningful unit of work and before the session ends.
> Keep it **true and short**: rewrite stale sections instead of appending to them. History goes in the Session Log, not in the sections above it.

**Last updated:** 2026-12-02 (UTC+8): by Claude Code
**Branch:** `main` · **Last commit:** see `git log` (signatory names corrected 2026-12-02)
**Overall status:** 🟢 on track

---

## 1. Project goal
DTR Helper: turns a spreadsheet (or pasted table) of student-assistant time logs into a filled, printable Word DTR form (`EMPTY_DTR.docx`), via a Flask web app or CLI. Done for the current milestone = forms carry the correct 1st term 2026-2027 signatories.

## 2. Current milestone
- **Milestone:** 1st term 2026-2027 template refresh
- **Definition of done:** template + defaults updated; live site (https://sa-dtr-maker.vercel.app/) redeployed with them
- **Progress:** signatory names corrected 2026-12-02 (Supervisor/Checked by: Ma. Fatima C. Dela Cruz; Director: Engr. Michelle O. Navales; SA Facilitator: Mary Judea P. Diente; Senior Director: Engr. Kennedy P. Limbo); redeployed to Vercel production

## 3. What works (verified)
- Upload `SAMPLE DTR.xlsx` → `/generate` returns a docx with Supervisor/Checked by "Ma. Fatima C. Dela Cruz", Director "Engr. Michelle O. Navales", SA Facilitator "Mary Judea P. Diente", Senior Director "Engr. Kennedy P. Limbo" in every form: verified 2026-12-02 via Flask test client.

## 4. In progress
- Nothing.

## 5. Next up (prioritised)
1. Nothing queued.

## 6. Blockers and open questions
- The Vercel project behind sa-dtr-maker.vercel.app lives on Romeo-04's team (`romeo-04s-projects/sa-dtr-maker`); redeploy with `vercel --prod` from that account.
- 2026-12-02: names applied exactly as the user gave them, so the "Ms." prefix was dropped from the supervisor and SA facilitator lines.

## 7. Key decisions
| Date | Decision | Why | Alternatives rejected |
|------|----------|-----|-----------------------|
| 2026-11-27 | Edit `EMPTY_DTR.docx` by swapping `<w:t>` run text in `word/document.xml` only | Keeps all formatting/layout | Re-saving in Word: risks layout drift |

## 8. Known issues and tech debt
- None tracked.

## 9. Environment and how to run
- Run web app: `python run_web.py`
- CLI: `python dtr_generator.py` (see README)
- Deploy: `vercel --prod` (Vercel Flask preset auto-detects `api/index.py` and routes every path to it). Keep `vercel.json` free of rewrites: a rewrite to `/api/index` makes Flask see that path and 404 every page (broke the site until 2026-12-02).
- Gotchas: Term/School Year/Supervisor header lines are overwritten at generation time from `dtr/defaults.py`; signature-block names are static text in `EMPTY_DTR.docx`. Change both places together.
- Required env vars: none.
- Vercel Web Analytics: `<script src="/_vercel/insights/script.js">` in `webapp/templates/base.html` (all pages). Enabled in the Vercel dashboard; the script 404s locally, which is expected.

## 10. Architecture snapshot
- `dtr/engine.py`: parses xlsx/pasted input, groups into Mon–Sat weeks, fills the docx.
- `dtr/defaults.py`: identity defaults and constants.
- `webapp/`: Flask blueprint (`/`, `/generate`), templates, CSS.
- `api/index.py`: Vercel entrypoint wrapping the same Flask app.

---

## Session log

### 2026-11-27: Claude Code
- Did: verified live Vercel site matches repo; updated template + defaults to 1st term 2026-2027 signatories; created project docs.
- Verified: Flask test-client generation + Word PDF render of template.
- Left open: live redeploy; confirm "Engr." for Kennedy P. Limbo.
- Next session should: check whether the live site has been redeployed.

### 2026-12-02: Claude Code
- Did: corrected supervisor/Checked by to "Ma. Fatima C. Dela Cruz" (template + `dtr/defaults.py`), SA Facilitator to "Mary Judea P. Diente"; Director and Senior Director already matched. Redeployed to Vercel production.
- Also fixed: live site was 404ing on every route (Flask preset + old `/api/index` rewrite); emptied `vercel.json`.
- Verified: Flask test-client generation from `SAMPLE DTR.xlsx`; live https://sa-dtr-maker.vercel.app/ home, CSS and `/generate` return 200 with the new names.
- Next session should: nothing pending.

### 2026-12-02: Claude Code (analytics)
- Did: added Vercel Web Analytics script to `base.html`; redeployed.
- Verified: live homepage 200 and includes the tag; `/_vercel/insights/script.js` returns 200 JavaScript.

---

## Update rules (for agents)
- **When:** after finishing a feature or fix, after any decision in §7, when a blocker appears or clears, and before ending a session or handing off.
- **How:** edit sections 1–10 so they describe *now*, then add one Session Log entry. Remove anything no longer true.
- **Honesty:** list something under "What works" only if it was run or tested. Partial or unverified work goes under "In progress", with that stated.
- **No secrets:** record env var *names*, never values, tokens, keys, or personal data.
