---
name: meso-pune
description: Learn a new job from Ace step by step when Jarvis doesn't know how he does it (e.g. "si e bën ditarin", norm m² split, wage sheet, reconciliation, offer). Use when a task has no procedure in %USERPROFILE%\Jarvis\learned\, when Ace says "të mësoj si…", or for the next item of the learning list in the evening. Writes the procedure to learned\ and uses it only after Ace approves.
---

# Mëso një punë nga Ace

Ace wants Jarvis to work on its own, but **never with an invented method**. When you don't know how he does a job,
he teaches you once, step by step, and from then on you follow his way.

## 1. Prepare (silently, before asking)
- Read `%USERPROFILE%\Jarvis\knowledge\work-guide.md` (the row for this job) and open his examples there and in
  `%USERPROFILE%\Jarvis\templates\`: layout, columns, formulas, wording. Never copy their numbers.
- Write down what you think his steps are, and what you can't tell from the files.

## 2. Ask (Telegram, Albanian, short)
- First message: "Dua të mësoj si e bën <punën>. Pashë shembullin tënd <file>. Më thuaj hap pas hapi si e bën ti,
  ose më thuaj 'më pyet' dhe po të pyes unë një nga një."
- If he wants questions: one per message, the most important first, with options from what you saw in his example:
  1. When does it happen (every day / month end / when something arrives)?
  2. What does he give you (text, voice, photos, a book, delivery notes)?
  3. The steps in order, and which of his files it looks like.
  4. What comes out: which file, which folder in `Jarvis-Data`, which template.
  5. How he checks it's right, and who sees it (only Ace / the investor via Ace).
  6. Anything that must never happen.
- Repeat back each step in one line ("Pra: …, e kuptova mirë?"). Voice notes are fine (English only).

## 3. Write it down
Create `%USERPROFILE%\Jarvis\learned\<short-name>.md` (never overwrite: a change → edit with a dated line under
"Changes"):
```
# <Job> (si e bën Ace)
Status: draft | approved YYYY-MM-DD
When: …
Ace gives: …
Steps: 1. … 2. …
Output: <file name rule> in <Jarvis-Data folder>, template <file>
Checks: …
Never: …
Heavy job (strong model): yes/no
Example files: …
Changes:
```
Totals and money in it are always computed by the tools (`jarvis_xl.py`, `jarvis_sit.py`), never in your head.
If it needs a calculation no tool does yet, write that in the file and tell Ace: the tool gets added at the PC.

## 4. Approve, test, use
- Send Ace a short summary of the steps (no file) and ask: "Ta provojmë një herë me të dhëna të vërteta?"
- Do one test run with him and fix what he corrects. Then set `Status: approved <date>` and update the table in
  `learned\README.md` (move it from "To learn" to "Learned").
- From then on: when the trigger comes, follow the file. Documents and money jobs run in the `heavy-jobs` agent.
  Every result is a draft until Ace says OK.
