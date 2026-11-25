---
name: situacion-mujor
description: Month-end measurement book (libreza masash) and monthly situation (Situacion Punimesh Nr.X) for a site, in Ace's exact format, with all numbers computed and checked by script. Use when Ace says it's month end, sends measurements for the situation, or asks for "situacioni", "libreza", "matjet e muajit". Always run inside the heavy-jobs agent (strong model). The situation is the invoice; Jarvis never makes the fiscal invoice.
---

# Situacion mujor: measurement book → monthly situation

Ace is the subcontractor (the owner's company); the investor/contractor pays him monthly per situation. Mistakes cost money,
so: **ask the rules → build the book → check it → script makes the situation → check it against the ledger → draft to
Ace**. **Read `si-mat-ace.md` (next to this file) first: it is how Ace measures formwork, element by element, and how
prices work.** Deeper method: Ace's takeoff skill `%USERPROFILE%\.claude\skills\libreza-masash` (`references\rregullat-e-masave.md`).

Files per site (`%USERPROFILE%\Jarvis-Data\01 Sites\<Site>\`): drawings in `00 Design\DWG\` and `00 Design\PDF\`, books in `08 Measurements\`,
situations in `09 Situations\`, the ledger in `09 Situations\mapping.json` (line mapping, agreed prices, billing history,
`not_billed_yet`). Tools: `py %USERPROFILE%\Jarvis\tools\jarvis_sit.py` (`lines`, `next`, `book-totals`, `book-check`)
and `powershell -ExecutionPolicy Bypass -File %USERPROFILE%\Jarvis\tools\recalc.ps1 -Path <xlsx>`.
Never edit anything in `<owner's work folder>\` (Ace's originals). No fiscal invoice: stop at the situation.

## 0. Ask the rules, every month (one Telegram message, numbered options, recommended first)
Ace wants rules confirmed every time, even when they look the same as last month.
1. **Which situation**: "Nr.<last+1>, <month>" (from the ledger history), or another number/month.
2. **What was done this month**: levels/elements, concrete m³, rebar tons placed. Also list `not_billed_yet` from the
   ledger: "Still measured but not billed: <labels + qty>. Bill them now?"
3. **Where the quantities come from**: A) Ace's site measurements (text, voice, sketch photos), B) a book Ace already
   filled, C) the drawings: Jarvis reads Ace's traced layers in the DWG (`si-mat-ace.md`); a full takeoff from plain
   drawings is the `libreza-masash` takeoff engine, run at the PC.
4. **Prices / lines**: the agreed prices in the ledger (recommended), or a new item/price (name, unit, price, currency;
   source = contract or Ace's words; never guess). Save it in `prices` with its source and date before billing.

## 1. Measurement book (Ace's format, his rules in `si-mat-ace.md`)
- **Copy the layout of the approved example** `templates\libreza-kati-shembull-aprovuar_v1.xlsx` (section "The approved example" in `si-mat-ace.md`): one group per object and part, with the axis in every description, formulas only, a total per object plus a grand total.
- Copy the newest book in `08 Measurements\` to `YYYY-MM-DD_libreza_nr<N>.xlsx` (never overwrite) and add this month's
  work as new groups (header row like `Vertikalet ne +5.00`).
- Columns A–L: Nr | Emertimet | Pershkrimi (element, dimensions, **axis**) | Sasia | Gjatesia | Gjeresia | Lartesia | Sip |
  Pozitiv | Negativ | Shuma | Njesia. **Every Sip and Shuma is a formula** (Shuma = Sip × Sasia − Negativ); never type
  a result. Anything billed elsewhere is its own row, not a number inside a Total.
- A `Total <group>` row per group and the grand totals Ace bills (`Totali I Armatures …`). Keep the signature block.
- Dimensions only from Ace or the drawings: never invent one. A missing dimension = one short question.
- `recalc.ps1` (0 formula errors), then
  `jarvis_sit.py book-check <book> --billed <every earlier book in the ledger history>` → **fix every issue or ask Ace**:
  "Shuma wrong" (typed value ≠ Sip × Sasia), "in no Total" (OK only for m³ billed on its own line), "in two Totals",
  "fixed number in Total", "open item", "same as a billed row" (another element → put its axis in the description;
  counted twice → remove).

## 2. Map book totals → situation lines
- Ledger `book_total_to_line` (label → row). New label: propose it and get Ace's OK in one message, then save it.
- Rebar tons and concrete m³ come from Ace (or delivery notes / the m³ row), not from the formwork totals.
- Current quantity = what was measured **this month** (+ any `not_billed_yet` Ace said to bill now).

## 3. Make the situation (script, never by hand)
```
py %USERPROFILE%\Jarvis\tools\jarvis_sit.py next "<last situation>" "<site>\09 Situations\YYYY-MM-DD_situacion_nr<N>-<muaji>.xlsx" --nr <N> --month "<Muaji Viti>" --book "<this month's book>" --ledger "<site>\09 Situations\mapping.json" --qty '{"13": ["Totali I Armatures 0.00"], "17": 18}'
```
A list = book total labels (the script sums them and rounds half-up to 1 decimal), which may also hold numbers Ace
approved, e.g. a `not_billed_yet` correction (`"14": ["Totali I Armatures +5.00", 18.9]`); a number alone = a
quantity Ace gave. Once billed, remove the item from `not_billed_yet`.
Previous = last progressive; all formulas rebuilt; it refuses to overwrite or to bill the same Nr. twice, and appends
this situation to the ledger history. A corrected draft (Ace asked for changes): new file name `_v2` and `--redo`. Its `book_totals_not_billed` → add them to `not_billed_yet` in the ledger (with
the book name) unless Ace said they were billed another way.

## 4. Checks before Ace sees it (all must be clean)
- `recalc.ps1` on the new situation, then `jarvis_sit.py lines <new> --ledger <mapping.json>`:
  `warnings` = [], `stored_wrong` = [] (Excel = code), `ledger_warnings` = [] (prices = agreed, progressive = history).
- Progressive qty never decreases; no negative current qty unless Ace said so.
- Ratios that look odd vs previous months (formwork m² ×3, m² per m³ far from ~3–3.5) → ask, don't hide.
- Old template numbers never reused (templates are layout only).

## 5. Draft to Ace (Telegram, summary only; files stay on the PC)
`Situacioni Nr.<N> (<Muaji>) draft: punime këtë muaj <net> lek pa TVSH, <gross> me TVSH; progresive <net> / <gross>.`
Then the lines with current quantities and their book sources, the book-check items you fixed or need him to decide,
what stays in `not_billed_yet`, and where both files are saved. It stays a **draft** until Ace approves; then set
`last_situation` / `last_book` in the ledger and add the situation to `company` "Owed to me" (Investor, Site,
Doc no `Situacioni Nr.<N>`, Amount = this month's total **with** VAT, VAT = its VAT part, Currency, Issued = today,
Due if Ace gives one) so the money report and the reminders know it. His corrections: new file (never overwrite), and a lasting rule goes in
`si-mat-ace.md` or the ledger.
