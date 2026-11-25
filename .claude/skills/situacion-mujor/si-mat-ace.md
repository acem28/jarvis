# How Ace measures (learned from Site A books Nr.1–3 and his DWG, 2026-11-13)

Ace measures **formwork ("Armature druri", m²) on free faces only**, one row per face or element, with the axis in the
description. When a rule below doesn't fit a new element, ask him; never invent one.

## Where lengths and areas come from: his DWG
- The structural DWG (site folder `00 Design\DWG\…`; PDFs in `00 Design\PDF\`) has **Ace's own layers**, one per stage, where he traces polylines over the
  formwork: e.g. `Vertikalet -2.9 deri +0.0`, `Traret 0.00`, `Soleta 0.00`, `Nivelim shtres e varfer`,
  `Muri mbi ramp`, `Armature pllake`. A length goes in Gjatesia (E); a closed outline's area is a
  "matje CAD" row (Sip typed from CAD).
- Jarvis can read the same lengths/areas: convert a **copy** with
  `powershell -ExecutionPolicy Bypass -File %USERPROFILE%\.claude\skills\libreza-masash\scripts\dwg\dwg2dxf.ps1 -Dwg <dwg> -Out <scratch>.dxf`
  (needs AutoCAD on the PC), then sum the polylines of the layer. Never save or edit the DWG.
  Check: Site A slab +0.00 outline (axes 1–10) = 589.19 m², perimeter 110.66 m → book row "Soleta (matje CAD)" 605.8.

## The approved example: copy it exactly
Ace approved this book on 2026-11-17 ("keshtu duhen bere librezat"): `%USERPROFILE%\Jarvis\templates\libreza-kati-shembull-aprovuar_v1.xlsx` (Site A +5.00 → +8.25). A book for one level or stage is built exactly like it:
- Header rows 1–9 as in Ace's books. The `Punimet :` line names the levels and the objects.
- **One group per object and per part**, as a full-width header row: `Objekti 1 (Aksi 1-9) - Vertikale +5.00 deri ne +8.25`, then `Objekti 1 (Aksi 1-9) - Soleta + 8.25`, then the same for Objekti 2 (Aksi 11-19).
- Rows: B `Armature druri `, C element + size + **axis**, D count, E/F/G dimensions. H = formula (`=(E+F+E+F)*G` for columns, `=E*G` for faces, `=E*F` for flights and landings). J Negativ, K `=H*D-J`, L `m2`. Stairs: a header row `Shkalla (Aksi …) 2 rampa x 9 (17.5x28)`, then Rampa (sloped length as a formula), Shesh pushimi, Anesore × 0.2, Bazamak.
- Slab: `Soleta (matje CAD) <dim> (Aksi …)`. H = CAD area; J = openings as a formula. Then `Trau perimetral` × 0.3 and any beam below the slab.
- Totals: for each object `Total Vertikalet …`, `Total Soleta …`, `Totali I Armatures … Objekti N`, then `Totali I Armatures … (2 objektet)`. The signature block goes last.
- File name `YYYY-MM-DD_libreza_<levels>.xlsx` in `08 Measurements\`. A correction is a new file `_v2`, `_v3` (never overwrite: Ace may have it open).

## Objects
Site A is one building split into **two parallel residential objects**, separated from 0.00 upward and 12 m apart (axes 1–9 and 11–19, the same plan). Above 0.00 every book measures both: one group per object. On other jobs, count the objects on the plan before measuring; if unsure, ask Ace.

## Rules by element (heights from the sections, never assumed)
| Element | Formwork = | Site A example |
|---|---|---|
| Foundation plate | perimeter × plate height | 102.5 × 0.8 |
| Lift pit | side faces (perimeter × height) + one-face part | 8 × 1.5; 13 m² |
| Basement perimeter wall | one row per face: **J** (outer) length × full height, **B** (inner) length × height to slab underside | J 87.34 × 2.9 · B 82.27 × 2.7 |
| One-sided wall | length × height, one face | 9.83 × 2.9 |
| Free column | (a + b + a + b) × height | M1 150×30: 3.6 × 2.5 |
| Column in/against a wall | Gjatesia = sum of its free face lengths, × height | 2.4 × 2.5 |
| Column height | **storey height minus the slab (0.30)**, the same for every column. No "full height" columns. Storey height = the difference of the slab levels in the plan titles ("Plani i strukturave ne kuoten +5.00 / +8.25 …" → 3.25); the slab thickness comes from the slab section (30 = 24 + 6). +5.00 → +8.25: 3.25 − 0.30 = **2.95**. Older books: 2.5 at −2.90, 4.7 for 0 → +5.00 | 9 × M1 (150×30): (1.5+0.3+1.5+0.3) × 2.95 |
| Stair/lift core wall | inside face × **storey height** (no slab in the shaft), outside face × the column height | +5.00→+8.25: 14.2 × 3.25 inside · 10.8 × 2.95 outside (Ace 2026-11-17) |
| Stair flight | sloped length × width, Sasia = number of flights | 4.65 × 1.25 |
| Landing | length × width (from the drawing) | 2.6 × 1.35 (+8.25, approved) |
| Flight sides | length × 0.2, two sides per flight | 7.96 × 0.2 |
| Risers (bazamak) | count × width × riser height | 25 × 1.25 × 0.17 |
| Beams under a slab | total side length × drop below slab (h − slab); bottoms are inside the slab area | 252.14 × 0.2 (80×40, slab 20) |
| Beam on its own | side length × full height | 9.2 × 0.4 |
| Slab | "matje CAD": outline area + perimeter × edge height (0.15), openings as Negativ | 589.19 + 110.66 × 0.15 − 14 |
| Perimeter beam at slab edge | length × 0.3 | 96.6 × 0.3 |
| Concrete vibrating (m³) | plate area × thickness, billed on its own line | 637.5 × 0.8 = 510 |
| Levelling (m²) | CAD area | 623.35, 690 |

Shuma = Sip × Sasia − Negativ, always as a **formula** (typed Shumas are where Nr.3's mistakes were).
If part of a total is billed on another line (Nr.3: 28.5 m² one-sided formwork → line 12), write it as its own row,
not as a number inside a Total formula, so the ledger can trace it.

## Prices and lines
- Unit prices come **only** from the contract or from Ace's own words. They live in `09 Situations\mapping.json`
  `prices` with their source. Site A: the contract is not on file; prices are taken from Nr.1–3 until Ace sends it.
- New work item or new price: ask Ace (name, unit, price), save it in `prices` with the source and date, then bill it.
  A line with price 0 (e.g. "Vendosje tulle") is never billed until Ace gives its price.

## Billing
- Each situation bills what was measured **this month**. Book totals measured but not billed stay in
  `not_billed_yet` and are asked about at the next month end; nothing measured gets forgotten.
- Situation quantities = book totals rounded half-up to **1 decimal** (Ace, 2026-11-13).
