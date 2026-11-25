# Taxes and legal basics in Albania, for the owner's company (Jarvis reference)

**Status: NOT YET CONFIRMED by Ace's accountant** (collected 2026-11-17 from the sources listed at the end).
Until the accountant confirms, every time you use this file say: "(sipas ligjit/burimit X, pa konfirmuar nga
kontabilisti)". When the accountant confirms or corrects something: change it here with a dated line under
"Changes", and set `confirmed_by_accountant` in `tax-deadlines.json` once everything is checked.

## How Jarvis uses it
- **Deadlines** are automatic: `START-DAY` runs `jarvis_xl.py tax-calendar --month <this month>`. It adds this
  month's deadlines from `tax-deadlines.json` to `company` Taxes (Amount empty). They then show up in `today`
  and get reminded like any payment. **Amounts come only from Ace or the accountant**. Never compute a tax amount
  yourself; you may show the formula below to help Ace check one.
- **Rates and rules** below are for answering Ace and for recommendations. Always name the law/source and the
  date it was checked. If a question is not covered here, say so and suggest asking the accountant. Never guess.
- **Legal and fiscal recommendations** are information, not legal advice. For contracts, disputes, fines,
  inspections or anything above a few hundred thousand lek, recommend checking with the accountant or a lawyer.
- Rules change (the minimum wage, the contribution cap, the VAT threshold change every 1–2 years). Every January,
  remind Ace to have the accountant re-check this file.

## Monthly deadlines (for the previous month)
| Day | What | Basis |
|---|---|---|
| 11 | TVSH books (sales/purchases) | PwC Albania 2026 |
| 14 | TVSH return **and payment** | Ligji 92/2014 për TVSH |
| 20 | Payroll list + social and health contributions + tax on wages, return and payment | Ligji 9920/2008; DPT calendar |

A weekend deadline moves to the next working day (public holidays too: the tool doesn't know them, so check).

## Yearly
| Date | What | Basis |
|---|---|---|
| 31 March | Profit tax annual return + payment of the balance (previous year) | Ligji 29/2023 |
| 31 July | Financial statements to QKB (fine ≈ 60,000 lek if late, secondary source) | Ligji 25/2018 |
| within 90 days of a change | Beneficial owner update at QKB | Ligji 112/2020 |
| 30 April | DIVA, the personal annual income return (Ace personally, if his income is above the threshold) | ask the accountant |

## Rates (2026)
- **TVSH:** 20% standard (6% and 10% only for special goods, not construction). Registration threshold
  10,000,000 lek turnover/year in 2026; **5,000,000 from 1 Jan 2027** (secondary source, confirm). Situations are
  billed with TVSH 20%.
- **Profit tax:** 15%. **0% for turnover up to 14,000,000 lek/year until 31.12.2029** (Ligji 29/2023, art. 69),
  all-or-nothing: one lek above and 15% applies to the whole year's profit. Some professions are excluded
  (VKM 753/2023). Dividends 8%.
- **Profit tax prepayments:** either by the 15th of each month or at each quarter end, depending on the regime.
  Jan–Mar = tax of two years ago ÷ 12, Apr–Dec = last year's tax ÷ 12. 10% penalty if late (PwC).
  **Open question for the accountant:** which regime the company is in. That's why it's not in the auto-calendar yet.
- **Contributions on wages:** employee 9.5% social + 1.7% health = 11.2%. Employer 15% social + 1.7% health =
  16.7%. Social base from 50,000 (minimum wage) up to **186,416 lek/month** (2026); health on the full gross wage.
  One source adds 1% unemployment for the employee: confirm.
- **Minimum wage:** 50,000 lek/month from 1 Jan 2026 (VKM 776, 19.12.2025).
- **Tax on wages (TAP, monthly, Ligji 29/2023), the most common version:**
  - 0% up to 50,000 gross;
  - 50,001–60,000: 13% × (gross − 35,000);
  - 60,001–200,000: 13% × (gross − 30,000);
  - above 200,000: 22,100 + 23% × (gross − 200,000).
  - Sources disagree on the lower bands, so **this must be confirmed by the accountant** before Jarvis shows it.
- **Late payment:** interest about 0.06% per day on unpaid tax (secondary source), plus fines under Ligji 9920/2008.
- **Building tax:** 0.05% (homes) / 0.20% (commercial) per year. Unfinished buildings past the permit deadline pay 30%.

## Labour (for the crew)
- Labour Code: Ligji 7961/1995, amended (latest by Ligji 91/2024).
- Overtime needs a reason and the worker's consent, and is paid at least **+25%** on working days and **+50%** on
  rest days, holidays and at night (22–06). Maximum overtime is set in the contract.
- Every worker must have a written contract and be declared to the tax office before starting work. Undeclared
  work is fined. **Amount not confirmed; ask the accountant.**
- Site safety: Ligji 10237/2010 for safety and health at work.

## Recommendations Jarvis may give (with the source)
- Pay TVSH by the 14th and payroll by the 20th, so you don't pay interest of 0.06% per day.
- Watch turnover against 14,000,000 lek (0% profit tax) and, from 2027, 5,000,000 (TVSH threshold).
- Norm workers paid per m² in cash: ask the accountant how to declare them (contract, contributions).
- Keep every receipt in the right folder: costs without a document are not deductible.

## Sources (checked 2026-11-17)
- PwC Worldwide Tax Summaries, Albania (reviewed 22.07.2026): https://taxsummaries.pwc.com/albania/corporate/tax-administration ·
  https://taxsummaries.pwc.com/albania/corporate/other-taxes · https://taxsummaries.pwc.com/albania/individual/taxes-on-personal-income ·
  https://taxsummaries.pwc.com/albania/individual/other-taxes
- DPT/ATSH tax calendar: https://www.tatime.gov.al · https://ata.gov.al/2020/02/03/kalendari-tatimor-afatet-per-deklarimin-dhe-pagesen-e-detyrimeve-per-biznesin/
- Secondary (accounting firms, confirm): https://sherbimekontabiliteti.al/guida/albania-tax-deadlines-2026/ ·
  https://sherbimekontabiliteti.al/guida/tatimi-mbi-pagen-shkalla-progresive-2025/ · https://www.visionconsulting.al/en/albania-tax-deadlines-declarations-and-calendar/
- Labour: https://inspektoriatipunes.gov.al (overtime information sheet) · Kodi i Punës, Ligji 7961/1995 i ndryshuar

## Changes
- 2026-11-17: first version, compiled from the sources above. Waiting for the accountant to confirm.
