# Real estate market research
**Mortgage finance & private credit · Q2 2026 · Joseph McDonald**

Why did mortgage rates fall when Treasury yields rose? In the year to June 2026, the 10-year yield climbed **20 basis points**. The gap between the mortgage rate and that yield narrowed **48 basis points**. Together, those moves explain the **28 basis point decline** in the 30-year fixed rate.

This project turns a multi-frequency Excel feed into a market briefing for investment and distribution teams. The public edition condenses a 54-slide research presentation into eight charts. [Generate the PowerPoint](#run-the-report) or [inspect the original workflow adapted for Windows](update_deck.py).

![Eight charts covering mortgage rates, Treasury yields, the mortgage gap, SOFR, the yield curve, home prices, listings and sales](markets.svg)

*Last observation available in each month. The time axis varies with coverage. M means millions. One basis point (bp) equals 0.01 percentage point. [Open the full-size dashboard](markets.svg).*

## Reading the evidence

### 01–03 · What changed for borrowers?

| Component | June 2025 | June 2026 | Change |
|---|---:|---:|---:|
| 10-year Treasury | 4.24% | 4.44% | +20 bp |
| Mortgage less Treasury | 253 bp | 205 bp | −48 bp |
| 30-year fixed mortgage | 6.77% | 6.49% | −28 bp |

The annual comparison hides a reversal. From February to June 2026 the mortgage rate **rose 51 bp**, from 5.98% to 6.49%. A borrower who planned a refinance in February faced a different environment by June. For a bridge lending team, the practical question is which exit assumptions were last updated before that move.

Slides 11, 15 and 24 of the source deck separate mortgage conditions, household borrowing costs and the Treasury benchmark. This public calculation uses a simple rate difference. The June mortgage observation is June 25 and the Treasury observation is June 30. The gap can reflect timing, prepayment risk and other factors. It cannot isolate lender margins.

### 04–05 · Why distinguish floating and fixed rates?

SOFR fell from 4.45% to 3.68% over the same year. The 10-year yield moved in the opposite direction. A floating-rate loan can therefore reset lower while longer-term financing remains expensive. To quantify the effect on a portfolio, join each exposure to its reset date, floor, spread and outstanding balance.

The 10-year less 3-month Treasury slope went from zero to +70 bp. This shows where rates moved along the curve. It says little on its own about credit approval rates. These charts adapt the funding and curve questions from slides 3, 4 and 16.

### 06–08 · Are prices and turnover telling the same story?

| Housing measure | Latest observation | One year earlier | YoY |
|---|---:|---:|---:|
| National Case-Shiller index • March | 329.938 | 327.756 | +0.7% |
| Active listings • May | 1,058,693 | 1,036,101 | +2.2% |
| Existing home sales • May | 4,170,000 | 4,040,000 | +3.2% |

The workbook shows modest price appreciation and growth in both listings and reported sales. That combination does not establish how quickly a particular property will sell. For a local review, compare days on market, price reductions and closed sales for similar homes in the same submarket. Do not divide the sales series by the listing count without reconciling their definitions and time units.

Slides 9, 17 and 19 motivate separating housing prices from market activity. Matching each observation to the same month a year earlier reduces seasonal distortion. The dates above are observation months, not release dates. March home prices are deliberately left blank in later months.

## How the report is built

1. **Read the workbook.** Each measure on the DATA FEED sheet has its own date field. The extractor converts Excel serial dates and selects the latest dated numeric value in each month independently. Joining on worksheet row number would mix dates across series.
2. **Align and calculate.** Use January 2023 through June 2026, preserve missing observations, calculate two spreads in basis points and match prior-year months. The sales history begins in May 2025. The snapshot also retains the St. Louis Fed stress series for context.
3. **Render once for two audiences.** The same panel definitions produce an SVG overview for GitHub and an eight-slide PowerPoint with chart, observation month, annual change and interpretation. The commentary is editorial. The data and graphics are calculated in Python.
4. **Refresh the full template separately.** The original Excel Analysis Panel computes the larger research set. The Windows script pairs chart names with PowerPoint shapes by number. All 37 IDs were matched in the supplied files. Chart 34 belongs on slide 3, for example, while chart 2 belongs on slide 5. Matching by slide order would silently mislabel both.
5. **Review before distribution.** Check dates, units, duplicate identifiers and source revisions. Revisit narrative and forecasts separately. The source deck also covers volatility, credit spreads and BDC, mortgage REIT and MBS rotation models. The public brief reports historical observations only and does not reproduce proprietary forecasts or claim investment performance.

## Run the report

Use Python 3.11 in an empty directory with [report.py](report.py). No account, API key or Office installation is required. Running it writes or replaces two outputs in that directory.

```bash
python -m pip install matplotlib==3.10.8 python-pptx==1.0.2 openpyxl
python report.py
```

| Output | Purpose |
|---|---|
| markets.svg | Eight-panel research dashboard |
| market-brief.pptx | Eight presentation slides with analytical commentary |

The embedded monthly snapshot comes from the supplied 2026 workbook. To verify it with the original layout, run `python report.py input.xlsx`. Values come from columns B, E, N, T, AM, AP, AS and FJ, with dates immediately to the left. Recalculate and save Excel first. A mismatch stops the build so that old commentary cannot silently accompany revised figures.

### Full Office workflow

For the original template owner only, [update_deck.py](update_deck.py) requires Windows, desktop Excel and PowerPoint, and pywin32. Run in a dedicated session with trusted copies. This adapted version validates numbered slots, fits pictures inside their existing frames and saves a new presentation. It does not refresh external data or rewrite the slide commentary.

```powershell
py -3.11 -m pip install pywin32
py -3.11 update_deck.py input.xlsx template.pptx refreshed.pptx
```

**Validation scope.** The public generator was run against the source workbook. The template and chart identifiers were checked structurally. The desktop COM workflow requires separate validation in Windows. The private source files are excluded. Figures reflect the workbook snapshot and have not been independently checked against vendor revisions. For research and discussion only.
