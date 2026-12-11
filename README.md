[![Python application](https://github.com/mtlr05/finagle/actions/workflows/python-app.yml/badge.svg)](https://github.com/mtlr05/finagle/actions/workflows/python-app.yml)

# Finagle

Python package for modelling the financials of a publicly traded company: forecast operating results, derive free cash flows (FCF, FCFE, FCFF), allocate cash (debt paydown, buybacks, dividends, M&A, balance-sheet cash), and run DCF / dividend-discount valuations. Results can be exported to an Excel report via a template.

The package centers on the `company` class in `finagle/company.py`. Copy [`Valuation_template.ipynb`](Valuation_template.ipynb) into a local working folder to start a new company. Worked examples also live in `tests/Valuation notebook.ipynb` and the pytest suite.

## Repository contents

```
finagle/
├── finagle/
│   ├── __init__.py              # exports company
│   ├── company.py               # company class
│   ├── sec.py                   # latest 10-K year-0 figures
│   └── agent/                   # valuation from an article, for agents
├── examples/
│   ├── sample_article.md        # fictional article
│   └── article_case.json        # case built from that article
├── AGENTS.md                    # instructions an agent reads first
├── Valuation_template.ipynb     # copy into a local folder for a new ticker
├── company_template.xlsx        # display_fin() Excel template
├── FCF_distribution.PNG         # cashflow overview diagram
├── FCF_relations.png            # valuation / cashflow relations
├── tests/
│   ├── Valuation notebook.ipynb
│   ├── test_company.py
│   └── *.pkl                    # golden value() snapshots
├── setup.py
├── requirements.txt             # CI / dev dependencies
└── .github/workflows/python-app.yml
```

## Install

Clone the repo, then from the project root install in editable mode so `display_fin()` can resolve `company_template.xlsx` next to the package:

```bash
pip install -e .
```

Or with conda (from a conda terminal):

```bash
conda develop .
```

Runtime dependencies (from `setup.py`): `numpy`, `pandas`, `openpyxl`, `scipy`, `xlrd`. CI runs on Python **3.9.12**; `setup.py` does not currently declare `python_requires`.

For development / CI, `requirements.txt` also includes `pytest` and `flake8`.

## Quick start

Typical EBITDA-based path:

```
forecast_* → load_financials → fcf_from_ebitda → (optional fcf_to_*) → value → display_fin
```

```python
import finagle as cmp

financials = {
    'date': '2021-9-30',
    'ebitda': [881],
    'capex': [64, 90, 90, 90],
    'dwc': [0] + [0] * 10,
    'tax': [192],
    'da': [79, 79],
    'debt': [759] * 11,
    'interest': [33],
    'cash': 390.4,
    'nol': 0,
    'noa': 0,
}

c = cmp.company(
    ticker='ATKR', rd=0.05, re=0.09, t=0.21,
    shares=46, gt=0.02, roict=0.17, year=10, dividend=[0],
)
c.forecast_ebitda(881, [0.10, 0.05], financials)
c.forecast_capex(financials['capex'], financials)
c.load_financials(financials=financials.copy())
c.fcf_from_ebitda()
c.fcf_to_debt(leverage=2, year_d=3)
c.fcf_to_allocate(price=113, dp='constant', buybacks=[0.0, 500, 500])
c.value()
c.display_fin()  # writes ATKR.xlsx
```

See [Example](#example) for a full ATKR case with acquisitions. For a new company, copy [`Valuation_template.ipynb`](Valuation_template.ipynb) into a local working folder. `tests/Valuation notebook.ipynb` has additional scenarios.

## Typical workflow

Methods should generally be run in this order:

1. `company(...)` — optionally pass `financials` to load immediately
2. `forecast_ebitda`, then `forecast_dwc`, then `forecast_sbc`, then `forecast_capex`. These store series on the instance. They do not change the dict. Call `forecast_dwc` before `forecast_capex`, and call `forecast_sbc` before `forecast_capex` when capex methods 1 and 2 should use a terminal SBC rate. `load_financials` overlays the stored series.
3. `load_financials` — after any `forecast_*` call, even if `financials` went to `__init__`. Otherwise only if not loaded in `__init__`.
4. `fcf_from_ebitda` **or** `fcf_from_earnings` (or pass `fcfe` / `fcff` / `fcf` into the constructor for a direct DCF)
5. Optional capital actions (many re-call `fcf_from_ebitda`): `fcf_to_acquire`, `fcf_to_debt`, `noa_to_dispose`, then `fcf_to_allocate` / `fcf_to_buyback` / `fcf_to_bs`
6. `value()` once FCF and allocation decisions are final
7. `display_fin()` last, for the Excel report

```mermaid
flowchart LR
  init[company init]
  forecast[forecast_ebitda / dwc / sbc / capex]
  load[load_financials]
  fcf[fcf_from_ebitda or fcf_from_earnings]
  allocate[fcf_to_acquire / debt / allocate]
  value[value]
  display[display_fin]
  init --> forecast --> load --> fcf --> allocate --> value --> display
```

If none of the allocation methods are called (and debt is constant), then FCF = FCFE and dividends / buybacks remain at policy defaults (often zero beyond year 0).

## Constructor reference

```python
company(
    financials=None, ticker=None, re=None, rd=None, t=None, te=None,
    shares=1, price=0, gt=0, fcfe=None, fcff=None, fcf=None,
    roict=0.15, year=6, dividend=0,
)
```

| Parameter | Default | Purpose |
|-----------|---------|---------|
| `financials` | `None` | Dict of financial inputs; if provided, calls `load_financials()` immediately. A later `forecast_*` call still needs `load_financials`. |
| `ticker` | `None` | Ticker symbol; used for `{ticker}.log` and `{ticker}.xlsx` |
| `re` | `None` | Cost of equity |
| `rd` | `None` | Cost of debt |
| `t` | `None` | Marginal tax rate |
| `te` | `None` | Effective tax rate for year 1; if `None`, derived in `fcf_from_ebitda` |
| `shares` | `1` | Shares outstanding (all classes) |
| `price` | `0` | Current share price |
| `gt` | `0` | Terminal growth rate |
| `fcfe` / `fcff` / `fcf` | `None` | Optional direct cash-flow series for DCF without a full build |
| `roict` | `0.15` | Terminal ROIC; used for terminal depreciation and, with `forecast_capex`, terminal capex |
| `forecast_capex` `lam` | `0` | Not a constructor argument. Inflation pass-through on `forecast_capex`; `inflation` defaults to `0.02`. `0` is `gt/roict`. `1` is Bradley-Jarrell |
| `year` | `6` | Final forecast year (year before terminal) |
| `dividend` | `0` | Current dividend policy (`float`/`int` or `list`) |

Side effects: logging to `{ticker}.log`; `self.years = list(range(year + 1))`.

Import: `import finagle as cmp` then `cmp.company(...)` (the package exports only the `company` class).

## `financials` dict schema

Each value may be a scalar or a list. Index 0 is the trailing-twelve-months (TTM) / baseline year. `date` must be a string in `'%Y-%m-%d'` form; `load_financials` expands it to annual dates for the horizon.

### Core keys

| Key | Role | Typical length |
|-----|------|----------------|
| `date` | Last reporting date | 1 |
| `ebitda` | EBITDA | 1 or full horizon |
| `capex` | Capital expenditure | 1 or full horizon |
| `dwc` | Change in non-cash working capital | full horizon |
| `tax` | TTM reported taxes | 1 |
| `da` | TTM depreciation & amortization | 1 (later years often calculated) |
| `debt` | Short + long-term debt | full horizon |
| `cash` | Excess cash / short-term investments | 1 |
| `nol` | Net operating losses | 1 |
| `noa` | Non-operating assets | 1 |

### Also required for the EBITDA path

| Key | Notes |
|-----|--------|
| `interest` | Year-0 interest kept; later years from `rd * prior debt` |
| `sbc` | Stock-based compensation; must be complete (non-NaN) for datacheck |
| `revenue` | Must exist as a column; often filled by `forecast_ebitda` |

### Other paths and auto-added columns

- **Earnings path:** provide `e` (earnings) for `fcf_from_earnings`.
- **Auto-added on load:** `shares`, `price`, `MnA`, `buybacks`, `cashBS`.

If `ebitda` is present, missing required columns or NaNs in `ebitda`, `capex`, `dwc`, `debt`, or `sbc` raise `ValueError` at load and name the problem. Extra keys are ignored. A dict with no `ebitda` column (direct FCFE, or earnings via `e`) is not held to the EBITDA column list.

## Latest 10-K baseline

`finagle.sec.last_10k` reads year-0 figures from the company's latest 10-K. It is not imported by `import finagle`, and it does not load a `company` or write `self.fin`.

```python
from finagle.sec import last_10k

baseline = last_10k("ATKR", user_agent="Your Name you@example.com")
baseline.provenance   # key, value, tags, raw dollars, period end, note
baseline.financials   # only the keys that resolved
```

The SEC rejects requests that do not identify the caller, so `user_agent` is required and should include a name and an email address. Dollar amounts are divided by `scale` (default one million), which matches the notebooks. `provenance` keeps the unscaled dollar amount.

`financials` is shaped for year 0 only: `date` is `'%Y-%m-%d'`, `cash` is a number, and `revenue`, `tax`, `interest`, `da`, `capex`, `sbc`, `ebitda`, and `debt` are one-element lists. Copy the values you accept into your own dict. A one-element `debt` list is not a full horizon. `dwc`, `nol`, `noa`, shares, and price are not extracted.

EBITDA is operating income plus depreciation and amortization plus stock-based compensation. D&A uses `DepreciationDepletionAndAmortization` when that tag is present. Otherwise it sums `DepreciationAndAmortization` (or `Depreciation`) and `AmortizationOfIntangibleAssets` when that intangible line is larger than the combined tag, so a separate intangible amortization charge is not dropped or counted twice. If stock-based compensation is missing, EBITDA is still operating income plus D&A and the note says the add-back was skipped. Debt is short-term plus long-term, without adding a current portion that is already inside `LongTermDebt`. Cash is cash and cash equivalents plus short-term investments when that fact is present.

The period is the last fiscal year on that 10-K. It matches trailing twelve months only while that 10-K is still the latest report. [`Valuation_template.ipynb`](Valuation_template.ipynb) has an optional cell that displays `provenance` and does not fill `financials`.

## Valuing from an article (agents)

`finagle.agent` lets an AI agent, such as Grok, value a company from a stock article. `import finagle` does not load it, and it does not change how `company` or the notebooks work.

The agent reads the article, and any other files you attach, fills the remaining baseline figures from the SEC and yfinance, and writes a case: each figure plus its source (`prompt`, `article`, `attachment`, `10k`, `yahoo`, or `assumption`) and a quote or reason. It does not write method calls. `run_case` validates the case, turns it into the same `company` methods a notebook would call, in the order `company` replays them, and runs `value()` in a temporary directory. The result has both values per share, the assumptions, any log errors, and `notebook_code`, which you can paste into a notebook to rerun the case yourself.

```python
import json
from finagle.agent import run_case, validate_case

case = json.load(open("examples/article_case.json"))
validate_case(case)        # errors, missing fields, warnings
result = run_case(case)
result["value_per_share"], result["value_per_share_DDM"]
print(result["notebook_code"])
```

[`examples/article_case.json`](examples/article_case.json) is built from [`examples/sample_article.md`](examples/sample_article.md), a fictional article. Its only warning is that the quoted price is older than the publication date.

### Where year 0 comes from

Year 0 is the last completed fiscal year, never trailing twelve months, because EBITDA growth is measured from it. Each baseline figure comes from the first source that has it for that year:

1. a figure you state in the request
2. the primary article, pasted or attached
3. any other attachments, in the order you give (another article, an investor presentation, or financials)
4. the SEC 10-K, skipped for Canadian companies
5. yfinance

`build_baseline` does the merge. The baseline year is the highest source's fiscal year; lower sources only fill that same year, and a newer fiscal year in the data is reported as a warning. Every reported figure carries `basis: "fiscal_year"`, its `period_end`, and its `currency`, and `validate_case` rejects a mix of years or currencies.

When a value is still empty, the merge fills it. The EBITDA margin `me` is year-0 EBITDA over revenue. The contribution margin `mc` is the average of `me` and the gross margin, or `me` when gross margin was not found. The forecast uses those margins so the years after any stated growth list follow sales. A stated EBITDA growth rate is kept. The cost of equity is 0.055 plus the 10-year yield of the reporting currency, terminal growth equals that yield and cannot exceed it, and terminal ROIC is 15 percent. The inflation pass-through `lam` is 0.25. Expected inflation is the FRED 10-year breakeven for USD, the IMF furthest-year CPI projection for another mapped currency, and 0.02 when neither loads. The reinvestment rate is `(gt - lam * inflation) / (roict - lam * inflation)`. The price is the last close. With no debt policy, the target leverage is the year-0 Debt/EBITDA. A buyback uses a proportional price path. Working capital is held at its year-0 share of revenue when that balance loads from the 10-K or yfinance, and is left unchanged when it does not. `forecast_dwc` runs before `forecast_capex`.

```python
from finagle.agent import build_baseline
from finagle.agent.schema import leaf

article = {
    "ebitda": leaf(7000, "article", "<quote from the article>", period_end="2026-04-26",
                   basis="fiscal_year", currency="USD"),
}
result = build_baseline("ATD.TO", article=article)
result["baseline"], result["shares"], result["price"]
result["sources_used"], result["skipped"], result["warnings"], result["layers"]
```

A follow-up takes the case `run_case` returned, changes the leaves you name, and reruns. It does not reread the article or call the SEC or yfinance. Derived assumptions whose inputs changed are recomputed from the numbers already in the case.

```python
from finagle.agent import update_case
from finagle.agent.schema import leaf

revised = update_case(result["case"], {
    "rates": {"gt": leaf(0.02, "prompt", "use 2% terminal growth")},
})
```

Canadian companies use the TSX symbol yfinance knows, such as `ATD.TO`, or `.V` for the TSX Venture. When a listing trades in a different currency from its statements, for example a TSX stock that reports in US dollars, `price` is converted to the reporting currency and the quoted price is kept in the evidence.

yfinance is optional: `pip install -e ".[yahoo]"`. It is unofficial, Yahoo limits its data to personal use, and its row names change, so check figures against a filing when they matter. EBITDA from yfinance is rebuilt as operating income plus D&A plus stock-based compensation, and its `Total Debt` can include leases.

### Connecting a Bot

If a bot can clone this repository and run Python, point it at [`AGENTS.md`](AGENTS.md). An article is optional. The minimum input is a ticker and one year-1 forecast: sales, sales growth, EBITDA, or EBITDA growth. Year 0 comes from the SEC and then yfinance. One year is enough. Later years fade from that rate toward terminal growth.

[`tests/test_agent_hrow_prompt.py`](tests/test_agent_hrow_prompt.py) runs HROW with no article. Any one of these prompts is enough, and they produce the same valuation. The sales dollars are year-1 sales from the growth prompt, and the EBITDA figures are that same year:

```text
run in bot mode, ticker: HROW, this year's sales growth forecast 30%
run in bot mode, ticker: HROW, this year's sales forecast is 353.9939
run in bot mode, ticker: HROW, this year's EBITDA forecast is 101.8668
run in bot mode, ticker: HROW, this year's EBITDA growth forecast is 0.6450559565912504
```

Give the SEC user agent in the prompt, or set `FINAGLE_SEC_USER_AGENT`. For a Canadian company, give the TSX symbol, such as `ATD.TO`.

When you do have an article, paste the text instead of a link, because paywalled posts often will not load for the bot. A presentation file, or a presentation URL you supply, is read as an attachment, including its charts. Attach the company's annual report or 10-K as well when you have it; the agent uses it before the SEC and yfinance.

```text
Value the company in the article below using the finagle repo
(https://github.com/mtlr05/finagle). Follow AGENTS.md.
Use the SEC user agent "Your Name you@example.com".

Article:
<paste the article text>
```

Add any assumptions you want held fixed, for example "use a 9% cost of equity and 2% terminal growth unless the article states otherwise". A figure you state outranks the article. Anything you do not state is filled by the defaults above, and what those defaults do not cover is labeled as an assumption. After a run, a follow-up such as "set terminal growth to 2%" is applied with `update_case`, without rereading the documents.

If the bot can only read the repository, or runs somewhere that cannot execute this code, run the MCP server instead. It exposes the same functions as tools, plus the workflow as the `value_from_article` prompt. It needs Python 3.10 or later:

```bash
pip install -e ".[agent,yahoo]"
export FINAGLE_SEC_USER_AGENT="Your Name you@example.com"
python -m finagle.agent.mcp_server --transport stdio
```

Use `--transport streamable-http` for a remote client. Hosting the server at a public address is up to you.

### Schedules repeat after the list ends

`buyback_schedule` repeats its last amount, scaled to free cash flow, for every year after the list. End the list with `0` when a program stops: three years of $100 million is `[0, 100, 100, 100, 0]`. `dividend_per_share` works the same way: after the list ends, the total dividend grows with free cash flow and is never cut. This is how `fcf_to_allocate` and the `dividend` argument already behave in `company`.

## Method reference

### Forecast

#### `forecast_ebitda(ebitda_ttm, gf, financials=None, me=None, mc=None, gsnext=None)`

Build a multi-year EBITDA forecast (and optionally revenue). Growth rates `gf` (float or list) are interpolated to terminal growth `gt`. If `me`, `mc`, and `gsnext` are all set, later years use a margin / sales-growth path. Revenue supplied in `financials` is kept on the earlier years, and the open years between the last supplied revenue and the first calculated revenue are linear in EBITDA. Otherwise EBITDA compounds by growth and `revenue` is filled with `0`. When `financials` is passed, the series are stored on the instance for `load_financials`. The caller's dict is not modified. `financials=None` (used internally for acquisition EBITDA) only returns the list.

#### `forecast_dwc(dwc_f, financials, wc0)`

Hold non-cash working capital at its anchor share of revenue. `dwc_f[0]` is the year-0 change and is not added to the anchor, because `wc0` is already the balance at the end of year 0. With `k` the last explicit index, `WC_k = wc0 + dwc_f[1] + ... + dwc_f[k]`, and each later year is `dwc[i+1] = WC[i] * (revenue[i+1] / revenue[i] - 1)`. When revenue is zero or missing, that year's dwc is 0 and the balance is held. A list that already covers every year is kept. Run this before `forecast_capex`: methods 1 and 2 read the stored dwc. The caller's dict is not modified.

#### `forecast_capex(capex_f, financials, method=None, lam=0, inflation=0.02, N=15)`

Extend a partial capex forecast. `method=None` uses method 1, and falls back to method 2 or 3 when method 1's reinvestment ratio is not positive.

All three methods use the reinvestment rate `b = (gt - lam * inflation) / (roict - lam * inflation)`, and the identity uses `C = b * (1 - t)`. `lam` of 0, the default, is `gt / roict` and ignores inflation. `lam` of 1 is the Bradley-Jarrell rate `(gt - inflation) / (roict - inflation)`. `inflation` defaults to 0.02. The same pair is stored for the terminal depreciation plug, including when method 3 holds the last capex-to-EBITDA ratio and when the capex list is already complete. Call `forecast_sbc` first when a terminal SBC rate is set, because the identity uses that SBC. `forecast_capex` logs a warning whenever `gt` is 0 and `lam` is above 0.

Method 1 is capex convergence. Terminal depreciation is `DA_t = f * capex_t` with `f = (1 - (1 + gt)**-N) / (N * gt)`, and `f = 1` when `gt` is 0: straight-line lives of `N` years on capex that grew at `gt`. With `E` the terminal EBITDA minus SBC, the identity gives `capex_t = (C * E - dwc_t) / (1 - f * (1 - C))`. Capex from `capex[k]` to `capex_t` follows log growth `ln(1 + gt) + a * (year - i) / n` into year `i + 1`, with `n = year - k` and `a = (ln(capex_t / capex[k]) - n * ln(1 + gt)) / ((n + 1) / 2)`. Depreciation from `DA[k]` to the terminal plug uses the same bridge. A bridge with an endpoint that is not positive falls back to revenue, then to a straight line. Method 1 needs `C` above 0, that is `gt` above `lam * inflation`. An explicit `method=1` logs an error otherwise and suggests `method=2`; `method=None` warns and falls back to method 2, or to method 3 when revenue cannot anchor depreciation. It warns when terminal capex is not positive or when terminal depreciation reaches `E`. The derivation follows.

##### Method 1 derivation

**Notation.** $t$ is the final forecast year (`year`). The terminal year is $t + 1$. $E_t$ is EBITDA minus stock-based compensation in year $t$, $EBITDA_t - SBC_t$. $\Delta WC_t$ is the change in non-cash working capital in year $t$. $DA_t$ and $capex_t$ are depreciation and capital expenditure in year $t$. $k$ is the last year with a supplied capex or depreciation figure, and $n = t - k$ is the number of open years.

**Reinvestment identity.** Methods 1, 2, and 3 share one identity. $g_t$ is terminal growth (`gt`), $\lambda$ is the inflation pass-through (`lam`), $\pi$ is expected inflation (`inflation`), $ROIC_t$ is the terminal return on invested capital (`roict`), and $t_{tax}$ is the marginal tax rate (`t`):

$$
b = \frac{g_t - \lambda \pi}{ROIC_t - \lambda \pi}, \qquad C = b \cdot (1 - t_{tax})
$$

$$
capex_t + \Delta WC_t - DA_t = C \cdot (E_t - DA_t)
$$

$\lambda = 0$ reduces $b$ to $g_t / ROIC_t$. $\lambda = 1$ is the Bradley-Jarrell rate, $(g_t - \pi) / (ROIC_t - \pi)$.

**Vintage relationship.** Method 1 closes the identity with a depreciation-to-capex ratio. The assumptions are straight-line depreciation over $N$ years, starting the year after an asset is purchased, and capital expenditure that has grown at one constant rate $g$ for at least $N$ years. Depreciation is then the average of the last $N$ vintages of capex:

$$
DA_t = \frac{1}{N}\sum_{j=1}^{N} capex_{t-j}
$$

With $capex_{t-j} = capex_t \cdot (1+g)^{-j}$:

$$
DA_t = capex_t \cdot \frac{1}{N}\sum_{j=1}^{N}(1+g)^{-j} = capex_t \cdot f(g, N)
$$

$$
f(g, N) = \frac{1 - (1+g)^{-N}}{N g}
$$

As $g \to 0$, $f \to 1$, so depreciation equals capex when growth is zero. The code uses that limit when $g_t = 0$. A convention that also depreciates the current year's capex sums $j = 0$ through $N - 1$ and multiplies $f$ by $(1+g)$. Method 1 uses the first convention.

**Why $g = g_t$.** `value()` capitalizes the cash flow after year $t$ as a perpetuity growing at $g_t$. For that year to be a steady state, depreciation, capex, and operating profit must all grow at $g_t$ afterward, which holds only when $DA_t / capex_t$ stays at $f(g_t, N)$. A capex compound annual growth rate over the explicit years would put that transition into a formula that assumes a steady state. That rate covers at most $n$ of the $N$ vintages, and it depends on $capex_t$, so $g$ and $capex_t$ would have to be solved together as a fixed point. Method 1 sets $g = g_t$.

**Closed form.** Substitute $DA_t = f \cdot capex_t$, with $f = f(g_t, N)$, into the identity. The two equations are linear in $capex_t$ and $DA_t$, so no iteration is needed:

$$
capex_t = \frac{C \cdot E_t - \Delta WC_t}{1 - f \cdot (1 - C)}, \qquad DA_t = f \cdot capex_t
$$

`fcf_from_ebitda` recomputes terminal depreciation from the same identity, $DA_t = (capex_t + \Delta WC_t - C \cdot E_t) / (1 - C)$. Given this $capex_t$, that plug returns $f \cdot capex_t$.

**Why $C > 0$ is required.** Rearrange the identity with $DA_t = f \cdot capex_t$:

$$
capex_t \cdot (1 - f) + \Delta WC_t = C \cdot (E_t - DA_t)
$$

When $g_t > 0$, $f < 1$. With positive capex and a working-capital change that is not largely negative, the left side is positive. $C \le 0$ can balance that only if $E_t - DA_t \le 0$, so terminal operating profit after stock-based compensation is not positive, or if capex itself is negative. At $C = 0$ the only solution is $capex_t = -\Delta WC_t / (1 - f)$, which is negative when working capital still grows. At $g_t = 0$, $f = 1$ and the denominator of the closed form equals $C$, so there is no solution when $C = 0$.

The vintage model implies positive net investment in fixed assets whenever $g_t > 0$, because capex exceeds depreciation. A reinvestment ratio at or below zero contradicts that. An explicit `method=1` logs an error and returns no capex. `method=None` logs a warning and falls back to method 2, or to method 3 when revenue cannot anchor depreciation. Separately, `forecast_capex` warns whenever $g_t = 0$ and $\lambda > 0$, because that pair makes $C$ negative.

**Bridges.** Open years between the last supplied value and the terminal value follow log growth that fades linearly to $g_t$, the same shape `__stream` uses for growth rates. With $n = t - k$, the log growth from year $i$ into year $i+1$ is

$$
\ell_i = \ln(1 + g_t) + a \cdot \frac{t - i}{n}, \qquad i = k, \ldots, t - 1
$$

The weights on $a$ sum to $(n+1)/2$, because $\sum_{i=k}^{t-1}(t-i)/n = \sum_{m=1}^{n} m/n = (n+1)/2$. Requiring those growth steps to connect $capex_k$ to $capex_t$ fixes $a$:

$$
a = \frac{\ln(capex_t / capex_k) - n\ln(1+g_t)}{(n+1)/2}
$$

The level in year $i$ is then

$$
\ln\frac{X_i}{X_k} = (i - k)\ln(1+g_t) + \frac{a}{n}\sum_{m=k}^{i-1}(t - m)
$$

Growth into year $t$ is $\ln(1+g_t) + a/n$. Growth reaches $g_t$ only in the step from year $t$ to year $t+1$, which is the step the terminal value capitalizes. Depreciation uses the same bridge from $DA_k$ to the plug $DA_t$, with its own $a$. When an endpoint is not positive, the log bridge is undefined. Capex then falls back to a bridge that is linear in revenue, and then to a straight line in time. Depreciation falls back to the revenue or EBITDA bridge.

**Assumptions and caveats.** $N$ sets capital intensity by itself. Company history enters only through the bridge, so $capex_t / E_t$ depends only on $C$, $f(g_t, N)$, and $\Delta WC_t / E_t$. Two companies with the same $N$, $g_t$, reinvestment ratio, and $\Delta WC_t / E_t$ get the same $DA_t / E_t$. $N$ is better chosen per company, for example as gross property, plant, and equipment divided by annual depreciation.

The formula also assumes year $t$ is already in steady state. A check is to depreciate the bridged capex path itself, $\frac{1}{N}\sum_{j=1}^{N} capex_{t-j}$, and compare it with $f \cdot capex_t$. On the HROW v07 case at `gt = 0.05103`, the formula gives 398.9 and the vintage sum of the model's own capex path gives 153.7. The gap means the transition is not finished by year $t$, so the terminal value treats the extra depreciation as permanent. A longer `year` closes the gap. Changing the bridge does not, because the bridge cannot change $capex_t$ or $DA_t$.

Method 2 does not use this formula. It sets $DA_t$ from the last supplied depreciation-to-revenue ratio, so company history sets capital intensity, and it still runs when $C \le 0$.

Method 2 sets terminal depreciation to `DA[k] / revenue[k] * revenue[year]` and solves terminal capex from the reinvestment rate. Open capex years use the same log-growth fade as method 1. Depreciation stays on the revenue bridge, so the depreciation-to-revenue ratio holds in every open year. A capex endpoint that is not positive falls back to a bridge that is linear in revenue, and then to a straight line in time. It logs an error and does not write capex when that revenue is missing, or when `roict - lam * inflation` is not positive.

Method 3 holds the last capex/EBITDA ratio. A list that already covers every year is left as given. EBITDA comes from a stored `forecast_ebitda` result when that exists, otherwise from `financials['ebitda']`. The completed series is stored on the instance. Negative terminal capex is a warning; the forecast is still returned.

#### `forecast_sbc(sbc_f, financials, sbc_rate_t=None)`

Forecast stock-based compensation as a fraction of EBITDA. Partial forecasts are extended by interpolating toward `sbc_rate_t`, or by holding the last year's ratio if `sbc_rate_t` is `None`. The completed series is stored on the instance.

### Load

#### `load_financials(financials)`

Copy the `financials` dict, overlay any series stored by `forecast_*`, and convert that into `self.fin` (date-indexed DataFrame). Initialize `MnA` / `buybacks` / `cashBS`, copy year-0 cash into `cashBS` and `self.cash0`, and run the datacheck. Call it after the last `forecast_*` call, even when `financials` was passed to the constructor: that is the only step that puts the stored forecasts into the model. You can skip it only when no `forecast_*` method runs and `financials` went to the constructor. It also clears recorded capital actions, so it has to come before `fcf_from_ebitda` and every `fcf_to_*` call. Later capital-action calls are recorded and replayed from this loaded snapshot in a fixed order: free cash flow, acquisitions, disposals, debt target, then one distribution method.

### Build free cash flow

#### `fcf_from_earnings(payout=1, gf=0, ROE=1)`

Grow earnings (`e`) and set `fcfe = e * payout`. Terminal payout is `1 - gt/ROE`. Requires `data_for_earnings`.

#### `fcf_from_ebitda()`

Full EBITDA → interest / DA / tax / NOL → `fcf` / `fcfe` / `fcff` pipeline. Creates or updates many `fin` columns (`interest`, `da`, `income_pretax`, `tax`, `tax_cash`, `dividend_policy`, cumulative `cash`, etc.). Often re-called by debt, acquisition, and disposal methods. Requires `data_for_ebitda`.

### Capital allocation

#### `fcf_to_debt(leverage=3, year_d=1)`

Path debt toward a Debt/EBITDA target starting at `year_d`, constrained by available FCF/cash when delevering. Re-runs `fcf_from_ebitda()` for interest/FCF convergence. Prerequisite: FCF already calculated.

#### `fcf_to_bs()`

Accumulate undistributed FCFE on `cashBS`, pay dividends per `dividend_policy`, and distribute remaining cash as a terminal dividend. Sets `self.cash0 = 0` so year-0 cash is not double-counted in the DDM. Called automatically by `fcf_to_allocate`.

#### `fcf_to_buyback(price, dp='proportional')`

Use FCFE (minus dividend policy) for buybacks; reduce share count; update the price path. `dp` controls price evolution (see below). Sets `self.cash0 = 0` and `self.buybacks = True`.

#### `fcf_to_allocate(price, dp='proportional', buybacks=None)`

General cash allocation. `buybacks=None` buys back as much as possible via `fcf_to_buyback`; otherwise a fixed buyback schedule (list/float/int) is applied and remaining cash goes to the balance sheet via `fcf_to_bs`.

#### `fcf_to_acquire(adjust_cash, year_a=1, ebitda_frac=0.1, multiple=10, leverage=3, gnext=0.1, cap_frac=0.2)`

Model an acquisition: lift EBITDA, add debt (`leverage *` acquired EBITDA), record cash outlay in `MnA` at `multiple *` acquired EBITDA, add capex as `cap_frac` of incremental EBITDA, then recalculate FCF. If `adjust_cash` is `True` and `year_a == 0`, year-0 cash is reduced by the equity portion of the purchase. Returns the incremental EBITDA series.

#### `noa_to_dispose(dnoa, tax=0, year_dis=1)`

Dispose of non-operating assets: reduce `noa` and credit `MnA` by `-dnoa * (1 - tax)` (cash inflow), then recalculate FCF.

### Share-price path (`dp`)

Used by `fcf_to_buyback` and `fcf_to_allocate`:

| Value | Meaning |
|-------|---------|
| `'proportional'` (default) | Hold forward EV/EBITDA multiple vs year 1; update price each year |
| `'constant'` | Keep share price constant at the provided `price` |

### Valuation and report

#### `value()`

Discount FCFE (equity), FCFF (firm), and dividends (DDM). Sets `equity`, `firm`, `DDM`, `value_per_share`, `value_per_share_DDM`, `EV` / `wacc`, and optionally `vpsbb` if buybacks were used. Returns `(self.fin['equity'], self.fin['firm'])`. On the earnings-only path, firm value is `None`. Run **after** all FCF and allocation steps.

#### `display_fin()`

Build a styled summary table and write `{ticker}.xlsx` from `company_template.xlsx` (repo root). Run last, after `value()`.

## Overview of the cashflows

The following diagram shows key functional flows between inputs and methods to generate the various forecasts.

![FCF_distribution](FCF_distribution.PNG)

Effectively if none of the allocation methods are called (and debt is constant) then FCF = FCFE = Dividends and Buybacks = 0.

These cashflows are the basis for the valuations calculated with the `value()` method.

## Overview of the valuation methods

Below is a figure which explains the various cashflows and values which are calculated using these cashflows.

![relationship between cashflows](FCF_relations.png)

A valuation based on FCFE discounts these cashflows to present from the period in which they are generated. If additional precision is desired, one can allocate the FCFE: cash can be used for buybacks, dividends, or stored on the balance sheet. This is done using `fcf_to_allocate()` (or alternatively `fcf_to_buyback()` or `fcf_to_bs()`). If one of these methods is invoked, the valuation provided by the dividend discount model (`value_per_share_DDM`) will differ from the basic discounted FCFE model (`value_per_share`) as provided in the Excel report.

## Terminal equity cash flow (`fcfet`)

On the EBITDA path, `value()` discounts explicit FCFE through the last forecast year and then a growing perpetuity. `fcfet` is free cash flow to equity in the first year after that forecast. It is not a column on `fin`. Equity value at the end of the final forecast year is `fcfet / (re - gt)`. The dividend-discount terminal value uses the same cash flow divided by the ending share count.

`fcf` in the final forecast year is after interest and before net borrowing. Interest that year is `rd` times prior-year debt. The first perpetuity year is built from these assumptions:

- EBITDA, stock-based compensation, capex, the change in working capital, and cash tax aside from the interest shield all grow at `gt`.
- Opening debt is the final forecast year's ending debt, so interest is `rd` times that balance.
- Debt then grows at `gt`, so net borrowing equals `gt` times ending debt.
- The interest tax shield is at the marginal rate `t`. One more dollar of interest changes `fcf` by `-(1 - t)`.

Growing last year's `fcf` by `(1 + gt)` grows the operating items and also grows the deduction of last year's interest, `rd * Debt_prior`. Next year's interest is `rd * Debt`, with `Debt = Debt_prior + dDebt`. The pretax gap between that grown interest bill and next year's interest is `rd * (dDebt - gt * Debt_prior)`. After tax, the gap is added back. Next year's borrowing is added once.

```text
fcfet = fcf * (1 + gt)
      + (1 - t) * rd * (gt * Debt_prior - dDebt)
      + gt * Debt
```

`Debt_prior` is ending debt minus `dDebt`.

Two reductions check the expression. With no growth and no debt change, the last two terms are zero and `fcfet = fcf`. When debt already grew at `gt` in the final forecast year (`dDebt = gt * Debt_prior`), the interest correction is zero and `gt * Debt = dDebt * (1 + gt)`, so `fcfet = (fcf + dDebt) * (1 + gt)`. That is last year's free cash flow to equity, before any acquisition cash in `MnA`, grown at `gt`.

## Treatment and interpretation of cash

It is well known that equity value is the NPV of the FCFE adjusted for on-balance-sheet cash. What is implicit in this definition is that the FCFE (and the current on-balance-sheet cash) is distributed to the investor in the period in which it is generated. Cash as forecast in the `fin` dataframe is the cumulative FCFE over the course of the forecast period, so as it relates to the valuation it is not accumulated on the balance sheet. The one exception is the first column, for the baseline year (year 0), which is meant to be the cash on the balance sheet. In the case of the DDM, any cash accumulated on the balance sheet is distributed in the final year of the forecast in the form of a dividend. Terminal equity values used in both methods are the same, though per-share values will differ if buybacks reduced the share count. If no allocation method is invoked, the DDM and FCFE models will give the same results.

The effect of retaining cash on the balance sheet can be evaluated using `fcf_to_bs`. The amount of cash on the balance sheet can be observed using `cashBS` in the `fin` dataframe. The effect of using this method on the valuation can be seen in the DDM model.

Because of these points:

1. Cash should never be negative, since this would imply that investors are paying in capital in the form of a capital raise, which is not currently handled by the class. Since on-balance-sheet cash is part of net debt, requirements for cash should be handled by increasing debt.
2. Negative FCFE should be interpreted with caution (beyond year 1) of the forecast, since this would imply that investors are paying in capital. The exception can be year 1, which can offset up to the amount of cash which was on the balance sheet in year 0.
3. For cases with negative FCFE, it may be advisable to use the `fcf_to_bs` method.
4. The terminal value of the equity-based approach is equal to the terminal value of the DDM model times the share count.

## Outputs

### `self.fin` DataFrame

After a full EBITDA run plus `value()`, key columns include those exported by `display_fin()`:

`revenue`, `ebitda`, `sbc`, `da`, `interest`, `income_pretax`, `nol`, `income_taxable`, `tax_cash`, `tax`, `capex`, `MnA`, `dDebt`, `dwc`, `fcf`, `fcfe`, `fcff`, `buybacks`, `dividend`, `cash`, `cashBS`, `noa`, `equity`, `debt`, `EV`, `wacc`, `firm`, `shares`, `price`, `value_per_share`, `value_per_share_DDM`.

### Return values and files

| Output | Description |
|--------|-------------|
| `value()` return | `(equity, firm)` series on `self.fin` |
| `{ticker}.xlsx` | Excel report from `company_template.xlsx` |
| `{ticker}.log` | Run log written during modelling |

## Valuation notebook and worked examples

[`Valuation_template.ipynb`](Valuation_template.ipynb) is the starting point for a new company. Copy it into a local working folder, rename it to the ticker, and run it there. `{ticker}.xlsx` and `{ticker}.log` are written in that folder. The notebook lists every public method and where it belongs in the workflow.

[`tests/Valuation notebook.ipynb`](tests/Valuation%20notebook.ipynb) contains sample problems that can be modified as further examples.

The pytest suite mirrors several of those paths (golden `.pkl` comparisons of `value()` results):

| Scenario | Test / focus | Key methods |
|----------|--------------|-------------|
| Direct FCFE DCF | `test_value` | constructor `fcfe=...`, `value()` |
| Earnings / payout model | `test_fcf_from_earnings` | `fcf_from_earnings`, `value()` |
| Full EBITDA + debt + buybacks | `test_fcf_from_ebitda` | `fcf_from_ebitda`, `fcf_to_debt`, `fcf_to_buyback` |
| Forecast then load | `test_forecast_ebitda` | `forecast_ebitda`, `load_financials`, … |
| Acquisition | `test_fcf_to_acquire` | `fcf_to_acquire` |
| Allocate + SBC | `test_fcf_to_allocate` | `forecast_sbc`, `fcf_to_allocate` |

## Company template

[`company_template.xlsx`](company_template.xlsx) at the repo root is filled by `display_fin()`. The method writes a `{ticker}.xlsx` workbook (raw data + report sheets) beside the process working directory. Editable install from a clone is expected so the template path (`../company_template.xlsx` relative to `finagle/company.py`) resolves correctly.

## Development and tests

From the repo root:

```bash
pip install -r requirements.txt -e .
pytest
```

CI (`.github/workflows/python-app.yml`) runs on pushes and pull requests to `main` using Python 3.9.12 and `pytest`. Tests compare `value()` outputs to pickled snapshots under `tests/`. The `test_agent_*` files replay several of those snapshots through `run_case`, run the article example, and test the baseline sources with fake SEC and yfinance clients, so they need no network. The MCP tests are skipped unless the `agent` extra is installed, which needs Python 3.10 or later.

## Known limitations

- Equity issuance / capital raises are not modelled; avoid negative cash, and treat negative FCFE after year 1 with caution (see cash section above).
- An EBITDA case with missing columns or NaNs in the forecast series raises `ValueError` at load. Direct FCFE and earnings-only cases are not checked against the EBITDA column list.
- Terminal depreciation can log a warning if capex / ROIC / growth imply negative terminal DA. Method 1 can log a warning for negative terminal capex. The valuation still completes.
- `display_fin()` loads the template with a Windows-style path relative to the package and expects the repo layout (template at project root).
- Acquisitions that drive cash below zero log an error; lower EBITDA or raise leverage as needed.

## Example

```python
import finagle as cmp

# ATKR post fy22 Q2
# full ebitda based calculation, using forecast_ebitda() and load_financials()
# buybacks at $113 pps

# initializers
rd = 0.05
re = 0.09
t = 0.21
shares = 46  # sharecount at the beginning of 2022, currently closer to 43
gt = 0.02
roict = 0.17  # this could be quite high if there is significant uncapitalized R&D
year = 10  # number of years to forecast; i.e. not including ttm (baseline) year

# company input data
financials = {
    'date': '2021-9-30',
    'ebitda': [881],  # 898 - stock based comp. only the ttm year; other years via forecast_ebitda()
    'capex': [64, 90, 90, 90],
    'dwc': [0, 448.5, 0, 0, 0, 0, 0, 0, 0, 0, 0],  # removed half of the FCF by adjusting WC since were in Q2
    'tax': [192],
    'da': [79, 79],  # don't input for all years since the terminal year should be calculated from capex and ROIC
    'debt': [759, 759, 759, 759, 759, 759, 759, 759, 759, 759, 759],
    'interest': [33],
    'cash': 390.4,
    'nol': 0,
    'noa': 0,
}

ATKR = cmp.company(ticker='ATKR', rd=rd, re=re, t=t, shares=shares, gt=gt, roict=roict, year=year, dividend=[0])
# ATKR.forecast_ebitda(881, [0.4756, -0.3176, -0.1911, 0.10], financials)  # only organic EBITDA
ATKR.forecast_ebitda(881, [0.4756, -0.3233, -0.3096, 0.10], financials)  # only organic EBITDA
ATKR.forecast_capex(financials['capex'], financials)
ATKR.load_financials(financials=financials.copy())
ATKR.fcf_from_ebitda()
ATKR.fcf_to_acquire(year_a=1, ebitda_frac=0.0157, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_acquire(year_a=2, ebitda_frac=0.0227, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_acquire(year_a=3, ebitda_frac=0.0315, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_acquire(year_a=4, ebitda_frac=0.03, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_acquire(year_a=5, ebitda_frac=0.03, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_acquire(year_a=6, ebitda_frac=0.03, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_acquire(year_a=7, ebitda_frac=0.03, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_acquire(year_a=8, ebitda_frac=0.03, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_acquire(year_a=9, ebitda_frac=0.03, multiple=6.5, leverage=0, gnext=0.1, cap_frac=0.12, adjust_cash=False)
ATKR.fcf_to_debt(leverage=2, year_d=3)
ATKR.fcf_to_allocate(price=113, dp='constant', buybacks=[0.0, 500, 500, 500, 0])
ATKR.value()
ATKR.display_fin()
```
