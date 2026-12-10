# Life Planner: Google Sheets builder

`Code.gs` is a Google Apps Script that builds the whole planner (45 tabs, ~9,600 formulas, 36 charts) inside an empty Google Sheet. Install steps for the end user are in [HOW-TO-INSTALL.md](HOW-TO-INSTALL.md).

**Get the script:** https://raw.githubusercontent.com/Maquiz1/planner/main/Code.gs. It opens as plain text: select all, copy, and paste into Extensions ▸ Apps Script. The link always serves the latest version on `main`.

The built workbook runs on formulas only (no script needed afterwards), so it works in the Google Sheets mobile apps. The script adds an optional **Planner** menu on desktop.

## Architecture

- **One source of truth per kind of data.** `Tasks`, `Dates`, `Transactions`, `Wellness`, `Journal`, `Meals` and the monthly `Habits` tabs hold the data. `Dashboard`, `Day`, `Week`, `Month`, `Calendar`, `Year`, `Budget` and `Money Year` are views built from them with FILTER/SORT/SUMIFS.
- **Named ranges** (`CFG_*` settings on Start Here, `DASH_*` and `WSTYPE` helpers on the hidden `Calc` tab, `L_*` dropdown lists on `Lists`) keep formulas readable.
- **Settings** at the top of `Code.gs`: name, year (2027), currency (TShs), week start, 24-hour clock, font, example data, and `EXAMPLE_SCALE` (1000: example amounts are multiplied so they look realistic in TShs; set 1 for $/£/€).
- **Currency display**: multi-letter currencies get a space and no cents (`TShs 1,200,000`); one-character symbols show cents (`$12.50`). Dense month-by-month grids (Budget plan, Savings, Debt, Net Worth, Money Year) show plain numbers so millions fit.
- **Resumable build**: each tab is one step. If a run nears Apps Script's 6-minute limit, it saves its place and `setup` continues on the next run.

## Tests (local, Node 18+)

```bash
node test/mock.js
HF_PATH=/path/to/node_modules/hyperformula MOCK_TODAY=2027-03-10 node test/eval.js /tmp/out
```

- `test/mock.js` runs the builder against a strict mock of the Spreadsheet API. It fails on non-existent methods, out-of-grid ranges, overlapping merges, merges crossing frozen panes, unknown functions, sheets or named ranges in formulas, spill areas that would be blocked, and conditional-format formulas that reference other sheets.
- `test/eval.js` calculates every formula with HyperFormula 3.x (`npm i hyperformula@3`). It shims the few Sheets functions HyperFormula lacks or implements differently (INDIRECT, LET, SPARKLINE, FILTER/SORT semantics, TEXT formats), reports any cell that ends in an error, prints spot-check values, and writes HTML previews to `<out>/html`. Previews show values and layout; they don't show conditional formatting, and charts appear as placeholders.
- `CODE=/path/to/variant.gs` runs either test against a modified copy (for example, other CONFIG values).
