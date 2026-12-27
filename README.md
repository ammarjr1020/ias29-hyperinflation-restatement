# IAS 29 Hyperinflation Restatement Tool

Restate a balance sheet and income statement for hyperinflation under **IAS 29**, work out the **gain or loss on the net monetary position**, and download everything as an Excel file built with live formulas.

It is a single web page that runs in your browser. There is nothing to install, it works offline, and your files never leave your computer.

**Try it online:** [ammarjr1020.github.io/ias29-hyperinflation-restatement](https://ammarjr1020.github.io/ias29-hyperinflation-restatement/), then press **Try it with sample data**.

![IAS 29 Hyperinflation Restatement Tool showing the sample data](docs/screenshot.png)

## Why this exists

When prices rise very fast, historical-cost accounts stop meaning much: a building bought three years ago sits on the balance sheet at a fraction of what that money is worth today, and this year's sales in January and December are added together as if a pound in January bought the same as a pound in December. IAS 29 *Financial Reporting in Hyperinflationary Economies* fixes this by restating everything into the money of the reporting date, using a general price index.

Doing this in a spreadsheet by hand is slow and easy to get wrong. This tool does the restatement in seconds and shows every step.

## What it does

- Reads one Excel workbook (or three CSV files) with a **price index**, a **balance sheet** and an **income statement**.
- Restates each balance sheet line according to what it is: monetary, non-monetary at cost, carried at current value, or equity.
- Restates the **comparative** (opening) balance sheet into year-end money.
- Restates every income statement line by the index for the month it happened. Depreciation follows its asset's purchase date, and cost of sales can be rebuilt from restated inventory.
- Works out the **gain or loss on the net monetary position**, then checks it with a separate month-by-month calculation.
- Shows the IAS 29 warning sign: whether inflation over three years is at or above 100%.
- Flags problems in your file in plain words, such as a missing index month or an origin date after the year-end.
- Exports a formatted Excel file. Restated figures are **real Excel formulas**, so you can click any cell and follow the calculation.

## How to use it

Open the [online version](https://ammarjr1020.github.io/ias29-hyperinflation-restatement/) and skip to step 3, or run it from your own computer:

1. On this page, press the green **Code** button, then **Download ZIP**. Unzip the folder.
2. Double-click **`index.html`**. It opens in your web browser (Chrome, Edge, Firefox or Safari).
3. Press **Try it with sample data** to see how it works, or choose your own workbook. Start from the [blank template](samples/ias29-blank-template.xlsx) or the [sample workbook](samples/ias29-sample.xlsx).
4. Check the year-end and the start of the year.
5. Look through the tabs and press **Download Excel file**.

## What your workbook needs

### Price index

| Month | Index |
| --- | --- |
| 2026-11 | 755.52 |
| 2026-12 | 778.19 |

One row per month, oldest first. Months can be written as `2026-12`, `Dec 2026`, `Dec-26` or a real Excel date. Go back far enough to cover the oldest asset you own.

### Balance sheet

| Line | Section | Kind | Origin | Opening | Closing |
| --- | --- | --- | --- | --- | --- |
| Buildings - cost | Asset | Non-monetary | 2023-03 | 120,000 | 120,000 |
| Buildings - accumulated depreciation | Asset | Non-monetary | 2023-03 | -13,200 | -18,000 |
| Trade receivables | Asset | Monetary | | 21,000 | 34,000 |
| Bank loan | Liability | Monetary | | 40,000 | 32,000 |
| Share capital | Equity | Equity | 2023-01 | 100,000 | 100,000 |
| Retained earnings | Equity | Retained earnings | | 66,800 | 105,700 |

- **Kind** is one of:
  - **Monetary:** cash, receivables, payables, loans, tax payable. Not restated.
  - **Non-monetary:** property, equipment, inventory, prepayments and other items at cost. Restated from the origin month.
  - **Current value:** items already measured at their value at the year-end (fair value or net realisable value at that date). Not restated.
  - **Equity:** share capital and similar contributions. Restated from the month they were paid in.
  - **Retained earnings:** worked out by the tool as the balancing figure.
- **Origin** is the month the item was bought or the capital was paid in. Items bought at different times need one row per purchase month. Accumulated depreciation takes the same origin as its asset and is entered as a minus figure.
- Name inventory lines with the word **Inventory** or **Stock** so cost of sales can be rebuilt from them.

### Income statement

| Line | Type | Basis | Origin | 2026-01 | 2026-02 | … | 2026-12 |
| --- | --- | --- | --- | --- | --- | --- | --- |
| Revenue | Income | Monthly | | 17,968 | 18,507 | … | 24,871 |
| Cost of sales | Expense | Inventory | | 10,569 | 10,886 | … | 14,632 |
| Depreciation - buildings | Expense | Origin | 2023-03 | 400 | 400 | … | 400 |
| Dividend paid | Dividend | Monthly | | | | … | |

- **Type** is Income, Expense, Tax or Dividend. Enter amounts as positive numbers: the type decides whether they add or subtract. Dividends are kept out of profit.
- **Basis** is:
  - **Monthly:** each month is restated by its own index.
  - **Origin:** the year's total is restated from the origin month. Use this for depreciation.
  - **Inventory:** cost of sales is rebuilt as restated opening inventory + restated purchases − restated closing inventory.

## How the restatement works

| Step | What happens |
| --- | --- |
| Conversion factor | Factor for a month = index at the year-end ÷ index for that month. |
| Monetary items | Kept as they are: they are already in year-end money. |
| Non-monetary items at cost | Historical amount × factor for the origin month. |
| Current value items | Kept as they are. |
| Equity | Contributions × factor for the month they were paid in. Retained earnings balances the sheet. |
| Income statement | Each month's amount × that month's factor. Depreciation × its asset's factor. |
| Comparatives | Opening balance sheet restated into money at the start of the year, then × (index at year-end ÷ index at start of year). |
| Monetary gain or loss | Restated closing retained earnings − restated opening retained earnings − restated profit + restated dividends. |

**A small example.** A company starts the year with 100 in cash and 100 of share capital, and does nothing all year while prices rise 50%. Its restated share capital is 150, but the cash is still 100. The 50 gap is a **loss on the net monetary position**: the cash lost a third of its buying power. A company that owes money gains in the same way, because it repays in cheaper money.

### The month-by-month check

The tool also rebuilds the net monetary position month by month from the flows it can see (sales and costs, tax, dividends, inventory purchases, new assets and new capital in their origin month) and charges each month's change with the inflation from then to the year-end. On the sample data both methods give the same figure to the unit. If they differ on your data, the page explains the usual causes: a line with the wrong kind or origin date, historical figures that don't tie, or a movement the tool can't see such as a disposal.

## The sample data

The sample is a made-up trading company reporting in thousands of Sudanese pounds (SDG) for the year to December 2026. **The company, its figures and the price index are invented for illustration. The index is not real CPI data for any country.** It assumes monthly inflation of 6% in 2023, 5% in 2024, 4% in 2025 and 3% in 2026.

| | Historical | Restated |
| --- | ---: | ---: |
| Inflation this year | | 42.6% |
| Inflation over 3 years | | 310% |
| Profit before the monetary item | 44,900 | 4,097 |
| Gain on net monetary position | – | 11,529 |
| Profit for the year | 44,900 | 15,626 |

Most of the drop in profit comes from depreciation: the buildings were bought in March 2023, so their depreciation is restated by a factor of almost 7. The company owes more than it holds in cash and receivables, so it gains on its net monetary position.

## What is in the Excel file

| Sheet | What it shows |
| --- | --- |
| Summary | Settings, indexes, inflation rates, the key results and any points the tool raised |
| Price index | Every month with its factor to year-end money and its monthly inflation |
| Balance sheet | Historical and restated figures for both dates, with the factor formulas |
| Income statement | Monthly figures, the factor for each month and the restated totals |
| Monetary position | The retained earnings roll-forward and the month-by-month check |
| Notes | The method and what is left out |

## What this tool leaves out

This is a working and learning aid, not a full IAS 29 engine. It does not:

- calculate deferred tax on the restated amounts (IAS 12)
- test restated assets against their recoverable amount, so check for impairment yourself
- handle revaluation surpluses (enter revalued assets as current value only if revalued at the year-end)
- restate the statement of cash flows or the notes
- adjust index-linked loans and deposits (enter them at their contractually adjusted amount as monetary items)

Check the results against your own accounting policies and the full text of IAS 29. It is not audit or tax advice.

## Files

| File | What it is |
| --- | --- |
| `index.html`, `css/style.css` | The page |
| `js/ias29.js` | The restatement engine, with no page code, so it can be tested on its own |
| `js/app.js` | Loads files, runs the engine, draws the tables and charts |
| `js/export.js` | Builds the Excel download |
| `js/sample-data.js` | The sample data, so the page works offline |
| `samples/` | Sample workbook and blank template |
| `tests/test-ias29.js` | Checks for the engine (run `node tests/test-ias29.js`) |
| `tools/make_samples.py` | Rebuilds the sample files (`python3 tools/make_samples.py .`) |
| `vendor/exceljs.min.js` | [ExcelJS](https://github.com/exceljs/exceljs), MIT licence, for reading and writing Excel files |

Built with plain HTML and JavaScript. No frameworks, no build step, no server.
