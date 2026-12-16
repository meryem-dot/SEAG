# Seasonality Tool

A browser-based version of my Excel seasonality tool. Upload a daily price history (Excel or CSV). The site builds the day-by-month seasonality grids, Z-scores, detrended accumulation and a chart of every year overlaid with the mean.

**Live site:** https://meryem-dot.github.io/SEAG/

![Seasonal chart](docs/screenshot.png)

*(Screenshot uses the synthetic sample data.)*

Everything runs in your browser. The file you upload is never sent to a server.

## What it shows

| Tab | Contents |
|---|---|
| **Seasonal chart** | Cumulative change since 1 January for every year, each year in its own colour. The black line is the mean of full years, the grey band is mean ± 1 std, and the red line is the current year. Click a year in the legend to hide it, or double-click to isolate it. |
| **Accumulation** | Yearly accumulation, Monthly accumulation (with Total row and row Average) and Average detrend scaled. |
| **Z-score** | Z-score scaled and Z-score scaled (from STD). |
| **Averages & count** | Average Z, Average STD, Average detrended change and the Count of observations per day × month. |
| **Data** | The calculated data table: Change, Average, STD, Z-score, Trend and Detrended change. |

**Export results to Excel** downloads every grid, the seasonal overlay table and the data table as one `.xlsx`.

## Input file

- `.xlsx`, `.xls` or `.csv`. Every sheet is read.
- Two layouts work:
  - **One series:** a date column with the price in the column right next to it, e.g. headers *Date* and *PX_LAST*.
  - **Several series side by side (Bloomberg layout):** `date | value | date | value | ...`, with the series name in the header row above each pair (e.g. `2s5s10S`, `SPX`). Pick the series from the **Series in this file** drop-down.
- Dates can be real Excel dates, `2026-10-27` or `27/10/2026`. Text dates are read day first.
- Rows can be in any order (oldest-first or newest-first). The tool sorts them newest first, like a Bloomberg `BDH` pull.

A Bloomberg export works directly. For example, run `=BDH(ticker,"PX_LAST",start,end)` in Excel, save the result as `.xlsx` or `.csv`, and upload it.

`sample-data.csv` contains **synthetic random-walk prices** so you can try the site. It is not market data.

## Settings

| Setting | Excel equivalent | Default |
|---|---|---|
| Weight | `T1` | 1 (or 100) |
| Years to exclude | `Q1` | none. Several years are allowed, e.g. `2020, 2022` |
| Detrend (trend on) | `P1` | on |
| Average / STD window | 22 rows in the Average / STD formulas | 22 business days |
| Trend window | 61 rows in the Trend formula | 61 |
| Start date | `R1` | all data in the file |

## Calculation (same as the spreadsheet)

For each row `i`, newest first, with weight `w`:

- **Change** = `(P[i] − P[i+1]) × w`
- **Average / STD** = mean and sample standard deviation of the last 22 changes (rows `i … i+21`)
- **Z-score** = `|Change − Average| / STD`
- **Trend** = `(P[i] − P[i+60]) × w / 61`, or 0 when detrending is off
- **Detrended change** = `Change − Trend`
- **Last row used** = the first row where the trend can't be computed (not enough history). The grids use rows up to and including that one, as in cell `S3`.

Grids are indexed by day of month (1–31) × month (1–12), and skip the excluded years:

- **Count** = number of observations
- **Average Z / Average STD / Average detrended** = averages of the Z-score, STD and Detrended change
- **Scaled** = `Average × Count / MAX(Count)`, where blanks become 0
- **Monthly accumulation** = running total of *Average detrend scaled* down each month. Total = day 31.
- **Yearly accumulation** = monthly accumulation, where each month starts at the previous month's total

Seasonal chart: for each year, cumulative Change from 1 January by day of year. A year enters the mean only if it starts by 7 January and is not excluded. This leaves out partial first years.

**Difference from the spreadsheet:** the spreadsheet leaves one cell of *Average detrended change* blank. That's the day/month of its "last row", whose detrended value is an error. The website averages the rows that do have a value instead.

The calculation was checked against the spreadsheet on ~4,000 rows of test data. Count, Average Z, Average STD, Average detrended change and the seasonal-chart lines and mean match to machine precision.

## Files

```
index.html       page layout
style.css        styling
app.js           file upload, settings, tables, chart, Excel export
seasonality.js   calculation engine (no dependencies; also runs in Node)
sample-data.csv  synthetic example data
```

Libraries are loaded from their official CDNs: [SheetJS](https://sheetjs.com) (reading and writing Excel) and [Plotly](https://plotly.com/javascript/) (chart).

## Run locally

Open `index.html` in a browser. To use the **sample data** button, serve the folder instead:

```bash
python3 -m http.server 8000
# then open http://localhost:8000
```

## Deploy on GitHub Pages

1. Push these files to the `main` branch.
2. On GitHub, go to **Settings → Pages**.
3. Under *Build and deployment*, set **Source: Deploy from a branch**, **Branch: `main`**, folder **`/ (root)`**, and save.
4. After a minute the site is live at `https://<your-github-username>.github.io/<repo-name>/`.

GitHub Pages is free for public repositories. Private repositories need a paid GitHub plan.
