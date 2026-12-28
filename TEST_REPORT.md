# Test and performance report

28 December 2026. Synthetic people only. Original = `main` at `76d5ccb`.

Environment: Linux, 2 CPU cores, 8 GB memory, Node 22, Chrome for Testing 159. The new build was served by Cloudflare's local Pages server (`wrangler pages dev`) with the real `_headers` file.

*Later on 28 December the two paste boxes became one box for both columns. The results below are from before that change, which has its own automated tests.*

## Results

| Check | Result |
| --- | --- |
| Original automated tests | 12 of 12 pass, unedited |
| New automated tests | 7 of 7 pass |
| Random old/new comparisons of parsing, matching, 80% rule, duplicates and file names | 20,000 of 20,000 identical |
| Scenarios run through both apps in Chrome, comparing messages, preview, file name and workbook | 22 of 22 pass |
| Largest workbook compared (100 files x 5,000 employees) | 1,016,827 cells, 0 differences |

Workbooks were compared cell by cell for value, formula, font, fill, border, alignment and merging, plus column widths, frozen panes and filter. For the 1 x 100, 10 x 1,000, 50 x 1,000, 10 x 5,000 and 100 x 5,000 reports the sheet, style and text XML is byte-for-byte the same.

Scenarios: single file; UTF-8 comma file; .xlsx and .csv nominations; both paste methods; mismatched paste; duplicate reports; two sessions in a day; exactly 80% (8 of 10); below 80% (7 of 10); 45-minute boundary; missing IDs; same name with different IDs; not a CSV; not a Teams file; no participants; corrupt nomination file; empty nominations; drag and drop; undated file; formula text; nobody meeting the minimum stay.

## Time in Chrome (seconds)

"Frozen" is the longest time the page didn't respond.

| Files x employees | Original extract (frozen) | New extract (frozen) | Original export | New export | Excel size |
| --- | --- | --- | --- | --- | --- |
| 1 x 100 | 0.26 (0.06) | 0.36 (0.07) | 0.19 | 0.13 | 0.01 MB |
| 10 x 1,000 | 1.9 (1.6) | 0.89 (0.05) | 0.65 | 0.29 | 0.11 MB |
| 50 x 1,000 | 7.3 (6.7) | 0.88 (0.04) | 1.2 | 0.62 | 0.41 MB |
| 100 x 1,000 | not run | 1.4 (0.06) | not run | 0.94 | 0.79 MB |
| 10 x 5,000 | 34.9 (34.3) | 1.4 (0.04) | 1.5 | 0.67 | 0.53 MB |
| 50 x 5,000 | not run | 2.4 (0.07) | not run | 2.2 | 2.0 MB |
| 100 x 5,000 | not run (341 in total in Node) | 3.9 (0.07) | not run | 4.4 | 4.0 MB |

Each figure is one run, so small differences mean nothing. Scripts loaded on opening fell from 1,123 KB to 97 KB (336 KB to 36 KB compressed). The rest loads in the background when files are added.

## Privacy checks

- All requests during the 22 scenarios were `GET`s for the app's own files. None carried data.
- `fetch`, `XMLHttpRequest` and image requests made on purpose from the page were all blocked by the security policy.
- No cookies, local or session storage, IndexedDB or cache entries. No console output.
- Reset ends the background worker that holds the names, IDs and emails.

## One intended change

Names, IDs or emails that begin like a formula (`=`, `+`, `-`, `@`) are exported with a leading apostrophe: `'=1+1`. Phone numbers such as `+91 98765 43210` are left alone. Everything else is unchanged.

## Not tested, and limits

- **Microsoft Edge, Windows 10/11 and a company laptop** were not available. Edge uses the same engine as Chrome, but try it there once.
- **Live Cloudflare hosting** was not tested, because nothing has been deployed.
- Files were not opened in desktop Excel. They match the original's output instead.
- 100 files x 5,000 employees used about 1.8 GB of memory in Node. Laptops with 4 GB may struggle at that size.
- `npm audit` still lists 3 findings from ExcelJS (`exceljs`, `unzipper`, `uuid`; 14 before). There is no fixed ExcelJS version. The affected parts are for servers and aren't in the browser bundle.
