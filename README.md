# Daily sales pipeline

Turns the Excel sales report that arrives by email every day into a cleaned dataset and a Power BI dashboard, without anyone copying and pasting.

**Everything in this repo is made up.** The company, places, people and figures come from a script with a fixed seed ([make_sample_reports.py](make_sample_reports.py)). No real business data is included.

![The Overview page of the dashboard, with made-up data](docs/overview.png)

## The problem

A drinks distributor gets one Excel report a day, with a row for every delivery route. Looking at one day is easy. Comparing days is not, because the reports are separate files, and they are messy:

- Figures are stored as text, so Excel's `SUM` skips them.
- Counter sales belong to a location, but are repeated on each of its routes. In the sample data, adding up that column gives 299,103 cases. The right answer is 74,223.
- "No visit" is written as 1 January 1900.
- The same person is typed in several ways: `STL - Cleo Pike`, `stl - Cleo Pike`, `STL-Cle0 Pike`.
- Some reports are sent twice, and some are corrected later.

## How it works

```mermaid
flowchart TD
    A[Mailbox] -->|"mailbox.py: Microsoft Graph"| B["daily_received/"]
    X[File added by hand] --> B
    B -->|"reports.py: rename by the date inside, skip exact copies"| C[(Master workbook)]
    C -->|copy| D[Dashboard data]
    D -->|"clean_data.py: 16 cleaning rules"| E[(Cleaned workbook)]
    E --> F[Power BI dashboard]
    H[(SQLite history)] -.->|what was handled before| B
```

1. **Email.** Finds messages with the right subject from the last 14 days, including replies and forwards, and saves their Excel attachments.
2. **Folder.** Renames each report by the date inside it, such as `04-06-2026.xlsx`. A file whose data is exactly the same as an earlier one is skipped.
3. **Master.** Adds the rows to one workbook, with the file name in the first column. Figures become real numbers.
4. **Cleaning.** Builds a separate cleaned workbook with four sheets: Routes, Locations, Rows to check and Change log.
5. **Dashboard.** Power BI reads only the cleaned workbook. A click on Refresh shows the new day.

## Try it

You need Python 3.10 or newer. No mailbox or password is needed for the demo.

```
pip install -r requirements.txt
python demo.py
```

The demo makes 16 reports covering 14 days, including one exact copy and one corrected report, and runs the folder step on them. It takes about a minute. Then open `analysis/Sales_Clean.xlsx`.

| Result | Rows |
|---|---|
| Master workbook, from 15 reports (the copy is skipped) | 5,160 |
| Cleaned route rows | 4,774 |
| Cleaned location rows | 1,176 |

Run the tests with:

```
python -m unittest discover tests
```

### Open the dashboard

1. Open `dashboard/SalesDashboard.pbip` in a recent version of Power BI Desktop (Windows).
2. Go to Transform data > Edit parameters, and set **Clean Workbook** to the full path of `dashboard/data/Sales_Clean.xlsx`.
3. Apply the change and click Refresh.

A cleaned workbook with the sample data is included, so this also works without running the demo.

## What the cleaning does

No sales figure is ever changed. Unusual rows are marked, not deleted, and every correction is counted in the Change log sheet.

| Found in the sample data | Number | What happens |
|---|---|---|
| Counter sales and attendance repeated on every route | 3,640 | Moved to their own sheet, once per location |
| Role typed in different styles | 3,255 | Set to one style |
| 1 January 1900 used for "no visit" | 3,110 | Changed to blank |
| Outlets shown as 0 on routes that did not start | 1,513 | Changed to blank, because the true number is unknown |
| Extra spaces in names | 1,505 | Removed |
| Under one minute per visit, so probably logged in bulk | 354 | Kept and marked |
| Rows replaced by a corrected report | 344 | The newest report wins |
| Manager missing | 240 | Changed to "Not assigned" |
| Digit 0 typed for the letter O | 91 | Corrected |
| Large sale from very few calls | 16 | Kept and marked |
| Cases without a sales call | 16 | Kept and marked |

The rest is in the `RULES` table of [clean_data.py](clean_data.py).

## The dashboard

The dashboard has 7 pages, each with filters for the period, day, unit and route type. The model has 79 DAX measures.

| Page | Question it answers |
|---|---|
| Overview | How much was sold, and through which channel? |
| Field execution | Did the routes start, and were the planned outlets visited? |
| Teams | Which team leaders and areas do well? |
| Sales drivers | What goes together with higher sales? |
| Time spent | How long are teams out, and is the time worth it? |
| Follow up | Which routes need a call today? |
| Trend | How do the days compare? |

| | |
|---|---|
| **Field execution**<br>![Field execution page](docs/field-execution.png) | **Teams**<br>![Teams page](docs/teams.png) |
| **Sales drivers**<br>![Sales drivers page](docs/sales-drivers.png) | **Time spent**<br>![Time spent page](docs/time-spent.png) |
| **Follow up**<br>![Follow up page](docs/follow-up.png) | **Trend**<br>![Trend page](docs/trend.png) |

It is saved as a Power BI project (PBIP), so the model and the pages are text files that can be compared in Git.

## Design decisions

- **The date inside the report counts**, not the day it arrived. A late email still lands on the right day.
- **Copies are found by their data**, not by file name. A copy saved again in Excel is still recognised, and one changed number makes it a new report.
- **The newest report wins** when a day is sent again. The master keeps both, and the cleaning picks one.
- **Raw and cleaned data are separate files.** The cleaning can be changed and run again at any time.
- **Files are saved under a temporary name first**, so a crash or an open Excel window never damages the master.
- **One step failing does not stop the next.** With no internet, the folder is still checked, and the email step is tried again up to 5 times.
- **A lock lets only one run at a time** change the master.
- **The run stops before Excel's limit** of 1,048,576 rows. Otherwise the file would be saved but no longer open in Excel.

## Files

| File | What it does |
|---|---|
| [main.py](main.py) | Runs the steps, with the lock, the log and the retries |
| [mailbox.py](mailbox.py) | Reads the mailbox through Microsoft Graph |
| [reports.py](reports.py) | Reads the reports, finds copies and adds rows to the master |
| [clean_data.py](clean_data.py) | Makes the cleaned workbook |
| [history.py](history.py) | Remembers what was handled, in SQLite |
| [config.py](config.py) | Paths and settings |
| [demo.py](demo.py), [make_sample_reports.py](make_sample_reports.py) | The demo and its made-up reports |
| [tests/](tests) | 10 tests of the whole flow, with a stand-in for the mailbox |
| [dashboard/](dashboard) | The Power BI project |
| [docs/](docs) | The pictures in this README |

## Use it with a mailbox

1. Register an app in Microsoft Entra with a certificate and permission to read mail (`Mail.Read`, application). Limit it to the one mailbox it needs.
2. Copy `.env.example` to `.env` and fill it in. `.env` and certificates are in `.gitignore`.
3. Schedule `python main.py`, for example every 15 minutes in the morning with Windows Task Scheduler. `python main.py --folder-only` checks only the folder.

## Limits

- The master is one Excel file and is loaded into memory for each new report. For years of data, a database would be the next step.
- Power BI Desktop needs a click on Refresh. Automatic refresh needs the Power BI service.
- The mailbox is checked on a schedule, not the moment an email arrives.
