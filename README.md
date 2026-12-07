# RPA-supported application screening (UiPath)

Exercise Ü2 "RPA Implementation with UiPath", based on the job application process
modelled in Ü1. A UiPath robot automates the screening of incoming job applications:

1. It **publishes the job posting** on a job board (browser form).
2. It **scrapes the list of applications** from the applicant tracking system (ATS).
3. For each application, it **reads the CV (PDF)**, **searches the application in the ATS**, checks
   the **knock-out criteria** from `Config.xlsx`, and detects **duplicates** (same person directly + via agency).
4. It **updates the status in the ATS**, **moves the CV** into `Shortlisted/`, `Rejected/` or `Duplicates/`,
   and **writes a notification draft** that HR checks before it is sent.
5. It **writes an Excel screening report**.

![To-be process fragment](model/to_be_screening_fragment.png)

Blue tasks are done by the robot. HR still releases the notifications, and the hiring
department still reviews the shortlist (no fully automated rejection).

All persons, the company "Muster GmbH" and the websites are **fictitious** and were made for this exercise.

## Repository structure

```
RPA_ScreenApplications/     UiPath Studio project (Main.xaml + 4 workflows, selectors in the Object Repository)
Data/
  Config.xlsx               settings + knock-out criteria (sheet "Settings")
  Templates/                notification templates (shortlist / rejection)
  Input/Applications/       CVs the robot processes (filled by reset_demo.sh, emptied by a run)
  Archive/Applications/     master copy of the CVs (used by reset_demo.sh)
mock-ats/                   mock job board (index.html) + ATS (ats.html), static HTML/JS
model/                      to-be BPMN fragment (.bpmn for bpmn.io, .png, .svg)
scripts/
  start_mock_ats.sh         serves mock-ats at http://localhost:8010
  reset_demo.sh             restores the input CVs and deletes Output/
  generate_test_data.py     regenerates CVs, Config.xlsx, templates, mock-ats/data.js
Output/                     created by the robot (not versioned)
```

## Requirements

- UiPath Studio (Community edition is enough). Built with UiPath Studio 27.0 on macOS as a cross-platform C# project, so it also opens on Windows
- Google Chrome with the **UiPath Browser Automation** extension
- Python 3 (only to serve the mock website: `python3 -m http.server`)
- On macOS: enable *Accessibility* and *Screen Recording* for UiPath Studio / Assistant
  (System Settings → Privacy & Security)

## How to run

1. **Clone** the repository and open a terminal in it.
2. **Start the mock website** (keep the terminal open):
   ```bash
   ./scripts/start_mock_ats.sh
   ```
   On Windows: `cd mock-ats` and then `python -m http.server 8010`.
3. **Open** <http://localhost:8010/index.html> (the job board) in Chrome and click **Reset demo data**.
   Keep **exactly one** tab of the demo open, and make sure it shows `index.html`.
   The robot attaches to an open tab with the URL `http://localhost:8010/index.html` and the title
   *Publish job posting (demo)*. If there is no such tab (for example because the tab still shows the ATS after
   the last run, or the URL is only `localhost:8010/`), it opens a new tab. The *UiPath Browser Automation*
   extension must be enabled in Chrome, otherwise the robot cannot see open tabs and always opens a new one.
4. **Copy the CVs into the input folder** (needed before the first run and before every further run):
   `./scripts/reset_demo.sh`
   (on Windows: copy `Data/Archive/Applications/*` to `Data/Input/Applications/` and delete `Output/`).
5. **Open** `RPA_ScreenApplications/project.json` in UiPath Studio.
6. Open `Main.xaml` (its tab must be the active one) and start the robot with **Run** (Ctrl+F5 / ⌘+F5; **not** Debug), or *Publish* it and start it from UiPath Assistant.

## Expected result

| ID | Name | Decision | Reason |
|---|---|---|---|
| APP-1001 | Anna Becker | Shortlisted | |
| APP-1002 | Lukas Hoffmann | Shortlisted | |
| APP-1003 | Mira Schulz | Rejected | Missing skills Python, SQL |
| APP-1004 | Tobias Wagner | Rejected | Degree below Bachelor |
| APP-1005 | Elif Yilmaz | Rejected | Less than 2 years of experience |
| APP-1006 | Jonas Richter | Rejected | Missing language German |
| APP-1007 | Sofia Marino | Rejected | Available only from 2027-06-01 (data from the ATS) |
| APP-1008 | Paul Neumann | Shortlisted | |
| APP-1009 | Paul Neumann | Duplicate | Same person, sent again by the agency |

The output is in `Output/` (sorted CVs, 8 notification drafts, `Reports/Screening_Report_*.xlsx`), and the
ATS page shows 0 new, 3 shortlisted, 5 rejected and 1 duplicate.

## Changing the test data or criteria

- Change the knock-out criteria in `Data/Config.xlsx`. The robot needs no code change.
- Change the applicants in `scripts/generate_test_data.py`, then run
  `pip install reportlab openpyxl && python3 scripts/generate_test_data.py`.

## Workflows

| File | What it does |
|---|---|
| `Main.xaml` | Calls the other workflows inside a Try Catch and writes the Excel report |
| `InitConfig.xaml` | Reads `Config.xlsx`, creates the output folders, creates the empty result table |
| `PublishPosting.xaml` | Browser: fills in and publishes the job posting, reads the posting ID, opens the ATS |
| `ScreenApplications.xaml` | Browser: extracts the applicant table, then for each application searches it in the ATS, decides, sets the status, moves the CV and writes the notification draft |
| `EvaluateApplication.xaml` | No UI: reads the CV PDF, extracts the fields with regular expressions, checks duplicates and knock-out criteria |
