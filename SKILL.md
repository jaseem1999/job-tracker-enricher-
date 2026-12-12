---
name: job-tracker-enricher
description: >-
  Enrich, audit, or add job postings in an Excel job tracker (.xlsx) from job apply links
  or existing rows. Checks open/closed status, extracts role details, researches company
  reviews (Glassdoor, Google Reviews, AmbitionBox), salary ranges, employee strength, and
  company background, updates the workbook, and highlights closed rows in red. Use when
  the user gives a job apply link and/or an Excel job tracker path to populate or update.
---

# Job Tracker Enricher

Automates extracting job details from apply links, verifying whether positions are open or closed, researching company intelligence (reviews, salary benchmarks, employee strength, HQ/culture), and updating the Excel workbook (`Job Tracker` and `Summary` sheets) while preserving formatting, hyperlinks, dropdowns, and formulas.

## Workbook Schema (`Job Tracker`)

Columns `A–S` are the core tracker columns (referenced by `Summary` formulas); `T–X` hold enriched status and company intelligence:

| Col | Header | Notes |
| :-- | :----- | :---- |
| `A` | `#` | Sequential row number (`1..N`) |
| `B` | `Fit for Adil` | Dropdown: `High`, `Medium`, `Stretch` |
| `C` | `Company` | Official company name |
| `D` | `Company Official Website` | Verified URL + clickable hyperlink |
| `E` | `Job Role` | Role title from posting |
| `F` | `City` | City / location |
| `G` | `Country` | Country (e.g., `India`, `UAE`) |
| `H` | `Experience Wanted` | Years required |
| `I` | `Key Skills Required` | Tech stack / requirements |
| `J` | `Work Mode / Type` | Full-time, Remote/Hybrid/WFO |
| `K` | `Why It Matches Your Resume` | Brief fit rationale (if resume/context is known) |
| `L` | `Apply Link` | Job URL + clickable hyperlink |
| `M` | `Apply Link Type` | Direct posting, Job board, or Search page |
| `N` | `Company About` | Concise company description |
| `O` | `Company Aim / Goal` | Mission / core business goal |
| `P` | `Applied? (Status)` | Dropdown: `Not applied`, `Applied`, `Interview scheduled`, `Rejected`, `Offer`, `Closed / expired` |
| `Q` | `Date Applied` | Date (`dd-mmm-yyyy`) |
| `R` | `Follow-up Date` | Date (`dd-mmm-yyyy`) |
| `S` | `Notes` | Custom user notes |
| `T` | `Position Status (<DD-MMM-YYYY>)` | `Open (...)`, `Closed (...)`, or `Verify in browser (...)` |
| `U` | `Company Reviews (Glassdoor / Google / AmbitionBox)` | Ratings & review summary |
| `V` | `Average Salary Range (Role / Market)` | Role/city-specific compensation range |
| `W` | `Employee Strength` | Headcount (local + global) |
| `X` | `More Company Details (HQ, Founded, Culture)` | HQ, founded year, pros/cons, hiring notes |

## Workflow

### 1. Copy & Inspect the Workbook
- If the Excel file is outside the workspace (e.g. `E:\Jobs\...`), copy it into the conversation scratch directory first (`BypassSandbox: true` only for the copy in/out; run XML inspection and editing inside the sandbox).
- Inspect existing sheets, rows, and hyperlinks with:
  ```powershell
  powershell -ExecutionPolicy Bypass -File "<skill_dir>/scripts/inspect_tracker.ps1" -ExcelPath "<scratch_xlsx>"
  ```

### 2. Fetch Apply Links & Verify Open/Closed Status
- Check all target apply URLs (new links from the user or existing rows in column `L`) using:
  ```powershell
  node "<skill_dir>/scripts/check_urls.js" "<urls_json>"
  ```
  *(Run with `BypassSandbox: true` if network access is required outside the sandbox.)*
- Classify each posting honestly:
  - **Open:** HTTP 200 with active job description / apply button / email.
  - **Closed / expired:** HTTP 404/410, redirect to a `past_job` archive or generic `/jobs` search page, or explicit text such as *"position has been filled"*, *"no longer accepting applications"*, or *"expired"*.
  - **Verify in browser:** If the site returns Cloudflare/Akamai/CAPTCHA (`403` or challenge page), **never attempt to bypass the anti-bot gate**—mark `Verify in browser` in column `T` and supplement with `search_web`.

### 3. Research Company & Role Details (`search_web`)
For every new or unverified company, run `search_web` to gather:
1. **Official Website** (verify live domain when missing or marked `Not verified`).
2. **Job Details** (if adding a new link whose page blocked scraping): Role title, City/Country, Experience wanted, Key skills, Work mode, and whether the role is still active for that city.
3. **Company Reviews:** Glassdoor, Google Reviews, and AmbitionBox/Indeed ratings (report only observed ratings; state when sample size is sparse).
4. **Average Salary Range:** Role- and location-specific pay (e.g., INR LPA in India or AED/month in UAE).
5. **Employee Strength:** Headcount (India/regional and global).
6. **More Details:** HQ, founding year, business focus, and common employee pros/cons.

### 4. Update & Style the Workbook
Build a JSON payload (see [update_tracker.ps1](./scripts/update_tracker.ps1)) with `rows` to update or append:
- For **new apply links**, assign the next `#` (col `A`) and populate `A–X`, setting `Applied? (Status)` (col `P`) to `Closed / expired` if closed, otherwise `Not applied`.
- For **closed positions**, set col `P` to `Closed / expired` and apply a **soft red background (`#FFC7CE`)** across the entire row (`A–X`) plus a conditional formatting rule (`$P2="Closed / expired"`) covering `A2:X<lastRow>`.
- If a role is closed/relocated for the listed city only (while open elsewhere), highlight cell `T<row>` in `#FFC7CE`.
- Update `Summary` (`sheet3.xml`) cached counts (`B17`, `B22`, etc.) and expand formula/validation ranges if new rows were appended.
- Run:
  ```powershell
  powershell -ExecutionPolicy Bypass -File "<skill_dir>/scripts/update_tracker.ps1" -ExcelPath "<scratch_xlsx>" -UpdatesJsonPath "<updates_json>" -OutPath "<updated_xlsx>"
  ```

### 5. Validate & Save Back
- Re-run `inspect_tracker.ps1` on `<updated_xlsx>` to verify all rows, columns `A–X`, hyperlinks, `Summary` counts, and red styles.
- Copy `<updated_xlsx>` back to the original Excel path (using `BypassSandbox: true` if outside the workspace) and confirm file timestamp and size.
