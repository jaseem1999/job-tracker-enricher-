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

## Workbook Schema (`Job Tracker` / `Java Developer Jobs`)

Always inspect Row 1 headers and `Summary` (`sheet3.xml`) first before writing updates. Workbooks commonly follow one of two layouts:
- **19-col layout (`A–S` + `T–X`):** `L` = `Apply Link`, `P` = `Applied? (Status)`, `S` = `Notes`, enriched columns in `T–X`.
- **21-col layout (`A–U` + `V–Z`):** Includes `K` (`Salary (as listed)`) and `L` (`Posting Date Info`), shifting `N` = `Apply Link`, `R` = `Applied? (Status)`, `U` = `Notes`, and placing the 5 enriched columns in `V–Z`.

Never overwrite existing `Follow-up Date` or `Notes` columns—append the 5 enriched columns immediately after the last core column (`T–X` or `V–Z`):

| Col (19-col / 21-col) | Header | Notes |
| :-- | :----- | :---- |
| `A` | `#` | Sequential row number (`1..N`) |
| `B` | `Fit for Adil` | Dropdown: `High`, `Medium`, `Stretch` |
| `C` | `Company` | Official company name |
| `D` | `Company Official Website` | Verified URL + clickable hyperlink |
| `E` | `Job Role` | Role title from posting |
| `F` | `City` | City / location |
| `G` | `Country` | Country (e.g., `India`, `UAE`, `Remote`) |
| `H` / `I` | `Experience Wanted` | Years required (`H` in 19-col; `I` in 21-col, where `H` is `Work Mode`) |
| `I` / `J` | `Key Skills Required` | Tech stack / requirements |
| `J` / `H` | `Work Mode / Type` | Full-time, Remote/Hybrid/WFO |
| `K` / `M` | `Why It Matches Your Resume` | Brief fit rationale (if resume/context is known) |
| `L` / `N` | `Apply Link` | Job URL + clickable hyperlink |
| `M` / `O` | `Apply Link Type` | Direct posting, Job board, or Search page |
| `N` / `P` | `Company About` | Concise company description |
| `O` / `Q` | `Company Aim / Goal` | Mission / core business goal |
| `P` / `R` | `Applied? (Status)` | Dropdown: `Not applied`, `Applied`, `Interview scheduled`, `Rejected`, `Offer`, `Closed / expired` |
| `Q` / `S` | `Date Applied` | Date (`dd-mmm-yyyy`) |
| `R` / `T` | `Follow-up Date` | Date (`dd-mmm-yyyy`) |
| `S` / `U` | `Notes` | Custom user notes & verification details |
| `T` / `V` | `Position Status (<DD-MMM-YYYY>)` | `Open (...)`, `Closed (...)`, `Likely closed / Verify (...)`, or `Verify in browser (...)` |
| `U` / `W` | `Company Reviews (Glassdoor / Google / AmbitionBox)` | Ratings & review summary |
| `V` / `X` | `Average Salary Range (Role / Market)` | Role/city-specific compensation range |
| `W` / `Y` | `Employee Strength` | Headcount (local + global) |
| `X` / `Z` | `More Company Details (HQ, Founded, Culture)` | HQ, founded year, pros/cons, hiring notes |

## Workflow

### 1. Copy & Inspect the Workbook
- If the Excel file is outside the workspace (e.g. `E:\Jobs\...`), copy it into the conversation scratch directory first (`BypassSandbox: true` only for the copy in/out; run XML inspection and editing inside the sandbox).
- Inspect existing sheets, rows, and hyperlinks with:
  ```powershell
  powershell -ExecutionPolicy Bypass -File "<skill_dir>/scripts/inspect_tracker.ps1" -ExcelPath "<scratch_xlsx>"
  ```

### 2. Fetch Apply Links & Verify Open/Closed Status
- Check all target apply URLs (new links from the user or existing rows in the `Apply Link` column) using:
  ```powershell
  node "<skill_dir>/scripts/check_urls.js" "<urls_json>"
  ```
  *(Run with `BypassSandbox: true` if network access is required outside the sandbox.)*
- **Do not rely on `HTTP 200` or the top snippet alone:**
  - Large enterprise ATS pages (e.g., SAP SuccessFactors / Workday / Keka) often render long cookie/consent banners before phrases like *"The Job is no longer available"* or *"The Job posting is not available anymore"*. Inspect full body text whenever a `200` page looks like a cookie wall or lacks a clear apply form.
  - Third-party/tech-park permalinks (e.g., Infopark detail URLs) may still return `HTTP 200` even after the role has been removed from active listings. Whenever a `200` listing has no recent posting date or is a park/aggregator permalink, **cross-check the company's own career site** (`/career`, `/careers`, `/jobs`), **the portal's active job index**, and **other job market sources** (LinkedIn, Naukri, Indeed via `search_web`).
- Classify each posting honestly:
  - **Open:** HTTP 200 with active job description / apply form / email, and consistent with active company/board listings (or recently dated).
  - **Closed / expired:** HTTP 404/410, redirect to a `past_job` archive or generic `/jobs` search page, or explicit text such as *"position has been filled"*, *"no longer accepting applications"*, *"not available anymore"*, *"no longer available"*, or *"expired"*.
  - **Likely closed / Verify:** Direct permalink still returns HTTP 200 without an expiry banner, **but** the company's own career page states *"no open positions available"* and the role is absent from active job-board indices (LinkedIn/Naukri/Indeed/park index). Highlight the `Position Status` cell in `#FFC7CE` (`redStatusOnly: true`) and log the verified evidence (site status, index check, HR email/phone) in `Notes` and `Position Status`.
  - **Verify in browser:** If the site returns Cloudflare/Akamai/CAPTCHA (`403` or challenge page, or `202` JS robot check), **never attempt to bypass the anti-bot gate**—mark `Verify in browser` in `Position Status` and supplement with `search_web`.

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
- For **new apply links**, assign the next `#` (col `A`) and populate all core + enriched columns, setting `Applied? (Status)` to `Closed / expired` if closed, otherwise `Not applied`.
- For **closed positions**, set `Applied? (Status)` (`P` or `R`) to `Closed / expired` and apply a **soft red background (`#FFC7CE`)** across the entire row (`A–X` or `A–Z`) plus a conditional formatting rule (`$P2="Closed / expired"` or `$R2="Closed / expired"`) covering `A2:<lastCol><lastRow>`.
- If a role is closed/relocated for the listed city only—or is **Likely closed / Verify** (career site shows no openings / absent from active index while permalink still loads)—highlight only the `Position Status` cell (`T<row>` or `V<row>`) in `#FFC7CE` (`redStatusOnly: true`) and record the career-site/job-board verification details in `Notes`.
- Update `Summary` (`sheet3.xml`) cached counts matching `sheet3.xml`'s row labels (`Country`, `Fit`, `Application status`) and expand formula/validation ranges if new rows were appended.
- Run:
  ```powershell
  powershell -ExecutionPolicy Bypass -File "<skill_dir>/scripts/update_tracker.ps1" -ExcelPath "<scratch_xlsx>" -UpdatesJsonPath "<updates_json>" -OutPath "<updated_xlsx>"
  ```

### 5. Validate & Save Back
- Re-run `inspect_tracker.ps1` on `<updated_xlsx>` to verify all rows, headers (`A1..X1` or `A1..Z1`), hyperlinks, `Summary` counts, and red styles (preserving centered/wrapped/date alignments).
- Copy `<updated_xlsx>` back to the original Excel path (using `BypassSandbox: true` if outside the workspace) and confirm file timestamp and size.
- If the destination `.xlsx` is locked because the user has it open in Excel (`being used by another process`), keep the validated file in scratch, inform the user to close Excel, and copy it back once closed.
