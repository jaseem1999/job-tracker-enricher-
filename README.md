# Job Tracker Enricher — Detailed Usage Guide

This folder contains the **Job Tracker Enricher** skill (`SKILL.md`) and its helper scripts (`scripts/`) for auditing, enriching, and appending job applications in an Excel job tracker (`.xlsx`).


---

## 1. Directory Structure

```text
E:\Jobs\job-tracker-enricher\
├── SKILL.md                    # Skill definition & agent instructions
├── read.md                     # This detailed usage guide
└── scripts\
    ├── inspect_tracker.ps1     # Reads workbook sheets, rows, and hyperlink relationships
    ├── check_urls.js           # Checks apply/job URLs for HTTP status, redirects, and keywords
    └── update_tracker.ps1      # Applies row updates/appends, hyperlinks, red styling, and Summary sync
```

---

## 2. Prerequisites

- **Windows PowerShell 5.1+** (uses .NET `System.IO.Compression` to edit `.xlsx` XML directly—no Excel COM automation required).
- **Node.js (v18+)** with built-in `fetch` for `scripts/check_urls.js`.
- **Target Workbook (`.xlsx`)** following the `Job Tracker` + `Summary` structure (for example, `E:\Jobs\Adil_Jaseem_Job_Search_Tracker-12-12-2026.xlsx`).
  - *Important:* Close the `.xlsx` file in Microsoft Excel before running updates so Windows does not lock the file.

---

## 3. How to Use via Antigravity (`/job-tracker-enricher`)

You Can invoke the skill directly in chat using the `/job-tracker-enricher` slash command.

### Common Prompt Examples

1. **Add and enrich a new job link into a tracker:**
   ```text
   /job-tracker-enricher https://www.linkedin.com/jobs/view/4487346252/ location E:\Jobs excel sheet sample job
   ```
2. **Audit an existing workbook (check open/closed status + enrich columns `T–X`):**
   ```text
   /job-tracker-enricher audit and enrich E:\Jobs\Adil_Jaseem_Job_Search_Tracker-12-12-2026.xlsx
   ```
3. **Verify specific rows or add multiple links:**
   ```text
   /job-tracker-enricher check rows 2 to 10 in E:\Jobs\Adil_Jaseem_Job_Search_Tracker-12-12-2026.xlsx and mark closed jobs in red
   ```

### What the Agent Does Automatically
1. Copies the target `.xlsx` into its conversation scratch folder (if outside the workspace, such as `E:\Jobs\`).
2. Inspects existing rows and hyperlinks via `inspect_tracker.ps1`.
3. Fetches and classifies job URLs via `check_urls.js` (and `search_web` when sites require JS or block bots).
4. Researches company website, Glassdoor/AmbitionBox/Google reviews, role salary range, employee headcount, HQ, founding year, and culture.
5. Builds an `updates.json` payload and runs `update_tracker.ps1`.
6. Re-validates the updated `.xlsx` with `inspect_tracker.ps1` and saves it back to your target path.

---

## 4. Workbook Schema (`Job Tracker` / `Java Developer Jobs` — `sheet2.xml`)

`update_tracker.ps1` auto-detects both **19-column (`A–S` + `T–X`)** and **21-column (`A–U` + `V–Z`)** layouts by inspecting Row 1 headers (`U1=Notes` / `R1=Applied? (Status)`):

- **19-col layout:** `A–S` store core tracking data, and `T–X` store live position status and company intelligence.
- **21-col layout:** Adds `K` (`Salary (as listed)` -> `listedSalary`) and `L` (`Posting Date Info` -> `postingDate`), shifts `Apply Link` to `N`, `Applied? (Status)` to `R`, `Notes` to `U`, and places the 5 enriched columns in `V–Z`.

| Col (19-col / 21-col) | Header | JSON Key (`update_tracker.ps1`) | Notes / Format |
| :-- | :----- | :------------------------------ | :------------- |
| `A` | `#` | `num` | Sequential row number (`1..N`); auto-assigned on `append` if omitted |
| `B` | `Fit for Adil` | `fit` | Dropdown: `High`, `Medium`, `Stretch` |
| `C` | `Company` | `company` | Official company name |
| `D` | `Company Official Website` | `website` | Verified URL + clickable Excel hyperlink (`https://...`) |
| `E` | `Job Role` | `role` | Role title from posting |
| `F` | `City` | `city` | City / location (counted by `Summary` city formulas) |
| `G` | `Country` | `country` | Country (e.g., `India`, `UAE`, `Remote`) |
| `H` / `I` | `Experience Wanted` | `experience` | Years required (`H` in 19-col; `I` in 21-col, where `H` is `Work Mode`) |
| `I` / `J` | `Key Skills Required` | `skills` | Tech stack / key requirements |
| `J` / `H` | `Work Mode / Type` | `workMode` | `Full-time`, `Remote`, `Hybrid`, `Work from office` |
| `K` / `M` | `Why It Matches Your Resume` | `matchReason` | Brief fit rationale against resume experience |
| `L` / `N` | `Apply Link` | `applyLink` | Job URL + clickable Excel hyperlink (`https://...`) |
| `M` / `O` | `Apply Link Type` | `applyLinkType` | Direct posting, ATS (AshbyHQ/Lever/etc.), Job board, or Search page |
| `N` / `P` | `Company About` | `about` | Concise description of the company |
| `O` / `Q` | `Company Aim / Goal` | `aim` | Core business mission / goal |
| `P` / `R` | `Applied? (Status)` | `appliedStatus` | Dropdown: `Not applied`, `Applied`, `Interview scheduled`, `Rejected`, `Offer`, `Closed / expired` |
| `Q` / `S` | `Date Applied` | `dateApplied` | `dd-mmm-yyyy` (blank `""` until applied) |
| `R` / `T` | `Follow-up Date` | `followUpDate` | `dd-mmm-yyyy` (blank `""` until set) |
| `S` / `U` | `Notes` | `notes` | Custom notes (e.g., alternate LinkedIn link, career-site verification, HR email) |
| `T` / `V` | `Position Status (<DD-MMM-YYYY>)` | `posStatus` | `Open (...)`, `Closed (...)`, `Likely closed / Verify (...)`, or `Verify in browser (...)` |
| `U` / `W` | `Company Reviews (Glassdoor / Google / AmbitionBox)` | `reviews` | Observed ratings and review summary |
| `V` / `X` | `Average Salary Range (Role / Market)` | `salary` | Role- and city-specific compensation range |
| `W` / `Y` | `Employee Strength` | `strength` | Regional/local + global headcount |
| `X` / `Z` | `More Company Details (HQ, Founded, Culture)` | `moreDetails` | HQ, founded year, pros/cons, hiring notes |

### `Summary` Sheet (`sheet3.xml`)
`update_tracker.ps1` automatically expands `COUNTIF` ranges in `Summary` (`$2:$G$<lastRow>`, `$2:$F$<lastRow>`, `$2:$B$<lastRow>`, `$2:$P$<lastRow>` or `$2:$R$<lastRow>`) and refreshes cached numeric `<v>` values dynamically by matching section headings (`Country`, `Fit for Adil`, `Application status`) and row labels (`India`, `UAE`, `Remote`, `High`, `Medium`, `Stretch`, `Not applied`..`Closed / expired`, `Total`), plus city counts (`E4:E7`).

---

## 5. Manual / CLI Script Reference

### Step 1: Inspect a Workbook (`inspect_tracker.ps1`)
Lists all sheets, cell values (`inlineStr` and numeric `<v>`), and hyperlink targets for each sheet:

```powershell
powershell -ExecutionPolicy Bypass -File "E:\Jobs\job-tracker-enricher\scripts\inspect_tracker.ps1" -ExcelPath "E:\Jobs\Adil_Jaseem_Job_Search_Tracker-12-12-2026.xlsx"
```

### Step 2: Check Apply URLs (`check_urls.js`)
Fetches each URL (12-second timeout, follows redirects), extracts up to `2000` characters (`snippet`) plus `tailSnippet` (`800` chars) and `textLength`, and inspects HTML for status indicators (`expired`, `no longer accepting`, `no longer available`, `not available anymore`, `taken down`, `currently, there are no open positions`, `no open positions available`, `job is closed`, `position has been filled`, `404`, `captcha`, `cloudflare`, `verify you are human`, `past_job`, etc.).

**Option A — Pass URLs directly as arguments:**
```powershell
node "E:\Jobs\job-tracker-enricher\scripts\check_urls.js" "https://www.sophos.com" "https://jobs.ashbyhq.com/sophos/6b42a0ac-2500-4559-a813-2bfa43eb2ea6"
```

**Option B — Pass a JSON file (`urls.json`):**
```json
[
  { "row": 2, "company": "KPMG", "url": "https://apna.co/job/..." },
  { "row": 3, "company": "SayOne", "url": "https://infopark.in/company-jobs/details/129/21523" }
]
```
```powershell
node "E:\Jobs\job-tracker-enricher\scripts\check_urls.js" "urls.json"
```

**Classification Rules:**
- **Open:** HTTP `200` with live job description / apply CTA, consistent with active company career listings or job-board indices.
- **Closed / expired:** HTTP `404`/`410`, redirect to a `past_job` archive or generic `/jobs` page, or text such as *"position has been filled"*, *"no longer accepting applications"*, *"not available anymore"*, or *"no longer available"* (check full page body if an ATS renders a long cookie banner first).
- **Likely closed / Verify:** Direct permalink still returns HTTP `200` without an expiry notice, **but** the company's own `/career` or `/careers` page states *"no open positions available"* and the role is absent from active job-board indices (LinkedIn, Naukri, Indeed, tech-park index). Use `"redStatusOnly": true` and document the evidence + HR contact in `Notes` and `Position Status`.
- **Verify in browser:** HTTP `403`, `202` JS robot check, Cloudflare/CAPTCHA challenge, or login-gated page where status cannot be confirmed via HTTP fetch.

### Step 3: Build `updates.json` & Update Workbook (`update_tracker.ps1`)

Create a UTF-8 JSON file (`updates.json`). You can update existing rows (`rows`), append new rows (`append`), or both:

```json
{
  "dateTag": "12-Dec-2026",
  "rows": [
    {
      "row": 2,
      "appliedStatus": "Closed / expired",
      "isClosed": true,
      "posStatus": "Closed on Apna (HTTP 410 expired)",
      "reviews": "Glassdoor/AmbitionBox: ~3.4-3.7/5",
      "salary": "Consultant (2-4 yrs, Bengaluru): INR 11-16 LPA",
      "strength": "26,000 - 31,000+ employees (India)",
      "moreDetails": "Big 4 advisory & tech consulting..."
    }
  ],
  "append": [
    {
      "fit": "High",
      "company": "Sophos",
      "website": "https://www.sophos.com",
      "role": "Software Engineer 1 (Java Developer)",
      "city": "Thrissur (India Remote)",
      "country": "India",
      "experience": "1-2 years",
      "skills": "Java, Spring Boot, Microservices, AWS, Terraform, Docker, Kubernetes, Jenkins",
      "workMode": "Full-time, Remote (India)",
      "matchReason": "1-2 yrs experience and Java/Spring Boot/microservices/CI-CD match your profile",
      "applyLink": "https://jobs.ashbyhq.com/sophos/6b42a0ac-2500-4559-a813-2bfa43eb2ea6",
      "applyLinkType": "Direct posting (Sophos AshbyHQ)",
      "about": "Global cybersecurity software and managed security services company.",
      "aim": "Deliver cyber resilience and threat detection/response solutions.",
      "appliedStatus": "Not applied",
      "notes": "LinkedIn posting: https://www.linkedin.com/jobs/view/4487346252/",
      "posStatus": "Open (Live on Sophos AshbyHQ & LinkedIn)",
      "reviews": "Glassdoor/Indeed: ~3.8-4.1/5 global; AmbitionBox: ~3.8/5",
      "salary": "SE 1 / Java Dev (1-3 yrs, India): INR 12-22 LPA CTC",
      "strength": "~3,600 - 4,400+ globally (~1,200 - 1,400+ in India)",
      "moreDetails": "Founded 1985; HQ: Abingdon, UK; India hubs: Ahmedabad & Bengaluru."
    }
  ]
}
```

#### Special Styling Flags in `updates.json`
- `"isClosed": true` (or `"appliedStatus": "Closed / expired"`): Applies soft red fill (`#FFC7CE`, preserving cell alignments) to all cells `A–X` (or `A–Z`) in that row and ensures conditional formatting rule `$P2="Closed / expired"` (or `$R2="Closed / expired"`) covers `A2:<lastCol><lastRow>`.
- `"redStatusOnly": true`: Applies soft red fill (`#FFC7CE`) only to the `Position Status` cell (`T<row>` or `V<row>`), useful when a role relocated/closed in the listed city or is `Likely closed / Verify` (career site shows no openings while permalink still loads).

Run `update_tracker.ps1`:
```powershell
powershell -ExecutionPolicy Bypass -File "E:\Jobs\job-tracker-enricher\scripts\update_tracker.ps1" -ExcelPath "E:\Jobs\Adil_Jaseem_Job_Search_Tracker-12-12-2026.xlsx" -UpdatesJsonPath "updates.json" -OutPath "E:\Jobs\Adil_Jaseem_Job_Search_Tracker-updated.xlsx"
```

### Step 4: Validate the Output
```powershell
powershell -ExecutionPolicy Bypass -File "E:\Jobs\job-tracker-enricher\scripts\inspect_tracker.ps1" -ExcelPath "E:\Jobs\Adil_Jaseem_Job_Search_Tracker-updated.xlsx"
```
Once verified, replace or rename the output file to your target tracker path.

---

## 6. Important Technical Notes & Edge Cases

1. **Template Requirement (`update_tracker.ps1`):**
   - `update_tracker.ps1` modifies `xl/worksheets/sheet2.xml` (`Job Tracker`), `xl/worksheets/sheet3.xml` (`Summary`), `xl/worksheets/_rels/sheet2.xml.rels`, and `xl/styles.xml` (expects base cell styles `4–8` and header style `3`).
   - If you start from a brand-new blank Excel file (containing only an empty `Sheet1`), initialize it from an existing tracker workbook first (or ask `/job-tracker-enricher` to populate it, which handles initialization automatically).
   - When stripping rows manually from a template XML, keep at least row `1` and a placeholder row `2` (plus non-empty `<hyperlinks>`/`<Relationships>` nodes) before running `update_tracker.ps1`, because PowerShell XML indexing (`row[0]`) expects a collection of rows.
2. **Hyperlinks:**
   - Only `website` (`D`) and `applyLink` (`L`) values starting with `http://` or `https://` are registered as clickable external hyperlink relationships in `sheet2.xml.rels`.
3. **Anti-Bot / Login-Gated Sites:**
   - Sites like LinkedIn search pages, Indeed, Foundit, The Muse, and ZipRecruiter often return sign-in prompts, JS-only shells, or `403`/anti-bot challenges to raw HTTP `fetch`. `check_urls.js` does not bypass protections; supplement those checks using public job endpoints, direct company ATS boards (e.g., AshbyHQ, Greenhouse, Lever, Workday), or web search.
