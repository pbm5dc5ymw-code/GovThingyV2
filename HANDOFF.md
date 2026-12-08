# Handoff: U.S. executive agencies by year, from the *United States Government Manual*

This guide is for the person taking over this data-entry job. It covers what the project is, where it stands,
where everything is, the rules, how to do the next year, and what is still open. Read this first, then
`skills/gov-manual-agency-entry/references/coding-rules.md` (the codebook) before you touch the sheet.

Last updated December 2026, when 1935–1977 were finished.

---

## 1. What the project is

The professor wants a dataset of every **executive-branch agency** in every year, built from the annual
*United States Government Manual*. For each agency and each year the sheet records whether it is a cabinet
department, a child of a cabinet department, a child of another agency, a standalone ("other") agency, not
yet listed, or gone ("Dead"). The data will be used in a research paper, so **accuracy and a clear record of
why each cell says what it says** matter more than speed.

## 2. Where it stands

| | |
|---|---|
| Years done | 1935, 1936, 1937, 1939–1977 (there is no 1938 Manual) — 42 editions |
| The current file | `data/Spreadsheet 1935-1977.xlsx` (1,445 rows) |
| Next year to do | **1978** (the 1978–79 edition) |
| Who entered what | 1935–1943 were entered by hand. 1944–1977 were entered with Claude Code following the rules below, and every live row from 1951 on has a recorded page in an evidence file. |
| Last quality check | December 2026, see section 8 |

Ask the professor how far the dataset should go before planning your time. The scripts already know the
edition names through 1995.

## 3. What's in the repo

```
data/
  Spreadsheet 1935-1977.xlsx      <- THE CURRENT SHEET. Work from the newest "Spreadsheet 1935-YYYY.xlsx".
  Spreadsheet 1935-19xx.xlsx      <- older snapshots, one per year as it was added. Do not edit.
  Evidence 19xx.xlsx              <- for each live row: printed page, what kind of printing it is, checked on image (1951 on)
  Organizational units review 1944-1956.xlsx, 1943 Reading Errors.xlsx, 194x Comparison with Hand Data.xlsx
                                  <- records of past reviews and decisions
scripts/
  fill19xx.py                     <- one script per year: the exact changes made that year, each with a page number
  add_*, fix_*, remove_*, ...     <- one-off corrections to earlier years, each explaining why at the top
skills/
  gov-manual-agency-entry/        <- THE TOOLKIT (instructions + rules + scripts), see section 5
  gov-manual-agency-entry.skill   <- the same folder zipped, for installing in the Claude app
requirements.txt                  <- Python packages the scripts need
cache/                            <- extracted Manual text, created by the scripts (safe to delete)
```

The top of each `fill19xx.py` is the best summary of what changed in that year and why. Read the last three
(`fill1975.py`–`fill1977.py`) before you start 1978.

**Do not re-run old fill or fix scripts.** Each one reads the previous sheet and writes a new file; running
an old one would overwrite later work.

## 4. The rules in short

The full codebook is `skills/gov-manual-agency-entry/references/coding-rules.md`. It wins over this summary.

**The five columns per year:**

| Situation | cabinet_agency | child_agency | cabinet_parent_agency | other_parent_agency | other_agency |
|---|---|---|---|---|---|
| Cabinet department | Yes | No | None | None | No |
| Child of a cabinet department | No | Yes | *Department name* | None | No |
| Child of another agency | No | Yes | None | *Parent's exact row name* | No |
| Standalone ("other") agency | No | No | None | None | Yes |
| Not listed yet | No | No | None | None | No |
| Gone | Dead | Dead | Dead | Dead | Dead |

**What counts as an agency (all three needed, on that year's page):**
1. Its name is **set off by the printing**: a bold or centered heading, or a capitals run-in such as
   "BUREAU OF X.—This Bureau ...".
2. A **description** of the agency follows.
3. It is an **agency, not a position** ("Office of the Chief of Engineers" yes; "Chief of Engineers" no).

A name only in an officials list, an organization chart, a list of units, or an ordinary sentence does not count.

**Standing decisions from the professor and the previous enterer:**
- **Actual agencies only, no organizational units.** Offices, staffs and divisions inside a bureau or a
  department's administration are left out (the 2026-11-10 decision; see the review file in `data/`).
- **Every row, every year, is checked on the page image**, including rows carried over from last year.
  Record the page in the evidence file. A row with no qualifying printing that year goes Dead that year.
- **Renamed or merged agencies:** the old row goes Dead from the first year the new name is printed, and a
  **new row** is added at the bottom with the printed name.
- **New rows always go at the bottom.** Never reorder or delete rows.
- **Dead rows** get "Dead" in all five columns and the row is **hidden**, never deleted. If the agency comes
  back, unhide the row and code it again.
- **Parents:** decide from the organization chart (solid line = parent, dashed = not), then from text such as
  "under the direction and supervision of the Secretary of ...", then from the chapter it is printed in.
  **Check every live row's parent every year** — transfers happen silently.
- **The Guide** ("Guide to Boards, Committees, and Commissions" at the back, from 1957): rows already in the
  sheet stay live while they are listed there; **no new rows are added from the Guide**.
- **Left out entirely:** international bodies, quasi-official agencies (National Academy of Sciences, Red
  Cross, etc.), District of Columbia government. Legislative and judicial rows are listed but left blank and hidden.
- **Use the most recent edition dated in the year.** From 1950 on there is one edition per year.
- **Do not change the hand-entered 1935–1943 cells** without the professor's agreement. Report suspected
  errors instead (some are listed in section 9).

## 5. The toolkit

Everything needed to turn one Manual PDF into one year of the sheet is in `skills/gov-manual-agency-entry/`:

| File | What it's for |
|---|---|
| `SKILL.md` | The step-by-step procedure for one year. **Follow it.** |
| `references/coding-rules.md` | The codebook |
| `references/lessons.md` | Mistakes made in past years and how each was caught — read once; most are traps that will recur |
| `scripts/manual_kit.py`, `manual_text.py` | Extract the Manual's text, map printed pages to PDF pages, find headings and lists |
| `scripts/render_pages.py`, `format_crops.py` | Turn pages into images so you can see the printing and the charts |
| `scripts/evidence.py` | For every row, how its name is printed that year (heading, run-in, sentence only, none) |
| `scripts/fill_year_template.py` | Copy to `scripts/fill<YEAR>.py`; carries last year forward and applies your changes |
| `scripts/check_sheet.py`, `parent_check.py` | One-year checks: parents are live and match the chapter they're printed in |
| `scripts/audit_sheet.py` | Whole-sheet check, all years (run before handing the sheet over) |
| `scripts/spot_check_sample.py` | Random rows per year into a checklist spreadsheet for a hand check (error rate) |

This is not a one-click converter. The scripts find things and catch mistakes; **deciding** what is an
agency and who its parent is still means looking at the printed page.

## 6. Setting up

1. Install Python 3 and [GitHub Desktop](https://desktop.github.com/). Clone this repository.
2. In a terminal, in the repo folder:
   ```bash
   python3 -m venv venv && ./venv/bin/pip install -r requirements.txt
   ```
3. Download the Manual PDFs from govinfo.gov (collection: *United States Government Manual*). From 1950 on, the
   edition for year Y is the one dated `Y-01-01` (e.g. 1978 → the 1978–79 Manual). Save each as
   `~/Downloads/GPO-GOVMAN-<date>.pdf` (e.g. `GPO-GOVMAN-1978-01-01.pdf`) — the scripts look for exactly that
   name. You also need the previous year's PDF to compare against. Check the file opens and isn't truncated.
4. Optional but recommended: **Claude Code** (desktop app or terminal). Open this repo in it and the toolkit
   loads by itself. To use it in the regular Claude app instead, upload `skills/gov-manual-agency-entry.skill`
   under Settings → Capabilities → Skills.

## 7. Doing one year (e.g. 1978)

**With Claude Code:** open the repo and say "do 1978". It follows `SKILL.md`. Your job is to check its work:
look at the page images for every new, ended or moved agency, answer its questions, and read its year
summary critically. It has made real mistakes before (see `lessons.md`), mostly by carrying rows forward
without checking and by missing agencies that only appear on a chart. Make it show you pages, not just text.

**By hand, or to check Claude's work, the steps are:**
1. Map the edition: table of contents, the page offset (printed page vs. PDF page), where the charts and the
   Guide are. Note which pages the scan is missing.
2. Department by department, and through the independent agencies, read the page images: every bold heading
   and capitals run-in with a description, and every organization chart.
3. Compare with last year's live rows: what is new, what is gone, what was renamed, what moved parent.
   Rebuild each department from **this** year's pages; use last year only to spot differences.
4. Run `evidence.py` so every row has its printing type and page; look at every weak one on the image.
5. Copy `fill_year_template.py` to `scripts/fill1978.py`, write each change with its page number in a comment,
   and run it. It writes `data/Spreadsheet 1935-1978.xlsx`. Save the evidence as `data/Evidence 1978.xlsx`
   (columns: Row, Agency, Coding, Printed page, Checked on page image).
6. Check: `check_sheet.py`, `parent_check.py`, then 25 random rows with
   `spot_check_sample.py --years 1978-1978` checked on the pages, then `audit_sheet.py`.
7. Write the year's summary at the top of `fill1978.py` and a short entry in `references/lessons.md`.
8. Commit in GitHub Desktop and click **Push origin**.

Things that went wrong in past years and will again (details in `lessons.md`):
- An agency that appears only on an organization chart, or only in the independent-agencies section, gets
  missed. Compare **every chart box** and **every independent-agency heading** with the sheet.
- Headings sometimes drop "Bureau of" / "Office of" or are a subject ("Labor Statistics"). Read the section.
- The text layer of some scans is garbled (soft hyphens, broken lines). Search loosely, confirm on the image.
- Two rows can have the same name (in different departments). Make sure each points at the right one.
- When an agency drops out of a chapter, look in the Guide before ending it.

## 8. Quality check, December 2026

All 42 years were checked before handover:

- **Row sample:** 25 random live rows per year (1,050 total, `spot_check_sample.py` with seed 20261206), each
  checked against the printed page. **1 error** (about 0.1%): row 45 Federal Crop Insurance Corporation is
  coded as existing in 1935–36, but it was created in 1938 — should be "not listed yet". 1937–1977: 0 errors.
- **Page scan:** 5 random pages per year (210 pages), every agency heading compared with the sheet.
  **3 missed agencies** found (section 9).
- **Whole-sheet audit** (`audit_sheet.py`): the problems it lists are almost all in the hand-entered
  1935–1943 years (section 9).

None of these have been fixed yet — they are waiting for the professor's decision.

## 9. Open questions and known problems (ask the professor)

**Missed agencies**
1. **Bureau of Old-Age and Survivors Insurance** (row 644): has its own heading and description 1939–1943
   (e.g. 1940 PDF p. 359) but is only live from 1944. Its sister Social Security bureaus are live from 1940.
2. **Bureau of Agricultural Chemistry and Engineering:** own heading 1939–1942 (e.g. 1941 PDF p. 317); no row
   at all. Its renamed successor (row 1205) starts in 1944, but the new name is printed already in 1943 (PDF p. 340).
3. **National Housing Council** (row 880): heading and description in 1948 (PDF p. 424); row starts in 1949.

**Hand-entered years (1935–1943), found by `audit_sheet.py`**
4. Codings that fit no pattern: rows 4 (1939), 17 (1939), 310 (1937), 320 (1935–36), 372 (1936),
   387 Post Office (1935–37, coded both cabinet and "other"), 477 (1935), 479 (1937, 1939).
5. Coded as a child with no parent named: rows 297, 303, 309, 311 (1935–36).
6. Parent names that match no row: row 85 INS 1935–39 ("Department of Interior"; INS was in Labor until
   1940 — check), row 474 ("Department of Treasury", missing "the"), row 332 1939 ("Federal Works System",
   probably "Federal Works Agency").
7. FCIC (row 45) 1935–36, from section 8.

**Convention questions**
8. Rows 307 Federal Advisory Council and 333 Federal Reserve Banks are coded as both a child and "other"
   in every year 1935–1977. Which is meant?
9. Row 335 Federal Savings and Loan Associations: printed with a heading and description from 1941 to 1977
   but never live. Add it or not?
10. Rows that go live → Dead → live again (`audit_sheet.py` lists 39). Most are intended (agencies that drop
   out of the Manual for a year, the Guide rule) but they were not all re-checked one by one.
11. Consistency the professor may want settled before the paper:
    - Continental Army Command (rows 1224/1225) is live 1955–72, though other Army commands were removed.
    - Bureaus inside independent commissions (Civil Service Commission, FCC) never get rows.
    - Gallaudet has a row; the American Printing House for the Blind (own heading 1972) does not.
    - National Academy of Sciences is live 1935–40 (hand-entered) but left out after that as quasi-official.
12. Borderline rows kept live although that year prints them only as a run-in inside another section
    (e.g. National Library of Medicine 1970 and 1974; several State Department bureaus 1972–77).

## 10. Practical notes

- **Git:** the repo is on GitHub. Commit after each year with a clear message, then click **Push origin** in
  GitHub Desktop. Never force-push.
- Keep the evidence and the page numbers. If someone asks "why is this agency a child of X in 1962", the
  answer should be findable in `fill1962.py` or `Evidence 1962.xlsx` in a minute.
- When a rule doesn't cover a case, don't guess: write it down with the page number and ask the professor.
  Add the answer to `coding-rules.md` so the next person has it.
