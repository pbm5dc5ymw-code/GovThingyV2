# Lessons from 1939-1943 (why entries went wrong)

Every miss found when machine entry was compared with hand entry traced to process, not to reading
ability. Keep these in mind; each has a fix built into the SKILL.md workflow.

| What went wrong | Example | Root cause | Fix |
|---|---|---|---|
| Rules taken from one example | "Dead stays Dead", "EOP is never a parent" | Treated the sample sheet as the full spec; didn't read the Instructions/FAQs tabs | Read every tab first; restate rules; ask before generalizing from one example |
| Wrong edition | March 1942 used instead of Sept 1942 (~50 rows) | Used whatever PDF was downloaded | Check govinfo for every edition of the year; use the latest |
| Summaries skipped | 1939: Federal Prison Industries, Foreign Service Buildings Commission placed wrong | Never read the reorganization tables / Appendix A | Read reorg tables, Appendix A, charts before departments |
| Text instead of layout | Post Office divisions, Cost Ascertainment under wrong parent | Extracted text merges two-column lists and drops indentation | Decide structure from rendered page images |
| Carry-forward | 1943: Navy JAG, State Personnel Supervision, FHLB Board kept alive | Defaulted to last year's coding | Rebuild each department from its own list every year; run the per-department check |
| Official treated as unit | "Director of Personnel", "Adviser on International Economic Affairs" | Name looked like an office | Only list entries, chart boxes, section headings count |
| Transfer target used as parent | FNMA, Disaster Loan put under Commerce in 1942 | Read appendix transfer literally | Transfer moves the top agency; subsidiaries keep their parent |
| Copying a reference sheet against the page | Social Security bureaus and FHLB units switched to match feedback, then wrong | Trusted the hand sheet over the layout | Layout wins; record disagreements instead of copying |
| Exact-name search | Misspelled row names ("Chemsity", "Adminstration") looked missing | Literal string matching | Fuzzy/partial matching; confirm absence on the page image |
| Chart-era parent kept in chartless years | 1943: OPA and Office of Censorship left under the EOP after charts stopped | A 1942 chart footnote ("treated as within the EOP") was carried forward; the Dec 1943/1944 EOP list on p. 53 omits them | Re-read the EOP (p. 53) and OEM (p. 61) membership lists every year; an agency off both lists is standalone |
| Units missing from the sheet entirely | Office of the Solicitor General, OASI bureau, National Capital Housing Authority, WFA offices | Checked only existing rows against the manual, never the manual's list against the rows | Walk each unit list item by item and confirm a row exists (search dead rows too — reuse them if the unit reappears) |
| Inclusion test applied unevenly | 1944: killed State boards mentioned in passing but kept Federal Prison Industries, Defense Homes Corp. (also one sentence) | Rows carried from last year were never re-tested | Evidence table for every row each year (evidence.py) |
| Parent by history instead of heading level | 1944: National Archives Council under National Archives though it has its own top-level heading | Followed earlier coding / chairmanship | Heading level first; only "within"/"under the administration of" makes it a child |
| Blank rows never checked | Cooperative Research and Service Division (FCA subheading) left blank | Checked only live rows | Run the evidence check on blank and dead rows too |
| Duplicate rows both live | Office vs Bureau of the First Assistant Postmaster General | No rule | Keep the row matching the manual's wording; other Dead |
| Job titles and chart boxes taken as units | 1950: HHFA Divisions of College Housing, Housing Research, Slum Clearance; Interior admin divisions; Veterans' Employment Service; DoD Staff Council | Treated an officials line or chart box as printed evidence | A unit needs a heading, list entry, or a description of the unit itself (evidence.py now ignores chart pages and treats OFFICIAL as weak) |
| Names in plain body text taken as units | 1950: State economic "Staffs", Division of International Administration, Army "CHIEF OF ..." run-ins | Text search found the name; layout never checked | Contact-sheet review of every new/changed row (format_crops.py); unit must be typographically set off |
| Rewrote a pushed commit | Amended a commit the user had already pushed | Didn't check the remote | `git fetch`; if behind or diverged, add a new commit instead of amending |

## Format-priority review of 1949-50
- The same units can change format between editions: State and Post Office divisions are run-ins in 1949
  but plain sentences or lists in 1950. Judge each edition from its own pages; do not carry a verdict over.
- The OCR text layer has no bold and often truncates headings, so "no match" is not "no heading". Before
  removing a row, check the current name: rows keep old names after renames (row "Office of Field Operations"
  is printed "Office of Field Service"). Three removals were caught this way on re-check.
- Keep additions at the depth used in earlier years; sub-bureau run-ins (Internal Revenue units, Public Debt
  divisions, VA offices) qualify by format but would make 1949-50 inconsistent with 1935-48. Ask first.

## Format-priority review of 1944-48
- Hand-entered cells can carry trailing spaces ("Yes "). Strip before testing a code, or live agencies look
  unlisted (NLRB and the Smithsonian looked unlisted until this was caught).
- Agency names repeat across departments ("Bureau of Accounts", "Office of the Secretary"). Match a heading only
  inside the unit's own department pages, using the running page headers for the range, and treat a parent as
  gone only if no row of that name is live that year.
- Review both directions: live rows with no set-off text, and dead or unlisted rows that are set off in print.

## Where hand-entered data tends to slip (useful when comparing)
- Agencies that ended in earlier years left alive (renamed or abolished 1-2 years before).
- Existing agencies marked Dead (often units inside another agency's section).
- Whole departments' sub-units left blank or coded "not listed" (War Department in 1943).
- Mixing two editions of the same year.
Treat hand differences as hypotheses to check on the page, not as errors to copy or ignore.

## Agency, not position (2026-11-03)
Earlier passes accepted a set-off title with a description ("THE INSPECTOR GENERAL.—The Inspector General ...").
The user's rule is that the set-off name itself must name an agency (Office, Bureau, Corps, Department, Division,
Board, Staff ...). Scan every edition for run-ins and bold headings that are titles (Chief of, Director of, The X
General, Adviser, Secretary) and check which rows rest on them. Also re-check "Office of the Secretary" rows:
in 1948-49 several were only in unit lists or officials lists.

## 1951 (2026-11-03)
The 1951-52 edition is two columns like 1950, but Interior and Commerce now head the Secretary's staff with bold job
titles, so staff divisions that were rows in 1950 drop out. Compare every live row to the new edition's headings,
then sweep each chapter's headings for units with no row: this found units printed in 1950 that never got rows
(Air Force major commands, Post Office staff offices, Postal Savings System, Weapons Systems Evaluation Group).
Scratchpad tools used: inv2.py (two-column heading/run-in inventory), cmp51.py, dept.py (per-chapter comparison).

## 1952 (2026-11-03)
The 1952-53 scan skips printed pp. 386-387 and its offset changes (+12 for pp. 57-385, +10 after): map pages before
rendering. Commerce now describes its staff offices in plain paragraphs under bold Assistant Secretary sections, so
they end. Look at every chapter's page images for bold "Office of ..." headings, not only the rows the matcher flags:
the 1951 Navy Offices of Naval Material and Naval Research were missed that way and filled in 1952.

## 1953 (2026-11-03)
The 1953-54 scan has a constant offset (+9). New executive department (HEW): give it a new row and end the Federal
Security Agency row, because Reorganization Plan 1 of 1953 abolished the FSA rather than renaming it. Every year,
also sweep the dead and unlisted rows against standalone heading lines in the new text (a line that is exactly
the row's name, followed by CREATION/PURPOSE or "The ... is"). That sweep and the HHFA/GSA page images showed three
rows wrongly coded Dead since 1950-51: Federal Home Loan Bank System, Federal National Mortgage Association, and
National Archives Trust Fund Board. Their bold headings had been cut short in OCR ("Federal National M"), and the
earlier passes read the cut-short text as "sentences only". Confirm on the image before calling a unit unprinted.

## 1954 (2026-11-10)
The 1954-55 scan has a constant offset (+8). The scratchpad (venv and helper scripts) can be wiped between
sessions; rebuild with pymupdf, openpyxl and pillow. The pymupdf text of this edition splits lines differently,
so exact-line heading matches miss many real headings: search the flattened page text for "Name The ..." or
"Name CREATION" and confirm on the page image. For a renamed bureau whose children already name it as parent
(e.g. the State consular bureau), keep the row name so the children's parent cells stay valid.

## 1955 (2026-11-10)
The 1955-56 edition (revised June 1, 1955) has a constant offset (+8). A unit can drop to a plain list one year
and come back as a run-in the next (Commerce staff offices 1952-54 vs 1955; State's Foreign Service Institute and
Inspection Corps): reuse the dead row rather than adding a duplicate. Search dead rows by name before adding.

## 1956 (2026-11-10)
The 1956-57 scan repeats printed pp. 178-179 (PDF 186-189), so the offset is +8 through p. 179 and +10 after: check
for repeated or missing pages whenever the offset changes. Staffs can lose their own run-in and be described only
under an Assistant Secretary or "DIRECTOR, ..." heading (State Policy Planning Staff, Executive Secretariat): that
ends the row under the agency-not-position rule.

## 1957 (2026-11-17)
The 1957-58 scan skips printed pp. 109-110 and repeats pp. 512-513: offset +10 through p. 108, +8 for pp. 111-513,
+10 from p. 514. Rows that leave the agency chapters may be in the new Guide (pp. 521-529); search it before calling
a row unprinted. Navy bureaus are margin side-headings that the heading inventory misses; confirm in the text.

## 1958 (2026-11-17)
The 1958-59 scan has a constant offset (+11) through the Guide. A new agency can appear only in the Guide in its
first year (Commission on Civil Rights, 1958): under the Guide rule it is not added; flag it to the user.

## Verification of 1957-1958 (2026-11-17)
Name-matching against the text is not verification: in 1957-58 it "matched" rows to officials lists, address tables,
unit lists and members lists. What worked: group every live row by its candidate evidence page, render 8 pages per
image at 50 dpi (bold headings and run-ins are readable at that size), check each row on its page, then search and
render the specific pages for rows whose candidate page was only a list. OCR often cuts bold headings short ("Bureau
of R", "Civil Aeronautic"), so a missing text match is not proof a heading is missing either.

## Verification of 1951-1956 (2026-11-17)
Every live row 1951-1956 was checked on page images (data/Evidence 1951-1956.xlsx). Only five row-years failed
(scripts/verify_rows_1951_1956.py). Lesson: some rows keep an old name for a renamed unit — row 311 "Federal
Committee on Apprenticeship" is the Bureau of Apprenticeship (and Training). Before ending a row as "not printed",
read the fill script that last coded it to see which printed unit the row stands for.

## 1959 (2026-11-24)
The scratchpad is wiped between sessions; the working kit now lives in the repo:
scripts/manual_kit.py (text, heads, diff, find, grid, rows) and references/row_aliases.json (printed names of
renamed rows). Workflow per year: `text` -> `heads` for this and last year -> `diff` -> read the changes -> write
fillYEAR.py -> `rows` on the new sheet -> check every grid image, then search for the rows not confirmed -> set
failures Dead -> data/Evidence YEAR.xlsx. The 1959-60 scan has a constant offset (+8).

## 1965 (2026-11-27)
Three 1964 rows had been passed on the earlier editions' wording: the Roosevelt and Truman Libraries (the 1963
run-in "PRESIDENTIAL LIBRARIES (FRANKLIN D. ROOSEVELT LIBRARY; ...).—" became "OFFICE OF PRESIDENTIAL LIBRARIES.—"
with the libraries only listed in its sentence) and the National Shipping Authority (its run-in became a sentence).
scripts/fix_1964_rows.py ends them in 1964. Lesson: a run-in recorded last year must be seen again this year on the
image — the row's own name must start the run-in, not just appear in the paragraph.

## 1966 (2026-11-27)
New cabinet department (HUD): add it to CABINET in the fill script so its children code as cabinet children. Agencies
abolished with their functions given to a new department's Secretary end, and the department's newly created
administrations are new rows (not renames). Watch for groups that lose their individual headings: State's regional
bureaus were merged under one "REGIONAL BUREAUS" heading in 1966 and only listed in a sentence.

## Parent check, 1950-1966 (2026-11-27)
Parents had not been checked systematically since 1956: the image check confirmed each row's formatting, not its
parent. scripts/parent_check.py now compares each live row's coded department with its page's running head; real
mismatches are then read on the organization chart and in the creation text. Corrections in
scripts/fix_parents_1950_1966.py: Saint Lawrence Seaway Development Corporation (Defense 1954-58, Commerce 1959-66),
Canal Zone Government (Department of the Army 1950-66, "under the supervision of the Secretary of the Army"),
Defense Atomic Support, Communications and Intelligence Agencies (Joint Chiefs of Staff). Lesson: an agency with its
own Independent Agencies heading can still be "under the direction and supervision of" a Secretary — that wording
decides the parent. Per-year procedure now includes: run parent_check.py, and read every department chart for
changed lines (solid = parent, dashed = not).

## 1967 (2026-11-28)
New Department of Transportation: add it to CABINET. Charts can lag the text inside one edition (the 1967 Interior
chart still shows The Alaska Railroad after its April 1, 1967 transfer); when the text gives an effective date before
the edition date and prints the agency in the new department, follow the text and note the conflict. Even-numbered
chart pages in this scan render upside down with chart.py's rotation; they are still readable.

## Renames get new rows (2026-11-28)
The user could not find the Cooperative State Research Service because it sat in row 51 under an old name. Renamed and
merged agencies now get new rows. From fill1968.py on: Defense's parent string is 'Department of Defense', and earlier
fill scripts' row numbers for renamed agencies are old. Keyed cells may hold 'Yes ' or 'None ': strip before testing.
Never write "every chart" or "every row" as checked without opening each one (1966 and 1967 notes overstated this).

## 1968 (2026-11-28)
Two independent agencies had been missed (Appalachian Regional Commission 1965, EEOC 1967): a new agency whose heading
is in the Independent Agencies section can be hidden by a garbled or Guide-filtered diff. Every year, list the running
heads and centred capitals of the Independent Agencies section and match each to a live row. fill1968.py codes rows by
name, not row number; copy that form.

## 1969 (2026-12-01)
1969 text layer is full of soft hyphens (U+00AD): strip "\xad\n" and "\xad " from cache/gYEAR.txt before searching.
State's bureaus are run-ins again ("BUREAU OF ECONOMIC AFFAIRS.-"). A run-in that only tells the public how to get
publications is not a description. The scratch folder may be cleared between days: rebuild the venv first.

## 1970 (2026-12-01)
Every year, match each Guide entry against rows that are Dead that year: existing rows found in the Guide stay live
(the Committee on Purchases of Blind-Made Products had been wrongly ended in 1964; the UNESCO commission comes back in
1970). The 1970 scan skips printed pp. 128-129, 158-159, 336-337.

## 1971 (2026-12-01)
Compare the department charts with the new rows before finishing: two Commerce primary operating units (National
Technical Information Service, Office of Telecommunications) were missed by the heading diff and found on the chart.

## 1972 (2026-12-01)
Labor, State and HUD headings drop "Bureau of"/"Office of"/"Administration" or name a subject ("Labor Statistics", "Wage
Earning Women"). Keep the row when the section is about that agency and gives its full name; end it when the agency is
only mentioned under a heading for something else (GNMA, FHA). The same pattern hid the Bureau of International
Scientific and Technological Affairs in 1970-71. A chart box without a description is still not enough (Foreign Economic
Development Service).

## 1973 (2026-12-01)
The 1973-74 text layer has soft hyphens and no usable heading fonts, so the heading diff fails. List lines by median type
size (> 10.2) plus all-caps lines (run-ins are now all-caps lines above the paragraph), then read the pages. parent_check.py
now also skips the running head "U.S. Government Manual".

## 1974 (2026-12-01)
1974-75 is a new clean print: charts sit inside each chapter (PDF pages portrait, rotate 90). When an agency leaves the body,
look in the Guide before ending it (Delaware and Susquehanna River Basin Commissions moved there). The two National
Endowments (bold headings 1972-74) were never added; asked the user.

## 1975 (2026-12-02)
When a new row is inserted mid-list in fillY.py, new-row numbers shift: key the evidence overrides for new rows by name.
Read the Interior chart against the bureau headings: Defense Electric Power Administration came back with a heading.
The scan lacks printed pp. 640-641 (Guide); the index was used for the two Guide rows there.

## 1976 (2026-12-03)
The Guide became a bare list (names and addresses, no descriptions). Rows listed there stay live under the Guide rule;
rows dropped from the list end. Two rows with the same name (HEW and independent Community Services Administration):
check the evidence page points at the right one.

## 1977 (2026-12-03)
Compare every chart box with the sheet: the Federal Grain Inspection Service (new heading) was found only that way.
Guide rows can be renamed inside the bare-list Guide (savings bond committee, 1976-77): search the Guide for key words
of each Guide row before ending it. manual_kit EDITION now covers 1950-1995.
