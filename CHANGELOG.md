## 2026-12-09 - JJODWDBx 稼働確認: OPEN-side evidence of nine scheduled transfers, read-only (vNEXT minor)

10/26 (加瀬さん 10/21): the verification environment runs JJODWDBF / H / M
by itself every two hours, three TEXT files each, HOST JOD -> GFIX -> OPEN
IDS / IGP2. awe's part is the OPEN side only: B = the GoAnywhere job log,
C = the Jenkins receive folder and バッチ処理状況一覧. Nothing is placed,
submitted, moved or deleted.

### Added
- **profile `jod-kadou`**: the nine transfers (verification 相関ID ending
  in S, I/F, Receive project, receive directory, shell + SS, batch id, the
  attachment's counts as a reference) as `worklist.targets`, with the rows
  each takes in its job book (the reference DBH layout); GoAnywhere page
  (gfix-recv's), Jenkins receive folder, バッチ処理状況一覧; an empty
  two-sheet template book (`assets/kadou-template.xlsx`, MS Gothic 10).
- **`verify.job_logs`**: job logs -> the runs of one transfer (by the
  log's FileName, `<correl>.YYMMDD.HHMMSScc`), each judged on upload to
  `<recvDir>/<file>`, the Command line's shell / file / SS, return code 0,
  deleted, End Date and Time; ok / ng / unknown for the transfer, the
  earliest ok run (or the earliest the Jenkins listing shows) chosen for the
  evidence. Tests/Test-KadouJobLogs.ps1 on the reference logs (07/29 DBM,
  08/03 DBF; host / user masked).
- **workflows `kadou.collect`** (per I/F: every job log of today; per
  transfer: B, Jenkins listing + Ctrl+F screenshot + the received file,
  the operator's バッチ処理状況一覧 search + screenshot + page check, one
  gate; summary columns B / C_JK / C_BS for `ebi status -Profile jod-kadou`)
  and **`kadou.evidence`** (one book per job: GFIX受信結果 + GFIXデータ).
- docs/kadou/RUNBOOK.zh.md (the operator's steps); profile README.
- KNOWLEDGE K-59 + checklist item 13: the operator had done the day by hand before the tool was ready -- every phase must accept hand-made input (a folder + naming rule), ship the assembly end first.
- docs/ebi-dance/OPERATOR.md (operator 10/27 review): how an Agent hands work to the operator -- ready-to-paste commands for branch / env / paths, read back and get a yes before acting; CLAUDE.md points to it.

### Fixed (PR #201 review, 12/09)
- The template book never reached the repo: `*.xlsx` is ignored. Now
  committed through a `.gitignore` exception for `profiles/*/assets/*.xlsx`
  (an empty two-sheet book, no client data); layout.json says how it was
  made.
- **kadou.collect v0.2.0**: a received file Jenkins answers 404 for no
  longer ends the item before C (`missingOk`); the B result is already
  stored, the verdict goes to unknown ("could not be fetched") and the gate
  still shows. `gaText` waits for a row of today with the project filter as
  the right-page check.
- **kadou.evidence v0.2.0**: `evidence` was checkpointed before the
  confirmation gate and before the book was saved. Now each transfer is
  saved (`excel.tidy`), then confirmed at a gate, and only then written to
  evidence.json and the worklist; a failed save (retried, then asked) or a
  skip leaves the row pending for the next run. The group end only closes.
- Tests/Test-KadouFlows.ps1: the template is there with its two sheets and
  is copied once by the flow's own bookList / bookNew; the 404 path; the
  save -> gate -> checkpoint order and the pending row picked up again.

### Not done (said in the runbook)
- バッチ処理状況一覧's search form is filled by the operator; its window
  title is a guess (override in ebi.local.json).
- GFIXデータ holds the received file as text, not a screenshot of
  Jenkins' 参照 view; B3 (the attachment's rows) is pasted by hand.
- First office run pending: nothing here has driven the real pages yet.
## 2026-10-29 - version numbers are assigned on merge, not by the branch (v2.42.3)

Branches picked their own number from the main they were cut from, so two
parallel branches took the same one: `v2.41.1` and `v2.41.2` each head two
entries below. Reminding every branch to read this file first did not stop
it (10/13, 10/27, 10/28 twice).

- A branch now writes its heading as `(vNEXT patch|minor|major)`; commit
  messages and PR titles carry no number.
- `.github/workflows/stamp-version.yml` (new) runs on each push to main:
  `tools/version/stamp_changelog.py` (new, Python, unit-tested by
  `tools/version/test_stamp_changelog.py`) turns each vNEXT heading into
  the next number after the highest real one, then the run commits it to
  main and tags it, atomically. Runs queue in one `concurrency` group; a
  run whose push loses a race leaves the headings to the queued run.
- `mirror-to-gitlab.yml` also runs when a stamp run completes, because a
  push made with `GITHUB_TOKEN` starts no other workflow.
- The two existing duplicates stay (old releases are not renumbered); the
  stamper warns on any new one, e.g. a branch cut before this change that
  still writes a number by hand.
- `docs/Versioning.md`: the old VERSION-file / release-script suggestion
  (never built) is replaced by "Who assigns the number".

## 2026-10-30 - KNOWLEDGE K-58: confirm against a reviewed sample, ask the deadline (v2.42.2)

Docs only. `docs/ebi-dance/KNOWLEDGE.md` K-58 gains the operator's 10/29-30
note. Code from a description is reliable only for generic needs; how the
site does a thing is in the site's own files. Confirm in three steps: pick
a sample that passed review (site files carry copied mistakes too: K-36,
K-50, K-53); read it back WITH a mock picture (text is weak, a picture is
strong); write the least code that makes that mock first. Ask when the
work is due: near a deadline, do it by hand and let code only gather the
material (captures, files, logs) part by part while a person lays out the
Excel and checks the format by eye; full automation is for the needs that
have waited a long time -- much data, where hands are slow and miss more --
or that have plenty of time and will stay in use for a long time.
Checklist item 12 says the same.

## 2026-10-29 - KNOWLEDGE: what the long snap taught (v2.42.1)

Docs only. Three entries in `docs/ebi-dance/KNOWLEDGE.md` from the v2.42.0
work, plus checklist item 12 in its section 0:

- K-56: a 11181 px merged PNG put in with `Shapes.AddPicture` was stored
  at 2679 px (24 %); the 1906 px page captures and the operator's
  hand-pasted merged PNGs kept every pixel. Cause still open; tiles stay
  the default and `verify.picture_pixels` checks the saved file.
- K-57: the J4 long-snap layout (every capture keeps its window frame,
  the later ones cropped by the line-number strip and laid over), the
  measured sakura geometry (a page scroll is exactly 265 columns, no
  seam overlap), and the rule that the line end is decided from the data
  file (`needCols`), not from the picture; the window is left as sakura
  remembers it.
- K-58 (section 9): when the operator cannot describe the look they want,
  ask for an existing picture before coding instead of another round of
  run-this steps; facts about the environment are still measured by
  running.

## 2026-10-28 - long snap: a data file captured page by page to the line end, merged outside and inside Excel (v2.42.0)

The J4 books hold the GFIX data file as a row of text-editor captures put
side by side by hand (GFIXデータ: five 1906 px captures of 265 columns,
the later four cropped by the line-number strip). Measured on those
pictures: column 0 at x 30, 7 px a column, the vertical bar at 1888, a
page scroll moves exactly 265 columns -- the five join at 1855 px a page
with no gap and no repeat (checked seam by seam on the real pictures).

- `file.line_ends` (new): the data file's line ends (CRLF / LF / CR /
  mixed / none, the last line's too) and its widest line in editor
  columns (SJIS double-byte / UTF-8 wide = 2, tabs), so a capture knows
  how far right the line end mark is (`needCols`); `expect` makes a wrong
  line end the alert.
- `screen.stitch_scroll` (new; BACKLOG's unscheduled card, horizontal
  half): opens the file read-only in the viewer, captures, scrolls a page
  right (WM_HSCROLL to the scroll bar, else a click on its trough, else
  keys -- tried in order until the view moves), until the widest line's
  end is on a capture or the view cannot scroll further
  (`not_at_line_end` otherwise). Each capture's first column comes from
  the scroll bar position when it can be read, else from the pixels (the
  same picture twice = the end; a long repeated stretch = a scroll cut
  short), else one page. Merges the captures into `<name>__wide.png`
  pixel for pixel at 96 dpi (outside Excel) and keeps them for
  `excel.place_tiles`.
- `excel.place_tiles` (new): the captures on a sheet, lined up column for
  column, the later ones cropped by the strip (as the books do), grouped
  (inside Excel); with no layout it puts the merged PNG in the same way
  (one picture, native size). Replaces only its own shapes (by name) on a
  rerun, so it may sit in setup (idempotent).
- `verify.picture_pixels` (new): reads the SAVED .xlsx without Excel and
  says per picture whether it is still PNG, still the capture's pixel
  size, and shown 1:1 -- the "does a big snap lose resolution" question,
  answered from the file. `kernel/Xlsx.ps1`: `Read-EbiXlsx -Media`
  (media headers) + `Get-EbiXlsxPictures` (group members, crops).
- `kernel/Stitch.ps1` (new), `kernel/Native.ps1`: `Get-EbiHScroll` /
  `Invoke-EbiHScrollPage`. `workflows/util.wideSnap.json` chains them:
  `-Var dataFile=... -Var book=... [-Var mode=both|stitched|tiles]`.
- Static-checked only (no pwsh in the cloud session; the algorithms were
  mirrored in Python against the J4 pictures, and the catalog was
  regenerated by a Python mirror of kernel/Docs.ps1 that reproduces the
  committed one byte for byte): run `Tests\Run-Tests.ps1`, then the
  workflow on a COPY of a book on the office PC.
- Office run 1: Tests/Test-BookReview.ps1 died in LoadXml ("invalid
  namespace declaration") -- its New-SheetXml fixture kept a local `$r`
  (row number), which IS the script's `$R` (variable names are
  case-blind), so the sheet XML got a bad `xmlns:r`. Renamed. CLAUDE.md
  was one line over 900.
- Office run 2 (JIGPS8BS, 1 line of 1513 columns, LF): six captures, every
  start read from the scroll bar (265 a page), merged 11181 x 1014. In the
  saved book the merged PNG was stored at 2679 x 243 (24 %) --
  `verify.picture_pixels` ng: a big snap pasted as one picture DOES lose
  resolution; the six 1906 px captures grouped inside Excel kept every
  pixel. `util.wideSnap` now defaults to `mode = tiles` (the merged PNG
  stays a file under capture/), starts the window at x 0 (1906 px from
  x 40 ran off a 1920 px screen) and takes `-Var height=`. The viewer
  opened 1032 px tall for one line: `screen.stitch_scroll fitLines` (the
  file's line count) sizes the window to the lines + the [EOF] row --
  chromePx 110 + rowPx 14 a row, measured on the J4 pictures (166 = 3
  lines + [EOF]).
- The operator wants the window height sakura remembers, not a fitted
  one: the workflows no longer pass `fitLines` (the input stays, default
  0 = leave it). New `workflows/util.wideSnap.capture.json`: data file in,
  the page captures out, no Excel -- pasting is done by hand.
- ... and the window's width and place too: both workflows default to
  `width = 0` (leave the window as the viewer opens it; the page width is
  read from each capture, so any width stitches). `util.wideSnap.capture`
  takes `-Var close=false` to leave the viewer open after.
- The merged `__wide.png` kept the window frame (title, menu, toolbar,
  scroll bar) on its first part only. `screen.stitch_scroll frame`:
  `aligned` (default, after the operator showed their own sheet) = every
  capture with its window frame, the later ones cropped by the
  line-number strip and laid on the one before so ruler and text run on
  -- the layout excel.place_tiles builds; `each` = whole captures side by
  side; `first` = the old one-frame join.
- Office run 3: the operator pasted the `aligned` merged PNGs (11181 px
  wide, 185-444 tall) BY HAND into JJODWDBF / DBH / DBM; read back from
  the saved books every one is PNG, 11181 px, shown 1:1, and the last
  capture shows the line end mark. So the 24 % shrink of run 2 belongs to
  the picture put in by `Shapes.AddPicture` (excel.place_tiles), not to a
  big picture as such -- cause not pinned down (insert path or the
  book's picture compression; not tested). Until it is: paste the merged
  PNG by hand (`util.wideSnap.capture`), or let `util.wideSnap` put the
  pages in (mode tiles, 1:1 measured).

## 2026-10-28 - review phase fix 2: a Ctrl+G group broke the drawing read (v2.41.2)

Second office run (JJODWU31): `Method invocation failed because
[System.Double] does not contain a method named 'SelectSingleNode'`. In
`Add-EbiXlsxShapes` the offset `$X` was the same variable as the xfrm node
`$x` (PowerShell names ignore case), so a group's chOff / chExt lookup ran
on a number. Renamed; Tests\Test-BookReview.ps1 now carries a Ctrl+G group
of two pictures. The suite also ends with `exit $fail` like the others
(Run-Tests read it as "ended without reaching its exit"), and its
hidden-sheet assertion no longer matches the word "old" in a K-49 message.

## 2026-10-28 - POM rerun: the rerun's GFIX files go to 他対応/修正後DATA (v2.41.2)

10/28 JJDSWPA1 (done by hand): the rerun's received file was saved in
`<bix>/他対応/修正後DATA/JJDSWPA1/`, not next to the first run's file in
`DATA/GFIX/JJDSWPA1/`. The flow keeps the same place.

- `gfixRecv.track` 0.9.3: the download folder is `{{vars.gfixDataDir}}`
  under paths.bix (default `DATA/GFIX`, unchanged for the day flow); the
  POM rerun runs track with `-Var gfixDataDir=他対応/修正後DATA`. The
  folder is created when missing (file.download did this already).
- `layout.pom.dataDir` = `他対応/修正後DATA`; `pom/gfixRecv.pom` 0.1.2
  looks there for the rerun file and the `.HOST` download;
  `pom/gfixRecv.pomPlan` 0.1.1 prints the track command with the -Var.
- RUNBOOK 4c updated. (The two v2.41.1 entries below come from parallel
  branches that took the same number.)

## 2026-10-28 - review phase fix: the XML namespace manager came back as strings (v2.41.1)

First office run of gfixRecv.review (JJODWU31): `read_failed: Cannot find
an overload for "SelectNodes" and the argument count: "2"`. A function
returning an XmlNamespaceManager hands PowerShell an IEnumerable, which it
unrolls into the prefixes; `kernel/Xlsx.ps1` now returns it (and each
XmlDocument) with the unary comma. Run-Tests on the office PC also showed:

- Tests/Test-GfixRecvLostArtifact.ps1: its rows are dated 10/20 and the
  runner leaves other days' rows out -- the runs pass `-AllDays`.
- Tests/Test-ExcelSnapList.ps1: the expected sheet name was raw Japanese
  in a no-BOM file (read as CP932 on 5.1) -- built from [char] now.
- CLAUDE.md was 920 lines (limit 900): the ProcessTimeCheck and the new
  Xlsx / BookReview entries shortened.

## 2026-10-28 - record counts pair by count, not by position (v2.41.1)

10/28 JJODWU31: the start message said 48, 882, 9, 26; the files arrived
as 8, 47, 25, 881 lines. Pairing by position gave the reply
"8(48), 47(882), 25(9), 881(26)" -- the first two passed as "short,
expected" under shortOk, the last two warned count_disagree. The operator
fixed the reply by hand.

- `verify.record_counts`: with as many counts as files, each count takes
  the file that fits it best over the whole set (agrees = 0, n lines short
  under shortOk = n, anything else does not fit); the listed order is kept
  on a tie, and when no pairing fits throughout or there are more than 8
  files. The text stays in the message's order ("47(48), 881(882), 8(9),
  25(26)"). New outputs `fileOf` / `reordered`; an info line says how the
  counts were paired when the order changed. KNOWLEDGE K-55.
- Static-checked only (no pwsh in the cloud session): run
  `Tests\Run-Tests.ps1` on the office PC.

## 2026-10-28 - review phase: the book's self-review on the office PC, no Python (v2.41.0)

The office PC has no Python, so `tools/review/check_book.py` only ran in
the cloud. Its non-OCR checks are now PowerShell and a phase of their own.

- `kernel/Xlsx.ps1` (new): reads an .xlsx as a zip of XML parts, no Excel,
  through a shared read handle (a book open in Excel can be read; unsaved
  edits are not seen) -- sheets, styles, cells, sheet views, drawing items
  with the box y taken from the cell anchor (the drawings.py port, K-42).
- `kernel/BookReview.ps1` (new): the checks -- save view (first sheet,
  top, A1/A3), fonts, receive-log blocks (bold label, label = the log,
  whole runs, nothing after END + date, mojibake: K-36 / K-37), yellow
  (empty row NG, short / long WARN: K-38), compare-sheet labels (count,
  correl, STEP, stale: K-39 / K-48), GFIX job logs (Renaming yellow,
  order vs the empty DF set: K-44 / K-45), shapes (a picture pasted over a
  tool picture, a red box on nothing: K-49).
- `verify.book_review` (new step, effects read) and
  `workflows/gfixRecv.review.json` (0.1.0): per evidence-ok row, review
  the book; no NG -> `review = ok` without a question; NG -> red gate
  lines, Enter is not ok (fix, save, s and run again; o sends it as it
  is); `capture/gfix/<job>/review.json` keeps the findings and the answer.
- Worklist column `review` (verdict, between evidence and deliver);
  `gfixRecv.deliver` 0.6.0 takes only `review = ok` rows; evidence 0.9.9's
  next line points at the review.
- The OCR checks (K-50 GIFT list box, K-53 DF file names) stay in the
  cloud `check_book.py`.
- Tests\Test-BookReview.ps1: a small book built from XML parts (and the
  same parts zipped to a real file) with one of each NG. Static-checked
  only here: run `Tests\Run-Tests.ps1` and `ebi lint` on the office PC.

## 2026-10-28 - POM rerun day: pomPlan / pom workflows, excel.prepare_sheet (v2.40.0)

10/28: the POM jobs (failed on the first run, fixed) run again today. The
evidence of the rerun goes only into the Convert-PomBook layout's
GFIX受信結果(変更後) and GFIXデータ_変更前後比較, plus -- when GIFT data and
the rerun's GFIX data differ -- a new GFIXデータ_HOSTvsOPEN (the delivered
JJPCRR12_JJDLWA09 sample: 修正前後で抽出件数が違った -> HOST download vs
the file OPEN received, ヘッダーのみの差分). The two delivered samples'
変更前後比較 are DF pictures of GIFT data vs GFIX data, i.e. the same
pictures as GIFTデータvsGFIXデータ.

- `workflows/pom/gfixRecv.pom.json` (new, 0.1.0): gfixRecv.evidence for a
  POM book. Book = `<bix>/他対応/J4*_<W>_POM*.xlsx`; GFIX受信結果(変更後)
  emptied first (it starts as a copy of the first run), then filled by the
  evidence rules; 変更前後比較 = the DF of the track pairs; the GIFT
  sheets, the (変更前) sheets and GIFTデータvsGFIXデータ are not touched.
  The track pairs differ -> a gate asks for the HOST download
  (`DATA/GFIX/<W>/<data set>.HOST`), then DF HOST vs OPEN goes on a new
  GFIXデータ_HOSTvsOPEN right after 変更前後比較 (first file pair only).
  Kept in `workflows/pom/` so the day menu does not list it. Like
  gfixRecv.evidence 0.9.8 it READS GIFT受信結果's GIFTReceive.log
  (verify.log_blocks) and takes the repaired pairs (v2.38.12).
- `workflows/pom/gfixRecv.pomPlan.json` (new, 0.1.0): plan does not offer
  these jobs in a fresh work folder (the WBS actual start of the first
  run counts them as done outside the tool); pomPlan writes the -Only
  names' WBS rows into gfixrecv.csv with WORKDAY = GFIX_DATE = today and
  asks when a name has no WBS row.
- `excel.prepare_sheet` (new step): create a sheet from another sheet's
  look when missing; clear shapes (groups whole), values and fills except
  keepCells. CATALOG.md / catalog.json written by hand (no PowerShell in
  the cloud): Tests\Test-Catalog.ps1 says if they drift from Docs.ps1.
- `profiles/gfix-recv/layout.json`: `pom` block (subdir, glob, sheets,
  hostGlob, checklist).
- RUNBOOK 4c: the POM day in a separate work folder.
- Static-checked only (JSON parse, ASCII step source); run
  `ebi.ps1 lint` / `dryrun` on the office PC before the real run.

## 2026-10-27 - Convert-PomBook: old-layout POM books get the before / after sheets (v2.39.0)

10/27: the POM jobs (failed on the first run, fixed, run again) are
delivered in the JJPCRR12_JJDLWA09 / JJPCRR12_JJDSWPA1 layout -- GFIX
送信結果 and GFIX受信結果 each twice, (変更前) = the first run and
(変更後) = the rerun, plus GFIXデータ_変更前後比較. The other books in
the operator's share (YJDSWM39 and the other *JDSWM39 / CJDSWM40) are
still in the old layout.

- `PomBook.ps1` (new, pure): `Get-PomBookPlan` -- GFIX send / recv result
  renamed (変更前) and copied right behind as (変更後) (a placeholder
  until the rerun evidence goes in); GIFT送信結果 / GIFT受信結果 /
  GIFTデータvsGFIXデータ stay where they are; a blank GFIXデータ_変更前後比較
  at the end (A1 file-name formula and B3 data name of GIFT-vs-GFIX, no
  pictures). No JJPCRR12 sheets (only books named after JJPCRR12 have
  them). A book already in the POM layout is skipped; one with neither
  layout is reported and left alone.
- `Convert-PomBook.ps1` (new, standalone): does the plan with Excel COM on
  a copy in `-OutDir` (default `<dir>\pom_converted`); pictures and red
  boxes travel with Worksheet.Copy. `-DryRun` prints the plan and the
  resulting sheet order without starting Excel.
- `Tests/Test-PomBook.ps1` (new). Cloud: static-checked only (no pwsh);
  run Tests\Run-Tests.ps1 and a `-DryRun` on the office PC first.
## 2026-10-28 - evidence repairs a pair the GIFT log disowns (v2.38.12)

10/28 LJODWAF1: with 0003 gone from DATA\GIFT\LJODWAF1 and 0005 there,
evidence still compared 0003: it takes the pairs (and reusable DF shots)
from the track.json of 10/26, never the folder. Hand-editing track.json
fixed it in one run.

- `verify.log_blocks` (effects now `read`): when a compared GIFT file is
  not among the log's stored files and exactly one stored file of the
  same folder, extension and line count is unused, the pair takes it.
  New input `shots` / `repair`, outputs `pairs`, `shots` (null for a
  repaired pair: its DF is taken again) and `repaired`; a
  `pair_repaired` warning says what changed. Anything less certain stays
  the red gate line.
- `gfixRecv.evidence` 0.9.8: `dfRanges` reads the pairs / shots from
  `giftLogCheck`; gate.json records `pairRepaired`. KNOWLEDGE K-53.
- Static-checked only: run `Tests\Run-Tests.ps1` and `ebi lint` on the
  office PC.

## 2026-10-27 - review tool: DF title file names vs the receive logs (v2.38.11)

10/27 加瀬さん NG on LJODWAF1 (STEP MQFX0030): the delivered book's second
DF compared GIFT F202609280003.csv, KJODWAF1's empty file, again. The
10/26 hand fix had pasted the right DF (...0005) as 図 1 on top of the
tool's old one; when the old picture was to be removed, 図 1 was deleted
instead. Both are empty-file DFs saying 同一内容; only the title differs.

- `tools/review/df_files.py` (new), called by `check_book.py`: OCRs each
  DF picture's title bar / [1] [2] lines on GIFTデータvsGFIXデータ and
  checks the GIFT / GFIX file names against the "file stored" lines of
  the logs on GIFT受信結果 / GFIX受信結果 (exact name, three reads, any
  one naming a stored file is enough). Over the 31 uploaded books it
  flags the three LJODWAF1 versions and nothing else. KNOWLEDGE K-53.

## 2026-10-27 - retry by procedure, counts kept for reruns, GIFT picture 1 only on the operator's o (v2.38.10)

10/27 office run, the operator's answers to the review questions.

- **Retry by procedure (K-47).** A step that analyses an earlier capture
  (page text, screenshot, download, exported picture, a pasted message)
  and fails on what it showed now retries from that capture:
  `gfixRecv.track` 0.9.2 `win` / `wide` -> `start`, `near` / `winAt` /
  `jkDay` -> `gaText`, `dl` -> `jkText`; `gfixRecv.gift` 0.2.1 `cand` /
  `dl` -> `jkText`; `before.transferStatus.capture` 1.0.1 `assert` /
  `row` -> `wait`, `crop` -> `shot`. `ebi lint` warns on any `each` step
  that reads a capture through `with` (directly or through steps in
  between), can fail on its content and has no `retryFrom`
  (WORKFLOW-SCHEMA section 9). Over the shipped workflows it found these
  11 plus the 3 already fixed; none are left.
- **Counts kept for reruns (K-52).** `human.paste` takes `defaultCounts`
  and says `countsSource` (given / worklist / ""). `gfixRecv.track`
  writes the counts it first read to the new worklist column
  `GFIX_COUNTS` and a rerun with no start message takes them from there,
  so the Teams reply keeps "(受信データ:...件)".
- **GIFT picture 1 (K-51).** For a single-row job, `gfixRecv.evidence`
  0.9.7 compares the GIFT side's current picture 1 first; when it
  differs, the gate asks whether to replace it with today's list snap and
  only `o` replaces it (Enter, no console and DryRun keep it). The answer
  is in gate.json (`giftPic1Replace`). Pixel compare and OCR are not
  stable without a dedicated library: a TODO to talk over (docs/TODO.md).
- **U33's red "HOST picture could not be read"**: when every DF pair is
  lined up (align / empty), a leftover picture with no line numbers (the
  scrolled-right half of a HOST screen) is said in the reason, not drawn
  red (K-43).
- Static-checked only (no PowerShell here): run `Tests\Run-Tests.ps1`
  and `ebi lint` on the office PC.
## 2026-10-27 - track: r on a GoAnywhere / Jenkins miss refreshes the page and reads it again (v2.38.9)

10/27 office run: JJODWAB1's Enter at "wait for HOST" went in before the
HOST job finished. GoAnywhere showed only the Send row, `recv` failed
`not_found`, and r three times re-filtered the same captured `gaText` text
-- the page was never refreshed, so the only way on was s and a second
track run. The K-47 rule (an analysis step over an earlier step's capture
gets a `retryFrom` pointing at that capture) had been applied to evidence
only.

- `gfixRecv.track` 0.9.1: `mine` and `recv` retry from `gaText` (refresh
  GoAnywhere, wait, parse, re-shoot goanywhere.png with the rows now
  there); `jkMine` retries from `jkText` (Jenkins F5, for a file not yet
  in the report).
- Tests: the df log order assertion no longer wraps the returned array in
  `@(...)` (`-join` gave `System.Int32[]`); Run-Tests is back to the 3
  known failures.
## 2026-10-27 - review tool: OCR check of the GIFT list box against the Detail pages (v2.38.8)

10/27 JJODWAB1 and JJODWU33: the red box on the GIFT transfer list was on
the wrong row (AB1: row 9, the Detail page and the log are row 10) or
straddled two rows (U33: half of row 8 and half of row 9; the three files
are rows 7-9). Both books carry the same 9/29 list screenshot with the box
at the same place -- copied, not re-placed. 10/26 KJODWAF1 had the same
kind of miss (K-50).

- `tools/review/gift_list.py` (new): OCRs (Tesseract) GIFT受信結果's
  pictures -- the Detail pages' SENDDATETIMECHAR / RECVFILENAME, and the
  Msgid(s) under each red box on the list picture.
- `tools/review/check_book.py`: NG when a Detail's SENDDATETIMECHAR is in no
  boxed Msgid (one digit of OCR slack), or a Detail's RECVFILENAME is not a
  START of the sheet's GIFTReceive.log; WARN for a boxed row with no Detail
  page. Without Tesseract: one WARN, the check is skipped. On the ten
  10/27 books: AB1 and U33 reported, no false alarm on the other eight.
- KNOWLEDGE K-50; tools/review/README (Tesseract setup).

## 2026-10-27 - evidence checks the pasted GIFT log; the review tool names stale labels and pictures pasted over the tool's (v2.38.7)

10/27 self-review of F/K/L/Q/R/S JODWAF1 before the second send to 加瀬さん:
stale B/G labels on F/K/R/S (B65 / B66 / B71, K-48), L's empty-file DF
pasted by hand over the tool's picture with the 同一内容 box left where the
old picture had it -- the hand fix for the GIFT side being KJODWAF1's empty
file (K-49) -- and Q/S's GIFTReceive.log still one START short (K-37).

- New step `verify.log_blocks` (pure): a pasted receive log's START / END
  pairs, and the files it says it stored (`file stored : [...]`) must
  include the DF pairs' side files. ok / ng / unknown + alert, never a stop;
  a ZIP transfer's .csv names are not checked against the stored .zip.
- `gfixRecv.evidence` 0.9.6: `giftLogRows` (excel.read_rows, GIFT受信結果
  column B) + `giftLogCheck` (verify.log_blocks against track's pairs,
  side left); its alert goes on the `look` gate in red, its reason into
  gate.json.
- `tools/review/check_book.py`: a label on GIFTデータvsGFIXデータ whose next
  row starts no picture is named (K-48) instead of only counted; a picture
  pasted by hand over more than half of a `verifyPic_*` one is NG (K-49).
  Run on the six 10/27 books it reports exactly the review's findings.
- Tests (Test-GfixRecvSteps): log_blocks -- L's 0003 not stored, the fixed
  pairs ok, Q's missing START, a ZIP transfer, no lines.
- KNOWLEDGE K-49, notes on K-37 / K-48; tools/review/README.

## 2026-10-26 - evidence: Ctrl+F empties the find bar first and checks the hit; stale B/G labels are cleared (v2.38.6)

10/26 office re-run of an older day (v2.38.5): Edge opened Ctrl+F with the
LAST search still in the box; the term pasted by `browser.fill` (Ctrl+A,
Ctrl+V, a separate step after a separate Ctrl+F) did not start a new search,
the screenshot showed the old term's yellow / orange matches, and the boxes
went on the old orange row -- with no failure. `Invoke-EbiFindText` already
knew the rule: re-pasting over a selection starts no new search, empty the
box first (K-46). And the 10/26 R/SJODWAF1 re-run moved set 2's labels from
B66/G66 to B70/G70 (taller DF pictures), leaving the old ones under the
pictures (K-48).

- `browser.find`: the box is emptied (Ctrl+A, Backspace) before the paste,
  all in one step; `readPage` (default true) -- false makes no page
  selection (hit stays false).
- `browser.send_keys`: `copyAfter` -- then Ctrl+C, the clipboard (emptied
  first) in `copied`.
- `screen.find_ink_rows` / `Get-EbiInkCounts`: ink `yellow` (the other
  Ctrl+F matches, FFFF00).
- `screen.list_rects` anchor mode: failure `wrong_hit` when other matches
  are highlighted (`otherHits`), the hit read back (`hitText`) is not the
  anchor, or there is more than one orange band; warning `hit_unverified`
  when nothing was read back.
- `gfixRecv.evidence` 0.9.5: `jkFind` (browser.find, readPage false) replaces
  jkFindBar / jkFind(fill) / jkFindGo; `jkFindEsc` copies the hit; new
  `jkOther` (yellow); `jkRects2` gets otherHits / hitText, retryFrom
  `jkFind`.
- `excel.label_sections`: output `cleared` -- below the first picture, a
  target-column cell holding one of the source labels on no set's label
  row is cleared (an earlier run's label). Hand labels on a set's own row,
  other text and B3/G3 are left alone.
- Tests: Test-GfixRecvSteps (wrong_hit three ways, read-back ok,
  hit_unverified), Test-Steps (stale labels: B65/G65/B66/G66 cleared, the
  set rows kept).
- KNOWLEDGE K-46 (what went wrong in v2.38.4/5), K-48; RUNBOOK.

## 2026-10-26 - runner: retryFrom -- r at a failure goes back to the capture, not just the step reading it (v2.38.5)

10/26 FJODWAF1: `jkRects2 not_found`, r twice, the same result three times
-- r re-ran only `screen.list_rects`, which reads the picture `jkShot2`
already took. The operator: "retry this step, not only read the cache but
retry this procedure" (K-47).

- Runner: a step call may carry `retryFrom: "<earlier each step id>"`.
  r at that step's failure panel jumps back there; the steps in between
  run again (under `-Resume` they are not replayed from the ledger). Load-
  time check: each only, an earlier step, not with `once`. The automatic
  `retry` policy is unchanged.
- Gate: the FAILED panel says `r: run again from "<id>" (the steps in
  between too)`; the question carries `retryFrom`.
- `gfixRecv.evidence` 0.9.4: `jkRects` retryFrom `jkF5`, `jkRects2`
  retryFrom `jkFindBar`.
- `screen.list_rects`: the not_found messages no longer claim r reads the
  same picture.
- WORKFLOW-SCHEMA §2 `retryFrom`; KNOWLEDGE K-47 (the rule: an analysis
  step that reads an earlier capture gets a retryFrom to that capture).
- Tests (Test-Runner): r goes back and re-runs the capture, s still
  skips without going back, the load-time checks.

## 2026-10-26 - evidence: Enter after pasting the Ctrl+F term on a past-day re-run (v2.38.4)

First office re-run of 10/23 FJODWAF1 with v2.38.3: `jkRects2 not_found: no
Ctrl+F highlight in the picture`. The term was pasted into the find bar but
the picture showed neither a scroll nor a highlight; pressing Enter by hand
brought F202610230027.csv into view in orange (255,150,50 -- the ink
threshold matches; the hit text turns black, so its blue band is gone and
the inserted hit band is what places it).

- `gfixRecv.evidence` 0.9.3: `jkFindGo` sends {ENTER} after `jkFind`
  (wait 1200 ms) before `jkShot2`.
- `screen.list_rects`: the no-highlight message says r reads the same
  picture again (retrying that step cannot help; s, then run again).
- KNOWLEDGE K-46: what the office screenshot confirmed.

## 2026-10-26 - evidence: re-running a past day finds the Jenkins files by Ctrl+F instead of failing (v2.38.3)

10/26, re-running 10/23 FJODWAF1 for the review fixes: `jkRects not_found:
F202610230027.csv is row 35 from the bottom, the picture has 30 text
row(s)`. The Jenkins picture is always the end of the list (Ctrl+End,
about 30 rows); three days later 30+ newer files sit below the target.
Every re-run of an older day hit it (K-46).

- `screen.list_rects`: `allowAbove` -- targets above the end-scrolled
  picture give ok + `above = true` + `anchor` (the topmost target in page
  order) instead of not_found; `anchorName` + `anchorBands` count the
  bands from the Ctrl+F hit instead of from the bottom (source `anchor`).
  The hit row keeps its place when its link text lost the blue under the
  highlight; no highlight -> not_found, never a guessed box.
- `screen.find_ink_rows` / `Get-EbiInkCounts`: ink `orange` (Edge's active
  match FF9632; the yellow other matches stay out).
- `gfixRecv.evidence` 0.9.2: `jkRects` allowAbove; `jkPic` only when not
  above; when above: `jkFindBar` (^f) -> `jkFind` (browser.fill the anchor
  -- not browser.find, whose page Ctrl+A would leave the list selected) ->
  `jkShot2` (same `jenkins.png`) -> `jkFindEsc` -> `jkInk2` (blue) /
  `jkHit` (orange) -> `jkRects2` -> `jkPic2`. Same-day runs unchanged.
- Tests (Test-GfixRecvSteps): above with / without allowAbove, the anchor
  is the topmost target, same-day not above, anchor mode with and without
  a blue band on the hit row, a target outside the picture, no highlight.
- KNOWLEDGE K-46 (what is handled, what is unconfirmed), RUNBOOK.
- Static-checked only: the orange threshold and the find-bar picture need
  one office-PC re-run of an older day.

## 2026-10-26 - evidence: GFIX job logs in the send-data order, the Renaming line yellow; self-review checks both (v2.38.2)

10/26 review of C/F/MJODWAF1 (加瀬さん): "GFIX受信ログの添付順が違います" and
"Renamingが確認されてません" on all three. The job logs were pasted in the
order track found them on GoAnywhere (the CSV2 / empty file first, while
送信データ has STEP ..20 first), and the Renaming line the newer receive
module writes (put as <job>.tmp, then rename) was not highlighted. The
same two were in all five AF1 books of 10/26.

- `verify.df_ranges`: inputs `jobLogs` / `jobLogBytes`, output `jobLogs` --
  the job logs in the pairs' (send-data) order, matched by size: a job's
  empty file uploads only its header line (99 bytes), so the n-th smallest
  upload goes with the n-th shortest file. Kept as listed when they cannot
  be matched (counts differ, sizes or line counts tie, no sizes).
- `gfixRecv.evidence` 0.9.1: hostPics / hostLines / dfRanges run before the
  job log; with two or more files `jobText` + `jobBytes` (verify.parse_text,
  `layout.evidence.jobLogUpload`) read the upload sizes; `jobLog` pastes
  `dfRanges.out.jobLogs`.
- `layout.evidence.highlight.jobLog`: + `INFO\s+Renaming '`.
- `tools/review/check_book.py`: Renaming line not yellow (K-45); job-log
  order vs the DF sets -- the set with only the 同一内容 box is the empty
  file and must sit where the smallest upload is (K-44); two START lines
  with one file name (K-37, CJODWAF1's round-2 fix). Run on the 10/23 and
  10/26 AF1 books it reports every finding of the review.
- Tests (Test-GfixRecvSteps): df_ranges job-log order (K / R / tie / no
  sizes / one log), the Renaming highlight, the upload-size grammar.
- KNOWLEDGE K-44, K-45, K-46 (re-running evidence days later: the Jenkins
  files are no longer at the bottom of the list -- not handled yet), K-37 note.

## 2026-10-26 - evidence: DF pictures follow the send-data sheet's order; an empty file under a HOST picture with no line numbers is not an alert; a blank row between file sets (v2.38.1)

10/26 K/LJODWAF1 (one job, two I/F): the send-data sheet has STEP ..20
(678 records) first and STEP ..30 (empty) second; track paired the files in
name order, empty F...0006 first. evidence gave the first HOST set to the
empty file, the data file got "no HOST picture from 000001", the HOST
picture of the empty set was "could not be read", the DF stack on the vs
sheet was the wrong way round against its B/G labels, and the second set's
label sat right under the first set's pictures.

- `verify.df_ranges`: HOST pictures become slots in sheet order (a picture
  with no line numbers is a slot of its own = an empty data set); each slot
  takes the first pair whose line count fits (HOST last - 1, up to maxExtra
  more; a blank slot takes a 0-line pair), the slots left take the pairs
  left in order. Only when every file with lines found its HOST set by
  its count; otherwise (10/26 SJODWAF1: all three HOST pictures unreadable,
  the data ones too -- a blank may be an unread data picture) the pairs
  keep track's order as before. New input `shots`; new outputs `pairs` /
  `shots` (in that order), `order`, `moved`; new plan mode `empty` (no
  alert).
- `gfixRecv.evidence` 0.9.0: `dfShots` runs on `dfRanges.out.pairs` and
  reuses `dfRanges.out.shots`; `dfPlan` gapRows 2 (a blank row, then the
  next set's label row).
- Tests: Test-GfixRecvSteps (slots, assign, the K/LJODWAF1 case, already in
  order, a missing picture). KNOWLEDGE K-43 (and a K-17 note for v2.38.0).

## 2026-10-26 - gift: files already in DATA\GIFT are checked against the GIFT run, not trusted for being there (verify.file_window) (v2.38.0)

10/26 the five AF1 books: gift said ok for all five because each
DATA\GIFT folder already held two files. KJODWAF1 and LJODWAF1 held
another run's files (L's two were 7 hours apart: 10:32 and 17:45); track
only stopped at the line counts and the files were swapped by hand.

- new step `verify.file_window` (pure): a file.list listing against a run
  day / time -- the count (FileCount), one run (the files within
  `spreadMinutes` of each other), the day (the yyyyMMdd in the name, else
  the file date) and the time (the file time inside -before..+after, only
  when the file is dated that day: a copy made days later keeps the name,
  not the run's time). code ok / ng with one line per problem.
- `file.download`: `serverTime` keeps the server's Last-Modified time
  instead of the download time (default off; track unchanged).
- `gfixRecv.gift` 0.2.0: a folder with files goes through `haveChk` and
  `haveGate` (asks on ng only; o = right after all, n = set them aside to
  capture\gfix\<W>\set-aside-gift and take them from Jenkins, r = put
  right by hand, check again); the download keeps the server time. Vars
  `haveBefore` 2 / `haveAfter` 60 / `haveSpread` 15 (minutes).
- Tests: Test-PlanSets (7 apart / together / wrong day / outside the time
  / a later copy / one of two / no day in the name), RUNBOOK 1b, catalog.

## 2026-10-26 - pre-delivery self-review tool (tools/review) + KNOWLEDGE section 5 (v2.37.1)

10/23 the day's J4 workbooks were reviewed before going to the reviewer,
against the past findings in Check Sheet_J4: 14 books in 3 rounds, 11
problems found and fixed before delivery. The same few mistakes
came back book after book; this keeps the checks.

- `tools/review/check_book.py` (Python 3, read-only): save state (first
  sheet, top, A3), font, log label = the log it was cut from (`Receiver`
  vs `Receive`, Unzip vs not), log blocks (START first, START/END pairs,
  nothing after the last END), yellow on an empty row / not to the end of
  the text, GIFTデータvsGFIXデータ correl id in B + STEP name in G per
  送信データ group, red boxes off any picture, mojibake. Exit 1 on NG.
  Run against the 13 books of 10/23 it reports exactly the text-level
  problems found by hand, and nothing on the clean books.
- `tools/review/drawings.py`: list / render pictures and shapes by their
  cell anchors (twoCell from/to, oneCell from + ext). The xfrm is often
  stale; reading it twice made a correct box look wrong.
- KNOWLEDGE section 5 (K-36..K-42): the patterns, what is NOT a mistake
  (production job names in the B3 snap, JJPCRS13), and checklist item 11.
- No change to VerifyTool / ebi-dance code.

## 2026-10-23 - track gates: Enter is no longer ok; t 10:15 = start again from that time, r = check the files again (flow.redo, file.set_aside) (v2.37.0)

10/23 QJODWWBV / SJODWWBV: the start time written was when the Teams
message was COPIED, not when the job ran. The GoAnywhere rows are found by
time only, so RJODWCP2's file (and later RJODWWBV's) was downloaded into
DATA\GFIX\QJODWWBV. The pairing gate said the line counts differ, but Enter
meant ok there; the wrong files stayed in the delivery folder. The operator
had no way to give another time from the gate (typed r: "not an option").

- `human.gate`: `enterOk` (false: type o), `retime` (offers `t 10:15` ->
  action retime + output `clock`), `recheck` (offers `r` -> action
  recheck). `Read-EbiGateAnswer` lets an action declared `text = $true`
  take text after its key (as m did).
- new step `flow.redo` (pure): an answer found in `map` names an earlier
  step; the runner jumps back there (only for this use, only backwards, at
  most 5 times an item; warnings redo_refused / redo_limit) and hands
  `answer` to the first step after the jump as typed (`$Ctx.RedoAnswer`).
- new step `file.set_aside`: move files into a folder, never overwriting
  (_2, _3 ...), missing files passed over.
- `human.paste`: takes `$Ctx.RedoAnswer` as the start time, no panel.
- `gfixRecv.track` 0.9.0: pairGate and gate get enterOk false, retime,
  recheck; after each, `*Aside` (the files just downloaded -> capture\<W>\
  set-aside, on t) and `*Redo` (retime -> start, recheck -> gift).
- Tests: runner jumps (once with the answer, the 5-jump limit, never
  forward), gate parsing, clock, flow.redo map, set_aside on real files.
  WORKFLOW-SCHEMA 7.3a, RUNBOOK track step 8, KNOWLEDGE K-35, catalog.

## 2026-10-23 - HOST pictures side by side on one row are one shot (export_pictures firstPerRow) (v2.36.1)

10/23 the three AF1 books: the DF pictures were not lined up with the HOST
pictures ("more than two HOST pictures for this pair", "3 HOST picture
set(s) but 2 DF pair(s)"). The send-data sheet holds a wide record shot
several times scrolled right, pasted side by side (a group at column A and
another at column 272 starting on the same row; COLUMNS 000726... /
005216...). Every one of them shows the same line numbers, so the ranges
read 1-19, 1-19, 1704-1722, 1704-1722, ... and the sets broke.

- `excel.export_pictures`: new input `firstPerRow` -- of the pictures that
  start on the same sheet row, only the leftmost is exported (pure
  ExcelExportPictures-FirstPerRow, unit-tested).
- `gfixRecv.evidence` 0.8.1: `hostPics` uses it.
- profile checklist: the "second file pair BY HAND" line now says the run
  writes those labels (v2.36.0).
- KNOWLEDGE K-30 note, catalog regenerated.

## 2026-10-23 - every file pair's section on the compare sheet gets its labels (excel.label_sections) (v2.36.0)

10/23 FJODWAF1 sends two files (CSV1 / CSV2, STEP:MQFX0020 / MQFX0030).
送信データ labels both of its sets (A3 / B3, A66 / B66), but
GIFTデータvsGFIXデータ got only the first (B3 / G3); the second set's
correl id and STEP name (row 66) were typed by hand. Same gap as JJDSWM51
B26 / G26 (docs/TODO.md).

- new step `excel.label_sections`: set k of a picture stack starts at the
  k-th shape whose role is first / only; its labels go one row above it,
  from the k-th row of the source sheet whose key column holds text
  (`cells` = target column <- source column). A set with no label row on the
  source is left alone and named (warning `label_missing`). Pure planning
  (ExcelLabelSections-Starts / -Plan) is unit-tested.
- `excel.insert_pictures`: the `shapes` output carries the plan entry's
  `role` (first / separator / last / only; blank for a plain path).
- `gfixRecv.evidence` 0.8.0: step `setLabels` after the DF pictures, for
  jobs with two or more file pairs, sets 2..n (set 1 stays with ifName /
  stepName). Profile `layout.evidence.stepName.sectionCells` = B <- A,
  G <- B.
- TODO item closed, RUNBOOK evidence notes, KNOWLEDGE K-32 note, catalog
  regenerated.

## 2026-10-23 - GoAnywhere refresh: aim at the 更新 button itself (findenter:); key recipes gain findenter:<text> (v2.35.1)

10/23 track on CJODWAF1 stopped with wrong_page: the refresh recipe found
詳細, closed the find bar and counted one Tab to the round-arrow button, and
the Enter landed somewhere else. The button carries its own text 更新 (title
and a hidden span), so the recipe now finds that directly.

- key recipes (kernel/Native.ps1 Invoke-EbiKeyRecipe, used by
  browser.wait_for / browser.download_each): new entry `findenter:<text>` =
  Ctrl+F, paste, Enter, Esc. The Enter makes sure the search runs even when
  a paste did not start one (operator's idea); with one match it stays on it,
  with two it moves to the second -- only for a text the page shows once.
- profile gfix-recv `pages.goAnywhere.refreshRecipe`:
  `findenter:更新`, `keys:{ENTER}`, `wait:2500` (was find:詳細 + Tab + Enter).
  ebi.local.json can still override it.
- Test-Steps: Test-EbiKeyRecipe accepts findenter / refuses it empty.
  KNOWLEDGE K-34, RUNBOOK 3 / table updated, catalog regenerated.

## 2026-10-23 - deliver no longer writes the WBS (moved to gfixRecv.wbs, local copy only); plan reads a filtered WBS to the end (v2.35.0)

10/23: the WBS is fine again, but its 最新計画 columns (AF / AG) had come back
as an older version that had been fixed by hand twice. The tool never writes
AF / AG (only AJ / AK / AQ); if it was the tool, the only way is the WHOLE file
saved over a newer one from a stale copy. Not confirmed. Until the WBS steps
are tested on the office PC, nothing automatic touches the shared WBS.

- `gfixRecv.deliver` 0.5.0: the WBS steps (wbsOwner .. wbsSave) and their
  teardown closes are gone; the run ends at deliver = ok and the status line
  says to type the WBS actuals by hand. The plan / wbscheck workflows only
  ever open the WBS read-only and are unchanged.
- new `gfixRecv.wbs` 0.1.0: the same steps (light-violet check, Enter = close
  without saving, reopen, write without the fill, save), but the file is
  `-Var wbsPath=<local copy>` with no default -- without it the run stops at
  the first step (`file.assert_exists`). No `profile` key, so the menu does not
  list it; `-Only` picks the jobs.
- `excel.read_rows`: a sheet saved with a filter on is read down to the
  bottom of the filter range. Ctrl+Up (End(xlUp)) stops at the last VISIBLE
  row: 10/23 the WBS carried someone's filter (27 rows visible, the last at
  4243), so plan never saw SJODJWBV (4276) and `-Only SJODWWBV` said "not in
  any set". A whole-column filter (past row 200000) is not followed (warning).
  Same class of bug as v2.33.1's excel.mark_rows fix. KNOWLEDGE K-33.
- RUNBOOK: `-Only` names must be in one of plan's sets; jobs further ahead
  than `aheadDays` working days need `-Var aheadDays=N` (10/23 for 10/28: 3).
- KNOWLEDGE K-24 (10/23 note, what to find out: where the WBS lives, which
  values came back) and K-32 (AF1 series: one job sends two I/Fs -- watch the
  file counts on the 10/28 AF1 jobs). RUNBOOK 4b step 5 rewritten.

## 2026-10-22 - WBS actuals: checked in light violet first, saved only after Enter and without the fill; formula cells never written (v2.34.0)

10/22: the leader said the WBS lines owned by the operator looked broken.
Whether this tool did it is not confirmed (what "broken" looked like is not
known yet), but two ways it could have are closed, and nothing reaches the
shared file before the operator has looked at it.

### Changed
- **gfixRecv.deliver v0.4.0**: `wbsMark` fills every cell it writes light
  violet (`vars.wbsHighlight` = `#E6D6FF,#D2B9F5,#F3EBFF`, the first one
  not within 24 per channel of a colour on the header rows or the rows
  written, conditional formats included). At the gate `Enter` closes that
  copy WITHOUT saving (`wbsDiscard`), waits for the file again, opens it as
  `wbs2`, writes the same values with no fill (`wbsWrite`) and saves;
  `s` / `q` / anything else closes without saving -- the WBS stays as it
  was. The fill never reaches the shared file.
- **excel.mark_rows**: `highlight` input; outputs `cells` / `highlight`;
  a cell holding a formula is never written (it may show blank), reported
  in `kept`; a date written into a General cell gets `yyyy/m/d` (a serial
  would show as 46316).

### Docs / tests
- RUNBOOK 4b step 5 rewritten; KNOWLEDGE K-24 (10/22). Test-PlanSets:
  formula cells, the colour pick. Catalog regenerated.

## 2026-10-21 - STEP name only warned for multi-file jobs; WBS rows hidden by a filter named (v2.33.1, not released alone: in v2.34.0)

10/21 re-run on v2.33.0: Q/RJODWDBC warned `source_empty` for the STEP
name, but a one-file job has none ("they aren't multi so why step?").

### Changed
- **gfixRecv.evidence v0.7.1**: `stepName` runs for jobs with two or more
  file pairs (warns when 送信データ B3 is empty, as before); `stepNameOne`
  for one-pair jobs copies B3 when it is there and only logs when it is
  not.
- **excel.write_cell**: `warnIfEmpty` (default true) -- false turns the
  keepIfEmpty warning into a log line.
- **excel.mark_rows**: a written row hidden by a filter is marked
  `(hidden by a filter)` in `written` (the WBS gate shows it) and warned
  `rows_hidden` -- the values are there, the filter hides them (10/20: "not
  visible before Enter"); the last row is the larger of Ctrl+Up and the
  used range, so rows under a filter are not "no row".

### Docs / tests
- KNOWLEDGE K-24: the 10/21 review of the 10/20 loss (a second, read-only
  copy in the tool's own Excel while the operator's Excel held the WBS;
  closed by v2.30.0's wait_unlocked / read_only / save check) and what the
  operator can do. Test-PlanSets: hidden-row marking. Catalog regenerated.

## 2026-10-21 - silent mode; HOST line numbers OCR missed at either end read from the pixels (v2.33.0)

Operator 10/21: "add a silent mode ... at least not pops up at front except
need my input". And SJODWDBC on v2.32.5: the HOST shots showed
000001-000019 / 032431-032449, OCR read 000002-000016 / 032432-032444, so
the DF pair was judged "empty lines dropped" and left unaligned.

### Added
- Silent mode: `ebi.ps1 ... -Silent`, or `{ "operator": { "silent": true } }`
  in `<WorkDir>/ebi.local.json` (a menu's child run reads it too; sets
  `EBI_SILENT=1`). Between steps the front goes back to the window the
  operator had before a step took it (`Set-EbiForeground` keeps it in
  `$global:EbiReturnHwnd`; `Restore-EbiReturnWindow`) instead of the
  console; Excel steps no longer raise Excel or hold the view
  (`Show-EbiExcelAt` without -Front, `Get-EbiWatchDwellMs` = 0) and give the
  front back like any other step; the end of the run blinks the console's
  taskbar button (`Send-EbiConsoleFlash`) instead of raising it. Questions
  (gates, prepare, share) still bring the console -- they need an answer.
  Steps that must see or type into a window (Edge, DF capture) still take
  the front for their moment: do not type while they run.
- `Test-EbiSilent`, `Test-EbiProfileSilent` (kernel/Gate.ps1);
  profiles/gfix-recv/operator.json documents `silent`.

### Fixed
- screen.read_line_numbers: the row pitch is a least-squares line through
  the numbers that agree (OCR's whole-pixel tops read a 9.2 px pitch as 9
  or 10, and twenty rows on that drifts a whole row); rows OCR did not read
  at either end of a run are added when the number column's pixels show the
  same ink amount and colour as the rows it did read, stopping at the red
  `****** TOP/BOTTOM OF DATA` line, a blank row, an OCR-read marker line or
  line 1 (`ScreenReadLineNumbers-Grid` / `-Stops` / `-Extend`,
  `Get-EbiBandColors`, `EbiImageMath.BandStats`). SJODWDBC now reads
  000001-000019 / 032431-032449 -> lined up with the 32449-line file.

## 2026-10-21 - read_line_numbers returns one record; a shot with skipped rows stays one run (v2.32.5)

10/21 QJODWDBC on v2.32.4: hostLines failed `contract_violation: Invoke-Step
must return a [hashtable] (got Object[])` -- the new OCR-text save let
Write-EbiTextFile's own result into the output; and pic1 came out as
000001-000004 + 000012-000013 (OCR skipped rows 5..11, the gap split it).

### Fixed
- screen.read_line_numbers: the save is `[void]`.
- ScreenReadLineNumbers-ByRows: a far row starts a new run only when its
  number does not fit the run's "top row = n - row" (+-2); two shots in
  one image (offsets thousands apart) still split.

## 2026-10-21 - picture 1 compare runs; HOST line numbers placed by row position (v2.32.4)

10/21 SJODWDBC on v2.32.2: the picture-1 compare died with "op_Multiply on
Object[]" (in PowerShell the comma binds tighter than *), and the HOST
numbers came out in pieces (000002-000004; 032431-032435, 032440, ...).
The 同一内容 box now sits right (operator's screenshot).

### Fixed
- **Get-EbiStripCandidates** (pure, tested): the sizes B is tried at, each
  element in parentheses.
- **kernel/Ocr.ps1** returns `boxes` (@{ text; y; h } per line).
  **screen.read_line_numbers** places numbers by ROW: the pitch from
  neighbouring numbers, each number votes "top row = n - row", the value
  most agree on wins (at least half, and minLines); misreads and lines
  OCR missed no longer break a run; > 2.5 rows apart = another shot. What
  OCR read is saved next to each variant (`host/picN.ocr.txt` / `.bin.txt`
  / `.neg.txt`, y + text).
- **verify.df_ranges**: a START picture read from 000002..000003 (top line
  missed) still opens a pair when none is waiting for its END picture.

## 2026-10-21 - the 同一内容 box is found in the picture (v2.32.3)

10/21: two hand-measured fixed boxes in a row missed the 同一内容 cell
(first too far left, then into the size grip). Operator: use the pixels.

### Changed
- **excel.insert_pictures** mark `textPanel` + pure `Find-EbiTextPanel`
  (kernel/Layout.ps1) + `Get-EbiGrayRegion` (kernel/Image.ps1): in the
  bottom-right strip of the DF picture (260 px from the right, 22 from the
  bottom, the size grip's 16 px left out) the LAST run of dark text is
  found, and the box goes border to border of the cell around it (the
  nearest mostly-dark column within 40 px each side, else the text +- 4
  px). The fixed x/y/w/h box stays as the fallback when no text is found.
  Checked on the operator's 同一内容 crop: the cell's left border is found.
- Mark `template` (first): the operator's own crop of the cell
  (profiles/gfix-recv/assets/df-same.png, 93 x 14) is searched for in the
  same strip (the C# BestDiff, mean grey difference <= 40) and the box is
  where it sits; then textPanel, then the fixed box.

## 2026-10-21 - picture 1 compare: the GIFT picture stretched to the new one's size (v2.32.2)

RJODWDBC (2-line file): HOST shot 000001-000002 "could not be read" (fewer
than 3 numbered lines), the same job read 9.25 ("not sure"), the 同一内容 box
ran into the size grip. Also fixed here:
- screen.read_line_numbers `minLines` 3 -> 2; verify.df_ranges: a single
  HOST shot lines up when the file runs 0..maxExtra lines past it (one DF
  picture of the whole file).
- screen.compare_strip `okMax` 8 -> 12 (first real reading of the same job:
  9.25; ngMin stays 25).
- layout.df.marks[1] w 91 -> 64.
- **The receive-log label follows its source** (file.extract_blocks
  `sourceLabels` / `defaultLabel` -> output `label`; layout
  `labels.receiveLogBySource`): a block cut from the unzip log is labelled
  GFIXReceiveUnzip.log, not GFIXReceive.log (operator 10/21).

10/21 MJODWWBV on v2.32.1: the same job still read DIFFERENT (46.29). The
GIFT side's picture 1 is the same range drawn about 5 % taller (same
width): scaling it to the new one's height alone squeezed its columns.

### Fixed
- **Compare-EbiPngStrip**: B is first stretched to A's exact width AND
  height (x +-2 %, y +-3 %), the job cells slid +-12 px / +-8 rows; then,
  as before, B at A's height in its own proportions across every column.
  The reason line names the fit that won (`fit x1.00/y0.95`).
- **screen.compare_strip `saveBase`** (evidence: `capture/<job>/pic1cmp`):
  `.a.png` = the cells compared, `.b.png` = the best place found in the
  GIFT picture -- what a person checks when the verdict looks wrong.
- **Get-EbiSheet** (kernel/Excel.ps1): the sheet by name first, then a walk
  of the sheets, up to 4 tries 0.5 s apart -- 10/21 QJODWDBC: recvMark was
  told `no sheet "GFIX受信結果"` right after recvLog wrote 154 lines to it
  (Excel busy, inferred). A sheet that is really missing costs 1.5 s more.

## 2026-10-21 - picture 1 compare searches for the cells; HOST OCR sized for the recognizer (v2.32.1)

10/21 FJODWWBV: the same job read "DIFFERENT (difference 52.21)" -- the two
pictures have other margins and sizes, so a fixed place compared text one
or two pixels apart; and none of the 3 HOST shots gave a line number.

### Fixed
- **Compare-EbiPngStrip**: the job cells of the data rows (excel.snap_list
  `bodyFrom`: under the two header rows) are SEARCHED for across the other
  picture -- every column, +-8 rows, at 0.94..1.06 of the height-matched
  size -- and the least mean grey difference is the score. The search runs
  in a small C# helper (`Get-EbiImageMath`: Gray / DarkShare / BestDiff /
  Threshold, plain C#, unit-tested on Linux too).
- **screen.read_line_numbers**: each picture is cut to its left 1400 px and
  scaled to fit 2500 px before OCR (`Get-EbiOcrFrame`,
  `New-EbiOcrVariants`; a wide shot is beyond what the Windows recognizer
  takes -- inferred), then read as it is, thresholded black on white, and
  as a negative; the reading with the most trusted lines wins. A picture
  OCR could not run on now says why in the run log.
- **The 同一内容 red box** (layout.df.marks[1]): x 117 / w 112 -> 94 / 91
  -- it also covered the right part of 移動 (KJODWWBV screenshot; rough).

## 2026-10-21 - picture 1 checked by the job column's pixels, not OCR (v2.32.0)

10/21: the picture-1 OCR check read the job name wrong every time
(MJ00JOAC for MJODJDBC, GAOMWAV for KJODJWBV) and drew a false red line.
Operator: compare the pixels of the same part -- the ジョブ column -- of the
new GFIX snap with the GIFT side's picture 1.

### Added
- **screen.compare_strip** + `Compare-EbiPngStrip` / pure
  `Get-EbiStripGeometry` (kernel/Image.ps1): the second picture scaled to
  the first one's height, the same strip of both, softened to half size,
  the mean grey difference -> ok (<= okMax 8) / ng (>= ngMin 25) /
  unknown; a blank strip or a picture that does not fit is unknown. The
  thresholds are first guesses: the gate line and gate.json carry the
  score.
- **excel.snap_list `jobFrom` / `jobTo`**: where the job column sits
  across the snap (0..1 of its width).
- **excel.export_pictures `only`**: export just the n-th picture.

### Changed
- **gfixRecv.evidence** (0.7.0): pic1Ocr / pic1Job replaced by gfixPic1 +
  giftPic1 (picture 1 of each receive-result sheet) -> pic1Cmp; the gate
  reason / alert and gate.json use it. screen.ocr / verify.find_token stay
  in the catalog.

## 2026-10-21 - DF END picture runs to the file's end; red boxes hidden for OCR (v2.31.2)

10/21 KJODWWBV again: HOST 007550-007568, but 007568 sits under a red box
in the group, OCR read up to 007567, and the file has 7568 lines -- v2.31.1
called that "empty lines dropped" and lined nothing up.

### Fixed
- **verify.df_ranges `maxExtra`** (2): the DF file may run up to 2 lines
  past the HOST's last line - 1 (a trailing line the HOST does not show,
  or a last line OCR missed); the END picture then runs on to the file's
  last line (KJODWWBV: DF 07549-07568, 20 lines). Further off -- or the
  HOST longer than the file -- is still not lined up.
- **excel.export_pictures `hideMarks`**: in a group, the shapes that are
  not pictures (red boxes) are hidden while it is exported and shown again
  right after, so a box over a line number no longer hides it from OCR.

## 2026-10-21 - HOST shots in a Ctrl+G group are read too (v2.31.1)

10/21 KJODWWBV: `exported 0 of 0 picture(s) of 送信データ` -- the HOST shots
were one grouped shape, which v2.31.0 skipped, so the DF pictures stayed
16 / 17 (HOST 1-19 / 7550-... wanted 18 / 21-ish).

### Fixed
- **excel.export_pictures**: groups (Ctrl+G), embedded / linked OLE objects
  and canvases are exported too, one image each; no picture at all is
  warning `no_picture` naming the sheet's shapes and their types.
- **screen.read_line_numbers**: one image may hold several shots -- the
  numbers are split into runs of consecutive lines (a real jump starts a
  new run), each a range of its own. Inside a run a misread number is
  corrected (the first and the last too: a shot always lists lines one
  after another); runs 1-3 apart are one listing with a line OCR missed.
  The negative copy is now read every time and the better result kept.

## 2026-10-21 - DF pictures lined up with the HOST pictures on 送信データ (v2.31.0)

10/21 MJODWDBC: the HOST shots are 19 lines (000001-000019, 005666-...),
the DF pictures were the usual 16 / 17 lines (00001-00016, 05668-...).
Operator: a file pair has only a START and an END HOST picture, and the
END one always runs to the last line.

### Added
- **excel.export_pictures**: every picture of a sheet -> pic<n>.png,
  top-to-bottom (Export-EbiShapePng, 3x; read only).
- **screen.read_line_numbers**: Windows OCR (en-US) of each picture, the
  numbers that START a line (look-alikes folded); a negative copy is read
  when the picture as it is gives none (`Invoke-EbiInvertPng`, the HOST
  shots are light on black). Trusted only when the numbers run one after
  another (one misread outvoted; first and last must agree).
- **verify.df_ranges** (pure): per DF pair, from its HOST pictures (a
  picture from 000001 opens the next pair): DF line = HOST line - 1, the
  first picture shows `start.last - 1` lines, the END picture
  `finish.last - finish.first + 1`. When the HOST's last line - 1 is not
  the file's line count (the send data had empty lines the receive side
  dropped -- the operator's third pattern) nothing is lined up: `free`,
  the usual pictures. Unreadable / missing HOST pictures: `default` + a
  red line on the evidence gate.
- **screen.launch_capture `plans` / `reuse`**: an align plan starts the
  window at height / heightEnd moved 18 px a line and the fit makes it
  exact; an earlier shot that exists and showed the lines wanted
  (firstLines / lastLines) is kept instead of running DF again.

### Changed
- **gfixRecv.evidence** (0.6.0): hostPics -> hostLines -> dfRanges ->
  dfShots (DF again with the track pairs, track's pictures reused when
  they already match) -> dfPlan. gate.json keeps the ranges and shots.

### Docs / tests
- KNOWLEDGE K-30; TODO HOST-range card closed (office check open).
  Test-GfixRecvSteps: line-number parse (header ignored, O/0, outvoted
  misread, bad last), df ranges (19-line, 17-line, empty lines dropped,
  one picture, two pairs, unreadable), shot plan heights 468 / 530,
  reuse. Catalog regenerated.

## 2026-10-21 - DF first picture height 432, measured (v2.30.5)

### Fixed
- **layout.df.height 458 -> 432.** The operator's height sweep (2 px steps
  on the office PC): the first view shows 16 clean lines only at about
  430-434; 458 showed 17 lines + 6 px of the 18th (the 10/20 upper picture
  加瀬さん sent back). The END view always shows one line fewer than the
  window holds (the row under the last line stays blank): 17 lines at
  464-480, so heightEnd 476 stays. 476 - 18 was the wrong derivation.
  `_fit_doc` holds the measured table; the fit (v2.30.3) still checks
  every capture.

### Docs / tests
- KNOWLEDGE K-28: cause measured, not inferred. Test-GfixRecvSteps: the
  heights sit in the measured ranges.

## 2026-10-21 - GoAnywhere refresh counted from 詳細, not 5 Tabs (v2.30.4)

### Fixed
- **pages.goAnywhere.refreshRecipe**: find 詳細, Esc, one Tab, Enter. The
  old recipe (find フィルタリングする, Tab x5) only reached the refresh
  button while プロジェクト名 held a value: the 3rd Tab is the x that clears
  that chip (operator 10/21 screenshot), so with the filter empty the 5th
  Tab is the menu button. v2.30.3's `_refresh_doc` ("a collapse icon")
  was wrong and is replaced.

## 2026-10-21 - DF pictures fitted to their line count; line counts no longer hold track (v2.30.3)

10/21 SJODWSPN: after the 10/20 rerun 加瀬さん asked to put the FIRST
DF picture back -- only the END picture was to change. The first height
458 was derived (476 - 18), never seen; 429 = 15 lines and 476 = 17 lines
put the window chrome at 153..159 px, so 458 most likely showed 16 lines
plus 11..17 px of the 17th (inferred, not measured).

### Fixed
- **screen.launch_capture `fitStrip`**: each first / END capture counts
  the text bands of the line-number strip and resizes the window until it
  shows exactly the lines wanted -- the first picture min(16, lines), the
  END picture `linesEnd` (17) -- and nothing of the next line (a shorter
  last band = a cut line). Whole lines at a time when far off, then 6 px
  steps; the keys of the view are sent again after each resize; a height
  that had to change carries to the next pair. Not fitted after 8 tries:
  the capture is kept with warning `fit_failed`. `shots` now carry
  firstLines / lastLines / firstHeight / lastHeight, and the run log line
  says them (put the real heights into layout.json once seen).
- gfixRecv.track `df` passes `fitStrip` = `layout.df.marks[0].lastInk`
  (the strip the red box already uses) and `linesEnd` 17.
- **Line counts from the bytes** (`Get-EbiByteLineCount`, kernel/LogText.ps1):
  10/21 QJODWDBC, track printed `downloaded ... (2243081 bytes)` and then
  sat there until Ctrl+C. `file.download` / `file.list` `countLines`
  decoded each file with ConvertFrom-EbiMixedBytes only to count it; a
  Shift_JIS file fails strict UTF-8 on every line and is walked byte by
  byte (200 KB took 6.8 s on pwsh 7 here; 2.2 MB on PS 5.1 is minutes).
  Now LF bytes are counted (same count as before for every ending; 0x0A
  is never inside a UTF-8 / CP932 character): 2 MB in 0.02 s.

### Docs / tests
- KNOWLEDGE K-28, K-29; TODO HOST-range card updated. Test-GfixRecvSteps:
  fit plan (17th line, a sliver, short, far short, cut first band) and the
  lines wanted per view. Test-LogText: byte line count = text line count
  for every ending, BOM, a 2 MB CP932 CSV under 10 s. Catalog regenerated.
- pages.json `_refresh_doc`: why the GoAnywhere refresh is Tab x5.

## 2026-10-20 - a rerun after a review NG redoes the later phases; DF END view Down x2 (v2.30.2)

10/20 SJODWSPN: the DF pictures were NG again; the operator cleared the row,
ran track again, and the menu's LOOKS DONE ALREADY panel (Enter = mark ok)
put evidence back to ok from the 10/19 gate.json, so evidence never ran.

### Fixed
- **Stale records** (kernel/Dashboard.ps1): a phase's `doneFile` older than
  an EARLIER phase's `doneFile` (track.json newer than gate.json) no longer
  counts as done -- the menu does not offer to mark it ok, and the self
  check `k` reports `stale` (ok but an earlier phase was run again) -> clear.
  Rows named by hand: the LOOKS DONE panel's Enter is "run again".
- **DF END view**: `keysEnd` End, PgUp, Down, Down (operator 10/20: with one
  Down the 17-line picture started a line early; 00045-00061 is right).
- **excel.write_cell `keepIfEmpty`**: an empty source cell leaves the target
  as it is with warning `source_empty`; evidence G3 (STEP name from
  送信データ B3) uses it -- a JOD book's blank B3 had blanked G3.
- **verify.record_counts**: no start message (the row's time was used) ->
  nothing to compare, no `count_disagree` warning.

### Docs / tests
- KNOWLEDGE K-27. Test-Dashboard: stale / looks-done with a redone track.
  Test-GfixRecvSteps: counts without a message. Catalog regenerated.

## 2026-10-20 - every save answers the save dialogs; mark_rows reads its writes back (v2.30.1)

10/20 follow-up: the WBS has its classification registered, so the save
dialog was not what lost the AK dates; before Enter at the WBS gate the
values were already not visible (a filter on, the operator thinks).

### Changed
- **`Get-EbiSaveDialogs`** (kernel/Excel.ps1): `excel.close`, `excel.tidy`
  and `excel.append_row` given no `dismissDialogs` use the profile's
  `layout.saveDialogs`, else `layout.evidence.saveDialogs` -- no save step
  can forget the Esc.
- **excel.mark_rows**: every written cell is read back; one still empty
  is `write_failed` naming the cells (nothing saved yet: look, then r).

### Docs / tests
- KNOWLEDGE K-24 updated with the operator's account. `Test-PlanSets`:
  the dialog fallback.

## 2026-10-20 - file.wait_unlocked (the operator's isWbsReady.bat as a step); menu k = self check (v2.30.0)

10/20 feedback 3 and 4: shared workbooks came back read-only with nobody
named; things that needed a hand (a verdict with no file behind it, an
empty GIFT folder, a delivered row whose earlier columns were blank, the
WBS saying done while the worklist did not) had to be found by eye.

### Added
- **`file.wait_unlocked`** (modules/file): opens the file read+write with
  no sharing every `everySec` (default 60); while that fails it prints who
  holds it (Excel's `~$` owner file) and waits; `q` / `Esc` stops;
  `timeoutMin` (default 30, 0 = until free) -> `locked` (transient, r
  waits again); `openWhenFree` opens it in its own program.
  `workflows/util.waitWbs.json` is the .bat: `ebi.ps1 run
  workflows\util.waitWbs.json -WorkDir <W> -Profile gfix-recv`.
- gfixRecv.deliver waits for the review check sheet (30 s) and the WBS
  (60 s) before opening them; gfixRecv.evidence v0.5.2 waits for each
  evidence book (10 s, 10 min) before opening it.
- **Menu `k` (self check)**, files and worklist only: a verdict ok but its
  `doneFile` gone (-> clear), blank but its `doneFile` there (-> mark
  ok), a column's new `needFiles` globs all empty while the next phase is
  not done (gift: `DATA/GIFT/<J>|<W>/*.csv` -> clear gift), the last
  verdict ok with earlier ones blank (-> mark ok). Enter fixes them all.
  `w` runs **`gfixRecv.wbscheck.json`** (read-only): WBS AK filled but not
  finished here / finished here but WBS AK blank, shown, nothing written.

### Docs / tests
- KNOWLEDGE K-13 (10/20), K-25 the picture check stays strict (operator:
  a wrong picture did happen; a person decides), K-26 the self check.
  RUNBOOK menu keys. Tests: `Test-Steps` (owner file, free / held file,
  one look, no file), `Test-Dashboard` (the four kinds, the WBS report,
  menu k).

## 2026-10-20 - deliver writes the WBS actuals on both task rows of your own rows, checks the save really reached the file (v2.29.3)

10/20 deliver said `wrote ... AK=2026-10-20` and `saved=True` for three
jobs, and the WBS had nothing in AK.

### Fixed
- **excel.close**: a workbook with changes must leave a newer file after
  `Save()`; if the file is unchanged and Excel still calls it dirty, the
  step fails `save_failed` (the workbook stays open: save by hand, then r)
  instead of reporting saved. A save dialog (the classification add-in)
  can cancel a save without an error.
- **gfixRecv.deliver v0.3.0**: the WBS save answers the save dialogs with
  Esc (`dismissDialogs`, as the check sheet does).

### Changed
- **gfixRecv.deliver v0.3.0**: the WBS rows written are B = 受信, G =
  修正後実施 AND 結果まとめ, P = the operator (owner / owner<-other /
  other->owner, the plan's `verify.owner_pattern`). AJ = AK = the day asked
  once (Enter = today, `10/21` works), AQ = the hours asked once (Enter =
  0.1, written as a number). Blank cells only, as before.
- **excel.mark_rows**: a `where` value may be a list (any of);
  `whereMatch` (column -> regex on the cell text); `numberColumns`; a date
  typed as M/d takes this year.

### Docs / tests
- KNOWLEDGE K-24. `Tests\Test-PlanSets.ps1`: both task rows, own rows only
  (someone else's -> not found), M/d, AQ as a number, a hand-typed AJ kept.

## 2026-10-20 - resume asks a person again; PASTE takes the pasted message or "5件 13:30"; the 10/20 holes in KNOWLEDGE (v2.29.2)

10/20 receive day feedback (LJ / MJ / SJODWSPQ; the plan's times were not
the day's: MJODWSPQ planned 11:30, ran 13:30).

### Changed
- **Runner `-Resume`**: a `human.*` step completed before the resume is
  asked again, not replayed from the ledger (line: `answered before this
  resume: asked again`). The resumed track had replayed the wrong start
  time 11:30 and failed the same way; only "forget + new run" let the
  operator type 13:30. Other completed steps are replayed as before.
- **human.paste**: at the prompt the operator can also type or paste the
  start message itself (a time may follow: `<message> 13:30`), or the
  counts by hand (`5件 13:30`, `13:30 815件、46件`). Only the pattern's
  named groups are read, so Teams reaction lines ("2 件の いいね!") are
  not counts; a message for another job is refused naming both. No time
  in it = now. New input `countsGroup` (default `counts`). The panel is
  one answer per line, and the Enter line says the row's time may be the
  PLAN. Any other text is now checked like the clipboard instead of "not
  understood".

### Docs
- `docs/ebi-dance/KNOWLEDGE.md`: K-18 resume replayed the wrong answer,
  K-19 PASTE answers (and: multi-line text pasted into the console splits
  into several answers -- copy in Teams, then Enter), K-20 a verdict
  edited by hand without its sidecar, K-21 the start time is the only link
  between a GoAnywhere row and a job (no job name on the row, near-identical
  test data, HOST runs a job every 15 min), K-22 DATA\GIFT lives under
  paths.bix, K-23 whose job: WBS, not the mapping owner column. Checklist
  items 9 and 10.

### Tests
- `Tests\Test-Runner.ps1`: a human.* fixture is counted twice across a
  resume while a fake step next to it is replayed.
- `Tests\Test-GfixRecvSteps.ps1`: message + time, message alone, reaction
  lines, typed counts (one / two files, time before or after), a time alone.

## 2026-10-20 - human.pick: one picked name is still a list (gift could not download a single GIFT file) (v2.29.1)

First office run of the v2.29.0 gift phase (LJODWSPQ): picking ONE file
(`F202609140003`) failed at the download with `input_invalid: input
'names' expects list, got string`, on every retry.

### Fixed
- **human.pick**: `picked` was built with `$x = if (...) { ... } else { ... }`,
  and a PowerShell if-expression unrolls a one-element array to the bare
  string (and an empty one to null). All three places now wrap it,
  `@(if (...) { ... })`, so one pick is a one-element list and "0 =
  nothing today" an empty list. Plan was not hit only because its picks
  usually hold several jobs.

### Tests
- `Tests\Test-PlanSets.ps1`: a one-name pick is an IList that passes the
  registry's `list` input check; `0` gives an empty list, not null. Both
  fail on v2.29.0.

## 2026-10-20 - plan picks today's jobs from sets (today / late / ahead), a gift phase finds missing GIFT files on Jenkins, the board and phases take today's rows only, hold, mark ok by hand, deliver writes the WBS actual dates (v2.29.0)

From the 10/19-10/20 WBS (DETOUR-GFIX-001.10): jobs done early on 10/16
kept their planned start 10/20 (plan would have run them again), the DBC
jobs late since 10/15-10/19 were never offered, and every earlier day's
unfinished row counted as pending everywhere.

### Added
- **`table.day_sets`**: the WBS rows (planned start / end AF / AG, actual
  start AJ) sorted against the worklist into today / late (21 days back) /
  ahead (2 working days) / others' today / mapping.xlsx only / on hold.
  Done rows (AJ set, or every verdict ok here) are not offered: one
  "done already" line lists the ones planned today or later (an AJ typed
  by mistake shows there). A late row whose track is ok keeps its GFIX
  date when picked (logs / evidence continue that day); every other picked
  row runs today. Outputs the sets, three recommended presets and info.
- **`human.pick`**: two screens. First: the presets (1 = today, Enter;
  2 = today + late; 3 = today + the next working day) or typed names /
  parts of names (`DBC`), `-NAME` drops one, `h NAME` holds, `0` nothing,
  `q` stop. `m`: every set numbered with a note per name, `b` back. Every
  answer is read back and confirmed with Enter.
- **`excel.mark_rows`**: per-key values into the matching rows of a shared
  sheet (key column + where columns), blank cells only, dates as real
  Excel dates; reports written / kept / not found; never saves.
- **gfixRecv.deliver v0.3.0**: after every draft is sent, the WBS receive /
  修正後実施 row of each job gets AJ = its GFIX date and AK = today; shown
  before saving (Enter = save, s = leave it).
- **Worklist roles `day` and `hold`, verdict `doneFile`** (PROFILE-SCHEMA
  6.1b). The runner takes only rows whose work day is today (fallback
  column for older rows) and never a held row; `-Only` names rows past
  both, **`ebi.ps1 run -AllDays`** past the day (WORKFLOW-SCHEMA 3).
  gfix-recv: `WORKDAY` (fallback GFIX_DATE), `hold`, doneFile =
  capture/gfix/<W>/track.json / logs.json / gate.json.
- **Board / menu (`ebi.cmd`)**: the table is today's rows; under it the
  held rows, earlier days not finished (with what is done), later days,
  and a count of earlier rows all ok. Enter = the next step. `m` marks a
  verdict ok by hand, `h` holds / releases (rows by name or part of one,
  columns by number). Before a phase runs: LOOKS DONE ALREADY (the
  phase's file is there, the cell blank -> Enter marks ok) and EARLIER
  DAYS, NOT FINISHED (t = today too, h = hold). The phase prompt takes
  parts of names and `a` = every day.
- **gfixRecv.gift** (new phase between plan and track; worklist columns
  `GIFT_DATE`, `GIFT_TIME`, verdict `gift`): a job whose DATA/GIFT/<J>
  (or <W>) folder has files is ok at once; for the others the Jenkins
  data/report list is read and **`verify.time_candidates`** takes the
  entries in GIFT run time -2..+13 min -- the expected number (FileCount,
  else one) is downloaded without asking (`human.pick autoPick`), anything
  else is a pick (the window, then that day by hour, each file with its
  time). No GIFT date -> no_date (fill mapping.xlsx and r, or s).
- `verify.filter_records emptyOk`: nothing matching is an answer.
- `human.pick` outputs `pickedCount` / `any`; a number with a leading zero or
  past the last choice is read as part of a name (`0026`).

### Changed
- **gfixRecv.plan v0.5.0**: reads every receive / 修正後実施 row (AF, AG,
  AJ added), `sets` -> `pick` -> upsert of the picked rows (WORKDAY =
  today) and the held ones (`hold`); mapping.xlsx adds time / count to the
  picked rows (its own jobs come as the "mapping.xlsx only" set). The
  WBS-vs-mapping compare step is gone (the sets show both).
- plan's resetOnChange also clears `deliver` (a job back on another day
  kept an old deliver = ok).
- **gfixRecv.plan v0.6.0**: mapping.xlsx is read whole (M / N GIFT date /
  time added); today's rows (GFIX date = today) still give time / count,
  every picked job gets its GIFT date / time; the next line says gift.
- table.day_sets: **AJ is not proof** (10/20 office run: AJ typed in the
  morning for M/SJODJSPQ, by mistake for K/LJODJDBC). Done = the worklist
  says so; an AJ closes a row only when the worklist never had it and the
  date is before today, otherwise the row is offered with "WBS AJ MM/dd".
- **`plan -Only A,B`** = the pick panel's answer (`{{run.only}}`, new run
  field; human.pick `answer`): any set, read back, Enter. Before, plan
  ignored -Only and took only AF = today rows of the operator -- the
  10/21 jobs and the ones the WBS gives to someone else never reached
  the worklist ("-Only ...: not in the worklist" in track).
- table.day_sets: a row whose LAST verdict (deliver) is ok counts as done
  even when a column added later (gift) is blank; plan passes
  carryField = track.

### Office PC
- Not run yet on Windows: the plan panel on the real WBS, the menu keys,
  and the WBS write (shared workbook opened read-write). docs/TODO.md.
## 2026-10-20 - logs / evidence: a lost track.json / logs.json sends the row back to its earlier flow (v2.28.1)

10/20 receive day: gfixrecv.csv said MJODWSPQ track = ok, but
`capture\gfix\MJODWSPQ\track.json` was not there. logs stopped on a FAILED
panel (file_not_found), and track would not take the row again (not
pending: track = "ok"), so the only way out was editing the CSV by hand.

### Changed
- **gfixRecv.logs v0.3.1 / gfixRecv.evidence v0.5.1**: the sidecar of the
  earlier flow is read without failing; when it is not there, that flow's
  column is set back to pending (`table.set`, blank) and the row is skipped
  (`flow.require` -> not_met -> skip) with one line naming the command to
  run (`run gfixRecv.track -Only <job>, then this flow again`). logs checks
  track.json; evidence checks track.json and logs.json. Other rows of the
  same run go on. status / menu then show the row as track (or logs)
  pending, and the next track run picks it up.

### Tests
- `Tests\Test-GfixRecvLostArtifact.ps1`: runs the first steps of the
  SHIPPED logs / evidence workflows (real modules, real gfix-recv profile)
  on a temp gfixrecv.csv: the row without its sidecar is skipped and its
  verdict cleared, a row with it goes on and keeps ok.

## 2026-10-19 - deliver: all rows, one check, all drafts, one check (workflow "after"); evidence first office run fixes; track brings Teams to the front (v2.28.0)

First office-PC run of the v2.27.0 evidence workflow (QJODWSPN, 10/19).

### Added
- **Workflow `after` section** (WORKFLOW-SCHEMA 1.2): runs once after every
  selected row has been through `each`, only when the run was neither
  cancelled nor aborted; `{{run.doneKeys}}` = the rows `each` finished ok
  (lint: only in `after`). Not ledgered (re-runs on -Resume, like setup).
  Lint no longer counts a release under `when` as certain, so teardown can
  release the same name again.
- **gfixRecv.deliver v0.2.0** (10/19 feedback: a confirm per row was too
  many): `each` writes every job's check-sheet row WITHOUT saving; `after`
  then asks ONCE with Excel in front (Enter = every row right -> save +
  close), makes every review-mail draft at once, brings every draft window
  to the front and asks ONCE (Enter = all sent -> every job deliver = ok).
  `s` at the first question saves nothing; `s` at the second keeps the
  saved rows and leaves deliver pending (the next run finds the rows and
  marks the jobs ok without new drafts). Profile `layout.checkSheet`:
  `checklistRows` / `checklistSent` replace `checklist`.
- **`human.gate` `front`**: window title parts or process names; every
  match comes to the front once the panel is drawn (`Select-EbiWindowsByText`,
  `Show-EbiGate -FrontAfter` now takes several handles).
- **`human.draft_mail` `valueList`**: one draft per entry; output `subjects`.
- **`table.set` `keyList`**: the same value on every listed row, one flush;
  one unknown key changes nothing.
- **`excel.close` `dismissDialogs`**: the classification dialog a save
  opens is answered with Esc, as excel.tidy / excel.append_row do.
- **`human.share` `front`**: once the reply is on the clipboard, the
  window whose process name or title matches this regex comes to the
  front (the panel is still answered in the console). gfixRecv.track
  passes `layout.share.front` = `ms-teams|^Teams$|Microsoft Teams`
  (10/19 feedback: the Teams window had to be found by hand every job).
  No match = a warning. `Show-EbiGate -FrontAfter` does the switch.
- **Lint**: a `{{steps.<id>.out.<field>}}` reference must name an output
  the step's manifest declares.
- **Watching the evidence book fill** (10/19 feedback: "the camera only
  jumps when a step starts"): `excel.write_lines`, `excel.highlight`,
  `excel.place_picture` and `excel.insert_pictures` scroll Excel to what
  they just wrote / filled / placed and hold it there a moment
  (`Show-EbiExcelAt -Dwell`, `EBI_WATCH_MS`, default 700, 0 = off); the
  runner no longer pulls the console back in front between Excel steps.
- **`excel.insert_pictures` `replace`**: with a tag, an earlier run's own
  pictures and boxes (`verifyPic_<tag>_*`, `verifyMark_<tag>_*`) are
  deleted first, so a rerun on a finished book replaces the Jenkins / DF
  pictures instead of stacking a second copy on top (10/19). Pictures put
  there by hand are never touched. gfixRecv.evidence sets it on `jkPic` and
  `dfPics`.

### Fixed
- **DF picture line range vs the HOST picture** (10/19 review NG on
  SJODWDB6, check sheet row 341, cell B35): the DF window 1133 x 429 showed
  15 lines on the operator's PC (00112-00126), not 16. Measured on the
  operator's fixed picture: 18 px a line, 476 high = 17 lines. The HOST
  screen shows 17 records and HOST line n = DF line n-1, so the first DF
  picture is now 458 high (16 lines = HOST 000001-000017) and
  `screen.launch_capture` resizes to the new `heightEnd` 476 before the END
  view (17 lines = the HOST's last 17, e.g. HOST 000111-000127 -> DF
  00110-00126). The END key recipe is now End, PgUp, Down ONCE (the
  operator, 10/19; it was Down x2). Both heights are unchecked on the
  office PC.
- **gfixRecv.evidence `look` gate** asked for `steps.excelSnap.out.png`,
  an output `excel.place_picture` never had (`input_invalid` after the
  book was already saved); now `steps.listSnap.out.png`. The new lint
  check finds exactly this.
- **`excel.snap_list`** failed every attempt with `contract_violation:
  Invoke-Step must return a [hashtable] (got Object[])` right after
  "snapped B4:O125": the temporary chart's `ChartObject.Delete()` in the
  `finally` block returns a value, and output in `finally` joins the
  function's return. Now `[void]`.
- **`Export-EbiShapePng`** (kernel/Excel.ps1, used by `excel.copy_picture`
  savePng) had the same un-voided `Delete()`: its result became an array,
  `$x['ok']` read as false and the copy was reported `png_not_saved` with
  an empty message. Likely the open "png_not_saved cause" from 10/16; to be
  confirmed on the office PC.
- **Runner, teardown**: a teardown step that releases a session resource
  which was never registered (setup failed before the step that opens it
  -- 10/19: `paths.gfixList` still the placeholder, so `excel.open` never
  registered `list`) is now `skipped` ("nothing to release: ...") instead
  of failing `session_missing` and asking a second time. The run still
  reports the setup failure. Tests\Test-Runner.ps1 covers it.

## 2026-10-16 - gfix-recv evidence: picture 1 snapped from the GFIX list, on to SNDFILE when rows repeat; the STEP name (v2.27.0)

加瀬さん's 10/13 review of JJDSWM10 (check sheet rows 326-328, NG), with
ニンヌ's fixed JJDSWM51 as the model.

### Added
- **`excel.snap_list`**: filter the overview workbook (paths.gfixList,
  sheet + header labels in layout.json `evidence.list`) to one job on its
  送信 / ジョブ column and snap the rows to a PNG the old ExcelSnap.ps1
  way (CopyPicture with the xlScreen/xlPrinter x bitmap/picture
  fallbacks, chart export). Columns are found by the two header rows
  (group + sub label), never by letter. When two or more of the job's
  rows are the same in every column from "from" to the job, the snap runs
  on to 元ファイル(SNDFILE) (`extended`); a different IF番号 is not a
  repeat. The filter is cleared again; the workbook is opened read-only.
- **`excel.place_picture`**: put a PNG at a cell at native size, replacing
  the picture already at that cell (`atCell`, so a rerun ends with one) or
  the sheet's first picture (`first`, put where it was; a Ctrl+G group
  above it is reported).
- `excel.write_cell trim`.

### Changed
- **gfixRecv.evidence 0.5.0**: picture 1 of GFIX受信結果 (B3) is no
  longer a copy of GIFT受信結果's picture 1 but the fresh snap from the
  GFIX list (`list` opened read-only in setup, closed in teardown;
  `listSnap` -> `excelSnap` at B3). When the snap ran on to SNDFILE,
  GIFT受信結果's picture 1 is replaced by the same snap (`giftSnap`).
  The picture-1 OCR reads the snap itself. New `stepName`: GIFTデータvs
  GFIXデータ G3 = 送信データ B3 (the STEP name, trimmed) -- the first
  section only; a second file pair's section is still labelled by hand.
- **New setting**: `paths.gfixList` in ebi.local.json (the GFIX一覧.xlsx).
  The source sheet is `GFIX送受信一覧(BIX)` (the workbook also has a
  `GFIX送受信一覧`; operator, 10/16). Checked against the real header rows
  4/5 (Tests/fixtures/gfix-list-bix-header.json, labels only): B..O, on to
  R (元ファイル(SNDFILE)); JJDSJM51 / JJDSJM10 repeat, CJODJSPQ does not.

## 2026-10-16 - gfix-recv: menu / status fixes from the first office run of the dashboard (v2.26.2)

Office run 10/16 (the four 10/20 jobs pulled forward: track, logs,
evidence, deliver all done; the dashboard and menu used for real for the
first time). Open findings stay in docs/TODO.md.

### Fixed
- **The menu showed nothing while a phase ran, then printed it all as ONE
  line** (`Invoke-EbiMenu`: the child's output landed in `$code`), so a
  track gate or deliver's "sent?" question could not be seen. The child
  now runs through `Start-Process -NoNewWindow -Wait` in the same console
  (live output, the gate reads the keyboard), arguments quoted by the new
  pure `ConvertTo-EbiProcessArgument`; the line after it is words
  (`Format-EbiMenuRunResult`: done / stopped with a failure / cancelled),
  not "exit code 0 (0 ok, 1 failed, 3 cancelled)".
- **A broken `ebi.local.json` read as "no profile has its worklist"**
  (`Find-EbiDayProfiles` skipped a profile it could not read). The board
  now says "could not read the profile(s) -- fix this first: <profile>:
  <file>: not valid JSON ...".
- **A bare double-click on `ebi.cmd` with nothing remembered ran in the
  tool folder.** `ebi.ps1 menu` asks "Which work folder?" (type it or drag
  the folder into the window; Enter alone quits), and status / menu refuse
  the tool folder as the work folder by name.
- **A fresh work folder (no worklist yet) could not open the menu that
  runs plan.** When exactly one profile has a plan workflow
  (`Get-EbiPlanProfiles`: a no-source workflow + a profiles/ folder;
  today gfix-recv) it is used: an empty board that says run plan.
- **NEXT said "track" before plan had run** (the earlier days' rows stay
  in the worklist). New `worklist.dashboard.dateColumn` (gfix-recv:
  GFIX_DATE, both `2026/10/9` and `2026-10-14` forms read): no row dated
  today -> "no row is dated today (<date>) -> run plan first", after an
  unfinished run and before everything else.
- **Totals cut to `ok ~`** under a four-letter column: verdict columns are
  as wide as their totals.
- `status` / `menu` warn about arguments they do not use
  (`status workflows\x.json -Only K` ran as a plain status, silently).
- **deliver mail template:** a `.json` holding sendj4mail.bat's base64
  `#==TEMPLATE_JSON==` body (what was pasted on 10/16) reads as the
  template; base64 that is not one says "point paths.mailTemplate at
  sendj4mail.bat". A missing setting file (`file_not_found` naming
  ebi.local.json / `paths.`) gets its own FAILED hint instead of "an
  earlier flow did not produce this file".
- **Picture export errors had no reason** (4 x `png_not_saved ... pic1.png:`
  with nothing after the colon on 10/16). `Export-EbiShapePng` names the
  stage that failed (activate sheet / copy shape / add chart / activate
  chart / paste into chart / export) and the exception type and HRESULT
  (new pure `Format-EbiExcelError`), activates the sheet first and falls
  back to `Chart.Pictures()` like EvidenceImageExport.ps1. The cause
  itself is still to be read on the next evidence run.

### Docs
- RUNBOOK.zh.md 0.5: four verdict columns, the plan-first NEXT, type
  today's names at the Excel_NAME prompt (old rows are pending too), the
  work-folder question, the live child output.
- docs/TODO.md: the 10/16 findings (done / open), the GIFT-file-from-
  Jenkins design facts, deliver in two passes, a sent .msg as the mail
  template, raising the console / Teams.

## 2026-10-15 - gfix-recv: fewer lines than the Teams count is normal; ask the operator for defaults (v2.26.1)

### Changed
- **`verify.record_counts shortOk`** (gfixRecv.track `vars.countsShortOk`
  = true): a received file with FEWER lines than the start message's count
  is expected on this work -- the HOST side counts a record the file does
  not carry (usually 1; 2 or more when empty lines are dropped too; the
  operator, 10/15, after R 1件 -> 0 lines, S 127件 -> 126). It is still
  shown `lines(count)` in the Teams reply, but no `count_disagree`
  warning; `matched` stays true and the new `short` output says by how
  many lines. More lines than count + header is still a disagreement.
  `-Var countsShortOk=false` restores the strict check for one run.

### Docs
- `INTERVIEW.md` 6.5 / `KNOWLEDGE.md` checklist item 8: before writing a
  workflow, ask the operator which DEFAULTS they want (what Enter means,
  stop or only flag, retries, an old run, number tolerances) and tell them
  where each is changed; the RUNBOOK gets a "defaults you can change"
  table (5b). K-10 closed with the operator's answer; K-05 notes the
  current behaviour is an accepted, adjustable default.

## 2026-10-15 - gfix-recv: review-request delivery, picture-1 check, see what Excel is doing, hints on FAILED (v2.26.0)

Office feedback after the 10/15 receive day (R/S done; docs/ebi-dance/KNOWLEDGE.md
keeps each finding as a K-entry for whoever writes the next workflow).

### Added
- **`gfixRecv.deliver`** (worklist column `deliver`): for each job whose
  evidence is ok -- if the evidence book is already on the review check
  sheet (Check Sheet_J4, column F; listed by hand, like R/S on 10/14) it
  counts as requested: no draft, no question, deliver = ok. Otherwise one
  Outlook **draft** per job from the operator's mail template
  (`paths.mailTemplate`: a .json, `sendj4mail.bat` itself -- its
  `#==TEMPLATE_JSON==` section -- or a .msg/.oft); the operator sends it
  and answers Enter; only then is the check-sheet row written (B date,
  C JAVA, E J4内部ﾚﾋﾞｭｰ, F file name, G owner, H reviewer) and saved.
  `s` writes nothing. Nothing is ever sent by the tool.
- Steps: **`human.draft_mail`** (token -> value in subject / text / HTML,
  To / CC override, drops a stray space between "_" and the token -- the
  10/15 template read "_ MJDSWM39.xlsx"), **`excel.append_row`** (append
  under the last used row unless the key is listed; `checkOnly`; date
  columns formatted like the row above; save with the classification
  dialog answered; a retry after save_failed saves its own unsaved row),
  **`screen.ocr`** (Windows OCR, kernel/Ocr.ps1; no OCR on the PC =
  ok with available=false), **`verify.find_token`** (expected name in OCR
  text, look-alikes O/0 I/1 S/5 B/8 folded; ok / ng / near-miss unknown +
  a red `alert`). `file.find` also returns the hit's file `name`.
- **Evidence: picture 1 is checked.** The Excel snap copied to B3 is
  exported (`excel.copy_picture savePng`), OCR'd, and its job column must
  be the row's J name; a different name is drawn red on the GATE (the run
  never stops for it). A Ctrl+G group at or above picture 1 on
  GIFT受信結果 is reported too (`group_shape`: picture #1 may not be the
  one a person sees first).
- **GATE checklist + red alerts.** `human.gate` takes `checklist` (shown
  as `check:` lines; evidence: `layout.evidence.checklist`) and `alert`
  (drawn red, every wrapped row). Evidence writes the automatic verdict
  and the operator's answer side by side to `capture/gfix/<W>/gate.json`.
- **Watch Excel, stop between steps.** Steps that write a visible workbook
  bring Excel to the front and scroll to the row being written
  (`Show-EbiExcelAt`). q / Esc pressed in the console while a step runs ->
  a STOP? panel before the next step (y cancels; teardown runs).
- **FAILED panel hints.** A `hint:` line per known failure id / HRESULT
  (`Get-EbiFailureHints`: window title = the active tab; 0x800AC472 =
  Excel busy because someone clicked in it; read-only = who holds it ...).

### Changed
- FAILED panel: **Enter = r for a transient failure** (window not in
  front yet, Excel busy), Enter = s otherwise (10/14 made it s for all).
- UNFINISHED RUN panel: **Enter = n** (new run); one line per run with its
  start time; a run from another day is drawn red ("<- another day"): its
  ledger replays by job name (TODO: key it per day).
- Evidence / deliver retry `write_failed` (4x, 1.5 s doubling) and
  `save_failed` (3x) before asking -- the 10/15 `0x800AC472`.

## 2026-10-14 - gfix-recv: GoAnywhere columns read by header; a filter never passes everything; owner filter for the day (v2.25.1)

### Fixed
- **GoAnywhere list read by its own header line.** On 10/14 the view had
  no 実行ユーザー column; the grammar read cells by position, so every
  column after the status moved left: startTime read the end time and
  endTime read the seconds ("3.52"). The Receive span then came out empty,
  an empty `within` window passes (kernel/Rules.ps1), and the Jenkins
  filter kept 2183 of 4019 files; the track started downloading old
  files (2025-09, 10-09) into `DATA\GFIX\CJODWDB6`. The `delimited`
  parser now takes an optional `header` (`match`, `columns` title ->
  field, `required`): when the header line is in the text, cells are read
  by title; a column the page does not show reads blank; a header missing
  a required column (key / folder / startTime / endTime) stops the parse
  as `grammar_invalid` naming the column. Leading empty header cells are
  dropped (the 10/13 page's header starts with a tab, its rows do not).
  No header line -> the positional `fields` as before. Pages of 10/08
  (user column, no resolved), 10/13 (both) and 10/14 (resolved, no user)
  all read correctly.

- **groupEnd with nothing opened.** On 10/14 the evidence run skipped a
  job with no `track.json` before `excel.open` (its only item); the
  group's `close` (once: groupEnd) still ran, failed `session_missing`,
  asked the operator, and the run ended FAIL with every item fine. When
  no once:group step produced outputs for the group, its groupEnd steps
  are now skipped with "nothing was opened for group ...".

- **operator.owner now keeps other owners' jobs out of the day.** On
  10/14 the owner was set, yet a colleague's three jobs still came up in
  track / logs / evidence: the plan filtered the WBS by owner, but
  mapping.xlsx (everyone's jobs) still added rows, and the day workflows
  never looked at the owner. Now (a) the plan writes the WBS owner cell
  into the worklist's Owner column, (b) with an owner set, mapping.xlsx
  only refreshes jobs already in the worklist (`table.upsert` `addNew`),
  (c) the runner leaves out pending rows whose owner column names someone
  else (blank owner kept, `-Only` not filtered) and prints which.
- **Evidence log label never above row 8.** A smaller Excel snap put the
  GFIX受信ログ label on row 7 (CJODWDB6 / FJODWDB6); `excel.write_lines`
  takes `minRow`, the layout profile sets `evidence.logMinRow` = 8.
- **FAILED panel: Enter = skip this item** (it answered nothing before).

### Added
- **`verify.filter_records`**: `window_missing` -- a `within` condition with
  an empty window is a stop outside a dry run, never "keep every record";
  `span_unreadable` -- `spanFrom` set, records matched, times do not
  parse (names the values it saw).
- **`file.download`**: `maxFiles` (0 = no limit); more names than that is
  `too_many` and nothing is fetched. The track sets 10.
- Fixture `Tests/fixtures/gfix-recv/goanywhere-list-nouser.sample.txt`
  (the 10/14 page) and the regression tests for all of the above.

### Operator note
- `ebi.local.json`: the owner is `"operator": { "owner": "..." }` (nested).
  A dotted key `"operator.owner"` is a different key and is ignored.

## 2026-10-13 - gfix-recv: the day dashboard and one entry point (v2.25.0)

### Added
- **`ebi status`** -- the day in one read-only screen (80 columns, the
  Gate.ps1 style) over the profile's worklist: one row per key with the
  columns the profile asks for and the verdict of every phase (`ok` / `NG`
  / `-`), totals per phase, the unfinished runs (`Find-EbiUnfinishedRuns`)
  and a NEXT section -- resume first, then NG rows ("clear the cell and
  rerun evidence"), then the earliest phase with rows waiting, then the
  one `ebi.ps1 run ...` line to type. After the first full office day
  (10/09, 10/12) the operator read progress by opening `gfixrecv.csv` in
  Notepad; this replaces that.
- **`ebi menu` + `ebi.cmd`** -- the entry point: the dashboard, then a
  numbered phase list (`r` resume the unfinished run, `c` blank one row's
  verdict for a redo, `s` redraw, `d` doctor, `q`). A phase asks for an
  optional key list (`-Only`), warns about rows whose earlier phase is
  not ok yet (evidence before logs -- the workflow refuses them itself),
  then PRINTS the very same `ebi.ps1 run workflows\<x>.json -WorkDir ...`
  line the runbook shows and runs it in a child PowerShell (ebi.ps1 calls
  exit), coming back to the menu after. The last WorkDir / profile are
  remembered in `.ebi/menu.json` next to ebi.ps1 (git-ignored), so the
  double-click asks nothing. With no console (redirected stdin,
  `EBI_NO_ASK=1`, DryRun) it draws once and quits.
- **`kernel/Dashboard.ps1`** -- the pure halves (`Get-EbiDayPhases`,
  `Get-EbiDashboardColumns`, `Get-EbiDashboardModel`, `-Totals`, `-Next`,
  `Format-EbiDashboard`, `New-EbiRunCommand`, `Read-EbiMenuAnswer`,
  `Get-EbiMenuPhaseWarnings`), the loader (`Read-EbiDashboard`), the one
  write (`Clear-EbiWorklistVerdict`, atomic) and the loop
  (`Invoke-EbiMenu`, reader and runner injectable). Nothing project-
  specific: the phases are the workflows whose `profile` matches, ordered
  by their `source.select.field`'s position among the worklist columns
  (a workflow without a source -- plan -- first); the shown columns come
  from the new optional `worklist.dashboard.columns` (gfix-recv: JOB,
  GFIX_DATE, GFIX_TIME, FileCount), else every non-key non-verdict column
  that fits. Wide (Japanese) characters count as two console cells when
  the workflow titles are cut to 80. `Tests\Test-Dashboard.ps1` (106
  checks, including `ebi.ps1 status` / `menu` in a child PowerShell).
- **README rewritten around the pain point, Japanese first, then English,
  then Chinese.** The first picture is now the evidence workbook as the
  tool fills it (`docs/images/gfix-recv-evidence-sheet1.png`: job log one
  line per cell, yellow marks, the GFIXReceive.log block, the Jenkins
  screenshot with the red box on the received file's row), then a
  side-by-side GIF (`gfix-recv-zoom.gif`: left the internal page, right
  the workbook -- filter, find the row, snap, get the job log, paste it
  line by line, the target lines turn yellow, a zoom on the computed
  width, the Jenkins red box), a GIF from the three internal pages to the
  filled sheets (`gfix-recv-evidence.gif`) and the DF sheet
  (`...-sheet2.png`). All of
  it is fictional data on mock pages (a transfer-hub job list, a file-server
  listing, a diff window, drawn in HTML), with the page names, job names,
  file-name formats, sheet names and log formats changed from the site's
  (Before / After instead of the real system names); the CI container has no Excel, so the sheets
  are HTML drawn from the output of the SAME pure functions the Excel steps
  call (`Get-EbiHighlightEndColumn`, `Get-EbiListEntryRects`,
  `Resolve-EbiAnchoredRect`, `Get-EbiLogBlocks`) on the shipped
  `profiles/gfix-recv` layout. The dashboard pictures
  (`gfix-recv-status.png`, `gfix-recv-menu.gif`, PowerShell 7, a dry run)
  come second.

## 2026-10-13 - gfix-recv: the first two-file day's feedback (v2.24.0)

The old build (6c28e94) ran the whole 10/13 day, two-file jobs included
(JJDSWM10: 2 Receive rows, 2 downloads, 2 pairs, 4 DF pictures, 2 job
logs). The operator's seven findings, each with a test:

### Added
- **`verify.owner_pattern` + `profiles/<p>/operator.json`**: the plan's
  owner filter is a setting, not a regex in the workflow. `operator.owner`
  (set per machine in `ebi.local.json`) becomes the WBS owner-cell regex
  (name / name<-other / other->name, the OwnerFilter rule); EMPTY = no
  filter, every owner's rows of the day, said out loud at the start.
  `gfixRecv.plan` 0.3.0. (Finding 1.)
- **A start time that is off no longer polls to the timeout twice.**
  `browser.wait_for` takes `nearAny` (the minutes of a wider window) and
  reports `found`: when the deadline passes without the job's window but a
  nearby minute is on the page, it returns instead of failing;
  `verify.nearest_time` (new, pure) proposes the nearest row's start time
  with its offset, and a `human.gate` asks (Enter = go on with it and write
  it back to `GFIX_TIME`, s = skip the item -- `human.gate` gains
  `skipFails`, so s really leaves the item). A page with no nearby row still
  times out as before (r = read again). `pages.goAnywhere.nearBefore /
  nearAfter` (7 / 18 min = the window +-5). (Finding 2.)
- **`excel.open` names who holds the workbook**: Excel's `~$<name>.xlsx`
  owner file next to a workbook opened read-only is read for the user name
  (UTF-16, else ANSI) and the failure says "JP0xxxxx has it open; ask them
  to close it, then r". (Finding 3.)
- **`d` at the UNFINISHED RUN prompt** forgets the listed runs
  (`Set-EbiRunsAbandoned`: run.json finished + abandoned, the folder kept)
  so runs from other days stop being offered every morning. (Finding 4.)
- **`progress.status` prints `next:`** -- each of the four workflows ends
  with the command to run next (track after plan, logs after track with
  the same-day reminder, evidence after logs). (Finding 5.)
- **`verify.record_counts`**: the start message's per-file counts
  (`送信予定:815件、46件`, `startPattern` group `counts`) give the number of
  files to expect (`expectFallback` for the Receive rows, the Jenkins
  files and the GIFT folder -- before, the first number, 815, would have
  been taken for a file count) and, once the files are downloaded, are held
  against each file's line count (equal, or one header line more, or an
  empty transfer as an empty file / one empty line). The Teams reply now
  ends with ` (受信データ:815件、46件)`; a file that disagrees shows
  `lines件(count件)` (`0件(2件)、1件(4件)`) and the run warns
  `count_disagree`. track.json keeps `sendCounts` / `receivedCountsText` /
  `countsMatched`. (Finding 7.)

- **A job that failed on the OPEN side stops the track at once and says
  so** (10/13 JJDSWM41: GoAnywhere showed its Send row with a red status
  icon, and the HOST team was told by hand). The icon is not in the page
  text, so the operator adds the view's 解決済み (resolved) column, which
  reads `No` on a failed row and blank elsewhere: the grammar gains a
  `resolved` field (`optionalTail` 1 in the delimited parser, so pages and
  archives without the column still parse), the page fingerprint requires
  the column (never blind), and the new `verify.assert_each` runs the rule
  table `rules.goAnywhereJob` over the job's rows: any `No` is `ng`. Then
  the Jenkins read, download, compare and DF steps are skipped, the Teams
  reply is 「OPEN側で異常終了でした。」+ the row + the GoAnywhere picture
  only, and the row is checkpointed `track = ng`. `logs` / `evidence` open
  with the new `flow.require` (a value that is not what the item needs ->
  `not_met` -> the item is skipped with one line) so a failed job is
  passed over instead of failing step by step. gfixRecv.track 0.8.0, logs
  / evidence 0.3.0.

### Fixed
- **Two transfers logged at the same time** (JJDSWM10: START A, START B,
  END A, END B) cut block A at START B (`block_incomplete`) and left END A
  inside block B. `Get-EbiLogBlocks` runs each block to its OWN END past
  other STARTs (a START with no END still closes before the next START);
  `file.extract_blocks` writes overlapping blocks once as one span in log
  order and warns `block_interleaved` instead. The sheet content for
  10/13 is unchanged (the span was already contiguous); the flags are now
  right. (Finding 6.)
- The PASTE panel shows the row's date (`YJDSWM40 (2026-10-09) 開始
  10:45:20`), so a pending row left from another day is recognisable.
  `excel.insert_pictures`' `box_not_placed` says a 0-line listing has no
  last line to box (the 0-byte transfer case). `gfixRecv.track` 0.7.0.
- Closed from the 10/13 workbooks: the compare sheet's B3 is one IF name
  per workbook (JJPCRS12) for two files too, and the DF stack (picture,
  wave, picture per pair, one blank row between) matches; the TODO card is
  dropped, the runbook says so.

## 2026-10-13 - gfix-recv: a job of several files, checked before the first FileCount = 2 day (v2.23.2)

The 10/13 receive day is the first with two-file jobs (JJDSJM10 x2, JJDSJM51
x2 in mapping.xlsx). The chain was written for n files per job but had only
ever run with one; these are the places a second file would have surprised
the operator, each with a unit test on a two-file fixture.

### Fixed
- **The GoAnywhere screenshot could stop short of a two-file job's rows.**
  `screen.row_region` was given `matched` (how many rows this job has) from
  `first`; a row of another job between the first Receive and the second
  pushed the last one out of the picture. `verify.filter_records` now also
  reports `last` and `extent` (first..last, other rows included) and the
  track captures `extent` rows.
- **Two files of equal length paired in the wrong order read as two
  mismatches.** The GIFT side is listed by file name, the GFIX side by
  arrival (`F` + time); when the HOST sent them in the other order every
  pair differed although every file arrived intact, and the operator was
  asked to judge two DF pictures full of differences. `file.compare` takes
  `repairByContent`: when pairs differ and each differing GIFT file has
  exactly ONE identical GFIX file among the differing ones (no file claimed
  twice), the pairs are re-wired and compared again; the result is ok with
  a `repaired_by_content` warning in the run summary, the moves in the
  reason, and `repaired` / `pairs` (with `repairedFrom`) in the outputs.
  Two identical GIFT files, or a file that matches nothing, are never
  re-paired (that would be a guess): the ng stands and the gate asks as
  before. The track's DF step and track.json now take the pairs from
  `file.compare` (`pairsAsListed` keeps the original pairing).
- **The Teams message's send count was read and then ignored.**
  `verify.filter_records` and `file.list` take `expectFallback`: the
  message's `送信予定:n件` stands in for a worklist row whose `FileCount` is
  -1 (no mapping.xlsx row), and when both are known and differ an
  `expect_disagree` warning says so (`FileCount` wins). `file.list` gains
  `expect`: a GIFT folder with one file of two is named right there
  (`count_mismatch`, a warning -- the pairing step still decides).
- `gfixRecv.track` 0.6.0 wires the three; `RUNBOOK.zh.md` section 2b
  walks a two-file job through plan / track / logs / evidence and marks the
  one thing still unknown (the compare sheet's B3 holds one IF name; a
  送信データ with two is adjusted by hand until a sample shows the layout).

## 2026-10-09 - gfix-recv: first office-PC test run fixes (v2.23.1)

### Fixed
- **DF rule corrected by the leader (10-12): 16 lines a picture.** <= 16
  lines one picture; 17..32 the second after PgDn (from line 17); more
  the END view (End, PgUp, Down x2). Window back to 1133 x 429. Workbooks
  whose HOST pictures show 19 lines are an exception, checked by hand
  for now.
- **Review feedback (10-12): DF pictures follow the 19-line rule; log labels bold.**
  One DF picture shows 19 data lines (the HOST team's evidence does);
  `screen.launch_capture` gains `screenLines` / `linesField` / `keysMid`:
  <= 19 lines one picture, 20..38 a second picture starting at line 20
  (Ctrl+Home, PgDn), more the END view (operator's recipe: End, PgUp,
  Down x2). DF window 1133 x 485 (estimated from 429 = 16 lines and 449 =
  17 lines; check the first capture). `excel.write_lines` takes
  `labelBold`: the GFIX受信ログ / GFIXReceive.log labels are bold.
- **Resume replayed workbook edits that were never saved.** An evidence
  item stopped before `excel.tidy` (the save) left the book on disk
  unchanged, but `-Resume` replayed `excelSnap` / `jobLog` / ... from the
  ledger, so the re-opened book would have been saved without them. A
  ledgered step that edits a `workbook` session (effects not pure/read)
  and comes AFTER the item's last step with `saved = true` now runs again
  (`Get-EbiLastCommitIndex`, Ledger.ps1); edits before a save still
  replay. Unit + runner tests (the runner test fails without the fix).
- **evidence opened (and pasted into) the real book for jobs with no
  track / logs yet** (10-12: today's 4 jobs, `track.json` missing ->
  `excelSnap` already in the book, then `jobLog` failed). `file.read_json`
  takes `mustExist` + `missingHint` (failure `file_not_found`); evidence
  requires track.json and logs.json, logs requires track.json -- before
  any workbook is opened.
- **GFIX files downloaded gzip-compressed** (10-12: SJDSWM40 /
  YJDSWM40 `F2026100900xx.csv`, 770 bytes on Jenkins, saved as 478 bytes
  starting `1F 8B`; DF showed one garbage line, file.compare said ng).
  `file.download` asks .NET to undo any Content-Encoding and, as a second
  guard, decompresses a body that starts with the gzip signature unless
  the name is `.gz` (`FileDownload-Gunzip`).
- **`excel.tidy` home cell**: `cell` + `cellFor` (sheet-name prefix ->
  cell). gfix-recv leaves every sheet on A3, the 送信⇒ / 受信⇒ sheets on
  A1 (`layout.evidence.homeCell` / `homeCellFor`).
- **`-Only` said nothing about the keys it did not run** (10-12:
  `-Only JJMRWE6C,JJMRWE6F,JJMRWE6K` -> "1 of 6 rows selected", then
  `-Only JJMRWE6F,JJMRWE6K` -> 0, no reason). `Select-EbiWorklistRows`
  returns `onlySkipped` and the runner prints each one: "not pending:
  track = "ok" (clear the cell to redo it)" or "not in the worklist".
- **A 0-byte transfer got no DF picture** (JJMRWE6C/6F/6K: GFIX
  `F202610090025.csv` 0 bytes, `pairs` empty, `dfShots` empty, evidence
  sheet without DF). `Select-EbiFilePairs` left a file whose line count
  had no partner unpaired, so DF never ran. Now, when as many files are
  left over on each side, they are paired by arrival order as `unknown`
  (the reason names both line counts; the gate asks), so every transfer
  is captured. `excel.stack_plan` warns `no_pictures` instead of leaving
  the DF area silently empty.
- **Every evidence save stood still on the office add-in's
  文書分類/機密区分の登録 window** (all 6 books, 2026-10-12: the run waited
  between `tidy` and the gate until the operator pressed Esc). `excel.tidy`
  takes `dismissDialogs` (title parts); while `Workbook.Save()` blocks, a
  background runspace (`Start-/Stop-EbiDialogWatch`, Native.ps1) brings
  such a window to the front and sends Esc -- only once it IS the
  foreground, so the key cannot land elsewhere. Answered dialogs are
  logged; one that never came to the front is a warning (the operator
  answers it as before). gfix-recv: `layout.evidence.saveDialogs`.
- **The runner's `front` field never worked** (since the foreground rule):
  it converted the whole `$Ctx.Session` entry (`@{ kind; value }`) to a
  handle, got Zero, and fell through to "console back" -- so the console
  was raised over the page right before every `front` screenshot (second
  evidence run: still 2 ink rows). `Get-EbiSessionHandle` (Gate.ps1) reads
  the entry's value; an unresolved front, or one that does not come to the
  front, now prints a `[warn ]` instead of passing silently.
- **`gfixRecv.evidence` boxed nothing on the Jenkins screenshot**
  (`screen.list_rects: not_found`, first evidence run, SJDSWM40). Two
  causes: `jkShot` had no `front`, so the foreground rule put the console
  back over Jenkins before the screenshot (2 ink rows found); and the text
  read waited for `参照`, which is on every row, so a half-loaded ~4000-row
  list was copied. The read now sends F5 once (`jkF5`), then waits for the
  page footer `endText` (全てのファイルをzipで) with Ctrl+End only;
  `jkEnd` scrolls to the end once more and `jkShot` carries
  `"front": "jk"`. `screen.list_rects` now says why nothing was placed
  (not in the page text / row N from the bottom vs M rows in the picture)
  and that a retry reads the same inputs.
- **Test fixtures that are `.log` files never reached git** (`.gitignore`'s
  `*.log`), so `Test-LogText` / `Test-GfixRecvSteps` failed on every fresh
  checkout. Re-included under `Tests/fixtures/**` and kept byte-exact
  (`.gitattributes -text`: the receive-log sample mixes UTF-8 with CP932).
  The job-log samples no longer carry the real host and service-account
  names.
- **`verify.parse_text`** counted the lines of an unrecognised page with
  `(... | Where-Object ...).Count`, which throws under StrictMode when one
  line (or none) survives -- an unrelated page crashed the step instead of
  failing with `no_records`. Regression test added.
- **`Check-Encoding.ps1`** read every file as text on Windows PowerShell 5.1
  (`-Include` is ignored with `-LiteralPath`) and flagged the profile's
  `wave.png` as corrupted; it filters by extension itself now.

- **`<WorkDir>\ebi.local.json` saved by Notepad as "ANSI"** (Shift_JIS)
  was read as UTF-8, so every Japanese segment of the share paths became
  U+FFFD and `excel.open` reported the WBS as not found. The overlay now
  falls back to CP932 when its bytes are not valid UTF-8 and prints a
  warning (`Read-EbiJson -AllowCp932`; every other JSON stays UTF-8 only).
- **`gfixRecv.plan` dropped WBS jobs with no mapping.xlsx row without a
  word**: the first real run found 6 jobs in the WBS, none in mapping.xlsx,
  the gate was answered ok and the run ended OK with an empty worklist.
  The plan now builds the worklist from the WBS alone (W name = J name with
  the 5th character J -> W, `verify.derive_fields`; GFIX_DATE = today;
  FileCount -1 = not known); mapping.xlsx rows dated today only add
  GFIX_TIME / FileCount and jobs the WBS does not list. The WBS/mapping
  difference is shown, no longer asked.
- **`gfixRecv.track` no longer needs a scheduled time**: the operator copies
  the HOST team's Teams start message and presses Enter (`human.paste`); the
  moment of Enter is the job's start (or a time typed from the leader's
  schedule), the message names the job (checked against the item) and its
  send count (kept in track.json). `s` skips the item (operator_skip ->
  policy skip). The "finished" Enter stays as the second prompt.

- **The worklist is the place to set times**: `human.paste` takes the row's
  `GFIX_TIME` on Enter (no message needed; `n` = now), a live start is
  written back to `GFIX_TIME` (`saveTime`), and the track uses the row's
  `GFIX_DATE` instead of the run date (time window, Jenkins date) -- so a
  rerun, a whole day run afterwards, or an old day is an edit of
  gfixrecv.csv.
- **Jenkins page text read empty** seven times in a row on the first office
  run: `Read-EbiPageText` waited a fixed 400 ms after Ctrl+C, too short for
  a list of thousands of rows. It now waits until the clipboard holds the
  text (up to 8 s).
- **The first bring-to-front failed** (`foreground_lost` right after the
  operator pressed Enter in the console): `Set-EbiForeground` tries three
  times and taps Alt before a retry, which lifts Windows' foreground lock.
- **Questions waited behind the browser**: the runner remembers the console
  window at start and every gate panel brings it back before reading.

- Second office run (all six jobs replayed from gfixrecv.csv times):
  - **The GoAnywhere refresh walked to another page from the second refresh
    on**: re-pasting the same text into the find box starts no new search,
    so Esc left the focus where it was and the Tabs went elsewhere. The box
    is emptied before pasting. The deselect CLICK after reading is gone for
    GoAnywhere too (a find drops the selection instead; a fixed-pixel click
    can hit a link off 100 % display scale).
  - `browser.wait_for` stops at once with `wrong_page` when a read lacks the
    page's own texts (`expectPage`) instead of pressing keys on a wrong page
    for two minutes; a time window already over (`settledAfter`) is decided
    by one read; q / Esc in the console stops the wait (Ctrl+C killed the
    whole run).
  - **DF captured an old DF window** left open: `screen.launch_capture`
    never takes a window that was there before the start unless its title
    shows this pair's file names.
  - **GIFT folder**: `file.list alsoDirs` / `createIfMissing` / `requireFiles`;
    the track tries DATA/GIFT/<J name> then <W name>; with neither it creates
    the J-name folder and stops (no_files, retryable) so the operator can
    drop the files in and answer r. (An M-as-5th-character guess shipped for
    an hour -- wrong, the operator's names are J or W.)
  - `k` on the PASTE panel keeps the row's time (it took now and wrote it
    back over 10:30:25); only a time decided now or typed is written back
    (`fresh`).
  - The DF window must show this pair's file names in its title before it
    is captured, whichever way it was found -- matched by file STEM, since
    DF cuts a long title ("...F202610090033.cs]", office run 3: DF opened,
    no capture). The track closes every DF window before each start
    (`closeOthers`), so the only DF window is the new one.
  - **file.compare said ng where DF said 同一内容** (JJMRWE6L, "first
    difference at line 1"). Each file is now decoded in its ONE encoding
    (`ConvertFrom-EbiTextBytes`: valid UTF-8 throughout, else Shift_JIS --
    GIFT writes Shift_JIS, GFIX UTF-8), the characters CP932 and JIS-mapped
    converters disagree on are folded (`ConvertTo-EbiJisNeutral`: minus,
    wave dash, double bar, cent/pound/not, dash), and a remaining difference
    names line, column and both code points. The exact cause on that pair
    is not confirmed yet (both files start with the same Shift_JIS bytes).
  - **gfixRecv.logs, job logs**: the job page's download button is pressed
    with Enter right after the find (the two Tabs walked past it); a file
    with the job number already in the downloads folder (downloaded by hand
    after a failed try) is taken instead of waiting for a NEW one; after a
    timeout the list page is put back so r starts from it; every job prints
    what it is doing ([n/N] opening / waiting up to Ns ...) and q / Esc in
    the console stops the wait.
  - **Foreground rule in the runner** (operator: "only the page that is
    needed in front, the console otherwise, so I can do other things while
    it runs"): before each call, a call's new `front` field (a window
    session) is brought in front -- the GoAnywhere screenshot uses it --; a
    step that needs `foreground` brings its own window; any other step
    after one that put a window in front puts the console back (quietly).
    The console is always in front when the run ends.
  - JJMRWE6L: `fc /b` says the GIFT and GFIX files are byte-identical, so
    the "ng" was not a real difference; the compare is per-file-encoding
    now and names column + code points if it ever says ng again.
  - Back to the job list with the page's own return control (Tab Tab Enter,
    `pages.goAnywhere.jobLogBackKeys`), never the browser's Back: the list
    is a posted form and Alt+Left showed "resend the form?" (ERR_CACHE_MISS).
  - **Questions behind other windows**: the console is brought back with an
    input-queue attach as the last resort, its taskbar button blinks if even
    that fails, and a short beep says a question is waiting.
  - The PASTE panel says "the row has a start time, Enter uses it" on a
    rerun instead of the copy-the-Teams-message text; the setup panel is a
    numbered checklist (and asks to close old DF windows).

### Added
- `verify.derive_fields` (constant / copy / regex rewrite of a field on
  every record) and `human.paste` (clipboard message + regex + the moment);
  catalog 69 -> 71.
- `excel.open` failures report the `readOnly` that was asked for (the gate
  showed `readOnly: False` for a read-only open that never happened).

### Changed
- **`Tests\Run-Tests.ps1`** shows a progress bar (phase, suite n/N, failures
  so far) and never stops to ask: it sets `EBI_NO_ASK=1`, which the gate
  panel, the runner's fallback prompt and `ebi grammar tune` treat like a
  redirected console (an error is skipped, a confirm is yes, and the line
  says so). Outside the test run nothing changes.

## 2026-10-08 - ebi-dance first new job: GFIX receive verification (gfix-recv) + the P4 steps it needed (v2.23.0)

The first job built on the new engine instead of a phase script: the
GIFT -> GFIX receive side on OPEN. Four workflows, one profile, 32 new steps
(catalog 37 -> 69). Written in the cloud (no Windows / Excel there): the pure
half is unit-tested on the operator's real samples, the COM / SendKeys half
is static-checked and dry-run only -- the office PC run is the first real one
(guide: `docs/gfix-recv/RUNBOOK.zh.md`).

### Added
- **`workflows/gfixRecv.plan`** -- today's jobs: WBS rows (受信 / 修正後実施 /
  担当 厳 with OwnerFilter's arrow rule / 最新計画 開始 = today) united with
  the operator's mapping.xlsx rows whose GFIX date is today; a difference
  between the two stops at a gate. -> `gfixrecv.csv`.
- **`workflows/gfixRecv.track`** -- per HOST job: wait for the Teams "正常終了",
  refresh GoAnywhere with its own 更新 button (Ctrl+F -> Esc -> Tab x5 ->
  Enter, never F5), pick the job's rows by the scheduled time, capture the
  "part above" for Teams, find the received report file in Jenkins by the
  Receive time span, download it into DATA\GFIX\<W-job>, pair it with the
  GIFT-side file(s) by line count + arrival order (never a guess), compare
  line by line, capture DF (first screen; Ctrl+End too past 16 lines), and put
  the reply text + pictures on the clipboard for Teams.
- **`workflows/gfixRecv.logs`** -- end of day: GFIXReceive.log (+ Unzip, a 404
  is fine) kept raw and converted to SJIS; GoAnywhere / Jenkins overview
  texts; each Receive job's log downloaded through the page; the transfer file
  names read out of them.
- **`workflows/gfixRecv.evidence`** -- the evidence workbook laid out like the
  delivered sample: Excel snap copy, job log + yellow rows, the transfer's
  GFIXReceive.log block + yellow rows, Jenkins snap + red box (row found from
  the blue link-text bands counted from the bottom), GIFTデータvsGFIXデータ
  (B3 from 送信データ!A3, DF captures, wave, last-line-number and 同一内容 boxes),
  A1 on every sheet, save, a final look gate.
- **`profiles/gfix-recv`** -- pages / grammar / rules with real-sample
  fixtures (`ebi profile check` green), layout measured off the sample
  workbook, `paths.json` placeholders (real values in `<WorkDir>\ebi.local.json`).
- **Steps** (STEP-CONTRACT, DryRun-tested): excel.ensure_app / open / close /
  quit_app (P4-01), read_rows, write_cell / write_lines (P4-06), highlight,
  insert_pictures (P4-08 + P4-10 boxes), copy_picture, stack_plan, tidy;
  file.download (P4-19 without a browser), wait_for_download (P4-13), move
  (P4-14), convert_encoding, read_text, list, extract_blocks, compare;
  screen.find_window, row_region, find_ink_rows, list_rects, launch_capture;
  verify.filter_records, time_window, pair_files, compare_sets; human.share;
  browser.download_each; table.upsert.
- **kernel**: `LogText.ps1`, `Layout.ps1`, `RichClip.ps1`, `Excel.ps1`;
  Native.ps1 window enumeration / visible bounds / WM_CLOSE / rich clipboard /
  key recipes; Image.ps1 ink counts; `run.date / dateSlash / mmdd / toolDir`;
  profile file `paths.json`.

### Changed
- `browser.wait_for` takes an optional `refreshRecipe` (run before every read).
- `screen.capture_window` takes `bounds = visible` (DWM frame, no invisible
  border strip).
- `verify.parse_text` under DryRun with no page text goes on with no records
  instead of failing, so a dry run walks the whole workflow.
- The DryRun harness fakes the session inputs of a step that also registers
  a resource (excel.open consumes an excelApp and provides a workbook).

- Review fixes before the first Windows run: `Set-EbiForeground` no longer
  un-maximizes a maximized window (SW_RESTORE only when minimized);
  `browser.wait_for` gained `containsAny` and `deselectAt` (a blank-point click
  after Ctrl+A -- Esc does not clear an Edge selection, so screenshots and the
  blue-ink row detection were taken over a highlighted page); the find recipe
  no longer presses Enter (it jumped to the second match); rooted paths are
  normalized; visible-bounds math falls back to GetWindowRect at non-100% DPI;
  the mixed decoder tries strict UTF-8 first and walks only the refused lines
  byte by byte (600 KB log: ~15 s -> ~1 s); `excel.read_rows` finds the last
  row with Ctrl+Up instead of UsedRange; `table.upsert` `resetOnChange`;
  `screen.launch_capture` `windowTitle` fallback; `screen.list_rects` warns
  when the bottom band is not one pitch below the next.

### Notes
- The batch logs write a full-width colon in SJIS inside UTF-8; it now decodes
  as the colon. Evidence pasted the old way showed `_xDC81_F` there.

## 2026-09-22 - GiftMqProcessTime: the run could freeze with no output (v2.22.2)

The operator pressed Enter at the capture prompt and the run went silent --
no capture, no error, no exit. Reported twice.

### Fixed
- **A stray click could freeze the console.** `Click-GiftMqPageCenter` clicked
  the centre of whatever window was in the FOREGROUND, on the assumption that
  `Switch-ToEdge` had put Edge there. Its Alt+Tab is synthetic and Windows
  ignores it under some policies, so the click landed inside the PowerShell
  console instead -- and a Windows console with QuickEdit mode on (the
  default) treats a click as the start of a text selection, which BLOCKS every
  subsequent write by the process. The run stopped dead with nothing to show
  for it. Two guards, because either alone still leaves a silent failure:
  the click is now made only when an Edge window really is in the foreground
  (new `Test-GiftMqForegroundIsEdge`, off a `GetWindowThreadProcessId` process
  lookup rather than a window title), and QuickEdit is disabled for the
  duration of the run and restored on every exit path.
- **A failed switch to Edge is now reported, not assumed.** New
  `Confirm-GiftMqEdgeForeground` retries the switch, and when Edge still is
  not in front it asks the operator to click the Edge window rather than
  sending keystrokes into whatever else is there. Wired into the capture, the
  detail loop's entry, and its per-record retry.
- **The page-text poll no longer runs silent.** It printed nothing for its
  whole 15-second window, which is indistinguishable from a hang -- exactly
  how this bug presented. Each attempt now prints one line naming the page,
  the attempt number and how many characters came back.
- **A failed capture says what it got.** The `Could not read a LIST page`
  error now reports whether nothing was copied at all or names the first 160
  characters of what was, so a capture that grabbed the left navigation frame
  is obvious from the message.

### Notes
- The no-automation fallback is unchanged and documented: copy the page by
  hand and pass `-PageTextFile`, with `-NoDetail` to fill start times only.
- COM and SendKeys paths remain static-checked only; the pure library and its
  105 unit tests are untouched.

## 2026-09-22 - GiftMqProcessTime: first-run fixes (v2.22.1)

Three problems from the first real office-PC run. None changed what the tool
writes; all three made a correct run look like a broken one.

### Fixed
- **Mojibake output path** -- the script set `[Console]::OutputEncoding` to
  UTF-8 at startup (copied from the repo's ASCII-output scripts). The office
  PC's console runs the JP codepage 932, so every non-ASCII byte printed came
  out garbled: the run reported its own output workbook as
  `C:\Users\...\<garbage>BIX.xlsx` while having opened the right file. The
  console's own encoding already renders a `[char]`-built Japanese string
  correctly on both CP932 and UTF-8 consoles, so the block is removed.
- **Misleading pre-capture message** -- with no `-FromDate`/`-ToDate` the scope
  is narrowed to the days the captured page actually shows, but the prompt
  printed the mapping's whole dated span (`covering 2026/08/20 .. 2026/09/17`),
  which reads as "put a month of records on one page". It now says the page
  decides the scope, reports the dated-job count as context, and points at
  `-FromDate`/`-ToDate`. It also spells out that the Enter is typed in the
  PowerShell window, not in Edge.
- **`-TeamsTextFile` validated up front** -- a wrong path only warned in the
  counts step, which runs AFTER the whole detail-click loop, so the operator
  learned about the typo having already spent the run's slowest minutes. A
  missing file now warns next to the mapping/output checks, before anything
  is captured.

### Notes
- Still office-PC-only for the COM + SendKeys paths; the pure library and its
  105 unit tests are unchanged.

## 2026-09-18 - GiftMqProcessTime: standalone 処理時間 filler from the GIFT MQ page (v2.22.0)

The operator's daily hand routine for the 処理時間(BIX).xlsx sheet -- read
each job's start off the GIFT MQ LIST page, click every row's Detail for the
end, read the count off Teams, type it all in -- becomes one run of a new
standalone tool. Deliberately NOT a VerifyTool phase: it reads the
operator's own `mapping.xlsx` and writes the operator's own
`処理時間(<Tag>).xlsx`, nothing else in the work folder.

### Added
- **`GiftMqProcessTime.ps1`** (repo root, standalone, has `param()`):
  reads `mapping.xlsx` (sheet `mapping`: `ジョブ` / `担当` / `GIFT実行日` /
  `GIFT TIME`, columns found by header), captures the GIFT MQ "Transfer
  status inquiry results" LIST page once (Ctrl+A/Ctrl+C via
  `Read-PageText.ps1`, archived under `<output dir>\giftmq_text\`, reusable
  with `-PageTextFile`), matches each scheduled job to a page record inside
  a +-`-ToleranceMinutes` (10) window with the day's order as tie-break,
  opens each matched row's Detail page by keyboard and reads
  `INSERTDATETIME` as the end time, takes counts from a pasted Teams text
  (`-TeamsTextFile`), and writes the output sheet: an existing GIFT row for
  the job is updated (blank cells only; `-Force` rewrites), otherwise a
  GIFT+GFIX pair is appended into the sheet's spare placeholder rows or
  after the last row with formats copied. Start/end are real Excel
  date/time cells (`yyyy/mm/dd hh:mm:ss`), `=E-D` is kept, the count is
  `<n>件` text. `-NoDetail`, `-DryRun`, `-NonInteractive`, `-Owner`,
  `-Jobs`, `-FromDate`/`-ToDate` (default: the page's own days),
  `-CorrelId`. The end-of-run summary lists every end time / count still
  blank and every scheduled job with no page record, so the operator
  types only those.
- **Detail navigation, verified per click**: `-DetailNav Find` (default)
  Ctrl+F's the record's own Send date text, Esc, Tab (the row's Detail
  button is the next focusable), Enter; `-DetailNav Tab` Ctrl+F's the page
  title then Tabs record-No times (+ `-TabsBeforeFirstDetail`, `-1` = try
  0/1/2 on the first record and keep the one that verifies). Every detail
  page reached is checked against its record (`CORRELID(CHAR)` +
  `SENDDATETIME` to the second) before the value is trusted; a mismatch
  tries the other method and finally asks the operator. Return via the
  page's Back button (`-BackMethod Button`) or `Alt+Left`.
- **`modules/verify/GiftMqProcessTime.ps1`** (pure, dot-source, ASCII):
  `ConvertFrom-GiftMqListText` (two-line records: No / nodes / Correlid /
  Send date / Tmode / Recv date / codes + Msgid / Reccnt / File size;
  TAB or whitespace separated; single-digit hours), `ConvertFrom-GiftMq
  DetailText`, `ConvertTo-GiftMqDetailDateTime`, `Get-GiftMqDetailEndTime`
  (truncated to the second), `Test-GiftMqDetailMatchesRecord`,
  `ConvertTo-GiftMqScheduledTime` (text / Excel serial date + time; the
  float artefacts a time serial shows as text -- `10:14:59.9999999999984025`
  -- round to 10:15:00), `Get-GiftMqMappingColumns`, `ConvertTo-GiftMq
  Schedules` (owner / job / date-window filters), `Resolve-GiftMqJobMatches`
  (ok / ambiguous / notime / none + the unmatched page records),
  `Get-GiftMqJobFromExcelName` / `Get-GiftMqExcelNameFromJob` (5th char
  W <-> J), `ConvertFrom-GiftMqTeamsText` / `Get-GiftMqTeamsCountMap`
  (`ジョブ:<W-name> ... (送信予定:N件)`, ASCII or full-width colon, last
  mention wins), `Format-GiftMqStamp` / `Format-GiftMqCount`,
  `Get-GiftMqOutputPlan`, `Get-GiftMqDetailTabCount`. Unit-tested:
  `Tests\Test-GiftMqProcessTime.ps1` (105 cases, real page-text fixtures).
- `docs/GiftMqProcessTime.md`: the hand procedure, the run, what is
  written where, the two navigation methods, and the office-PC
  confirmation order.

### Notes
- Two conventions surface when the sheet mixes hand-typed and tool rows:
  hand rows typed from the HM page carry a start ~1 s later than the MQ
  Send date (a filled start is never rewritten), and the MQ Detail's
  INSERTDATETIME end is typically 3-8 s after the send where the HM end
  was ~3 s. The tool records what the MQ page says; what 処理時間 should
  mean is the operator's call.
- Teams is not reachable from the tool (no Graph access from the office
  PC); the pasted-text route is the automation offered.
- Authored without Windows/Excel/Edge: pure logic unit-tested, the COM +
  SendKeys driver static-checked only. Confirm on an office PC in the
  order `docs/GiftMqProcessTime.md` gives (`-DryRun -NoDetail` first).

## 2026-08-04 - Deterministic 3<->9 handling + timestamped-id tolerance cleanup + docs (v2.21.0)

Four operator-reported problems and a documentation pass.

The headline change is a reversal of policy on the ja-OCR `9`/`3` confusion:
the tool no longer tries to *guess* the right digit. It acts only where the
answer is arithmetically forced, and everything else is left exactly as OCR
read it and marked red for a human. The previous behaviour could turn a
CORRECT reading into a wrong one -- the reported case had a real start/end of
`...:02` / `...:03` with the page's own printed duration reading `00:00:01`,
and the tool silently shipped `00:00:07` derived from a misread end second.

### Added
- **Jenkins: the newest listed entry is now the target** -- new pure
  `Get-JenkinsSearchTerm` (SnapVerify.ps1) resolves WHICH file a correl means
  from the page's own Ctrl+A text and returns that entry's EXACT listed file
  name, which `JenkinsSnap.ps1` then Ctrl+F's. Ctrl+F is a plain substring
  search with no notion of "newest", so handed the correl id it stopped on
  whatever the page listed first -- routinely an older rerun -- and the
  screenshot highlighted the wrong row, leaving the operator to find and
  download the right file by hand. A full file name matches exactly one row.
  The candidate choice reuses `Select-JenkinsFileCandidate`, so the row that
  gets highlighted is the row the F3/F4 verdict judges: inside the `Expected`
  window when one is configured, else nearest this correl's own archived HM
  run time, else newest. Resolution is best-effort at every step -- an unready
  page, a parse miss or a genuinely absent file all fall back to the previous
  base-correl-id search. New `SnapVerify.PreferNewestJenkinsFile` (default
  `$true`) and the `-PreferNewestFile` script parameter.

- **`TimeDigitVerify.ps1`** -- new pure module (dot-source, no `param()`, no
  COM/OCR/IO, ASCII source), unit-tested by `Tests\Test-TimeDigitVerify.ps1`:
  - `Repair-ImpossibleTimeDigit` -- corrects a digit ONLY when its field is
    out of its legal range and exactly ONE 3<->9 substitution inside that
    field brings it back. A minute reading `93` can only ever have been `33`,
    so that is forced, not guessed; `99` has a unique fix (`39`, since `93`
    is still illegal) so it is forced too; a month reading `19` has none
    (`13` is also illegal) so it is left alone and reported `Invalid`.
  - `Resolve-ProcessTimeDurationConflict` -- treats the start time, the end
    time and the page's own printed processing-time column as three readings
    of one fact. A disagreement that EXACTLY ONE single 3<->9 substitution
    across start/end reconciles is repaired by arithmetic (`repaired`); when
    several substitutions would work (`ambiguous`) or none does (`conflict`)
    nothing is rewritten and the row is flagged. Negative durations are
    rejected as candidates.
  - `Get-TimeDigitRisk` -- classifies a reading `none`/`suspect`/`invalid`
    without touching it. `suspect` means a 3 or 9 sits where the opposite
    digit would ALSO be legal, i.e. the misread would leave no trace. A `3`
    in a minute/second TENS slot is explicitly NOT suspect: a `9` cannot
    occur there, so the repair above would already have caught it.
  - `Get-ProcessTimeDigitFormatRule` / `New-ProcessTimeDigitFormatFormula` --
    the conditional-format spec for the output workbook, plus supporting
    `Get-TimeDigitFieldSpec` / `Get-TimeDigitSwapVariants` /
    `ConvertTo-TimeDigitDurationSeconds` / `Format-TimeDigitDuration`.
- **Red marking of ambiguous 3/9 digits in the ProcessTime output workbook.**
  New COM finalizer `Set-ProcessTimeDigitFormat` (ProcessTime.ps1) applies one
  conditional-format rule per start/end/duration column (D/E/F) reddening every
  cell whose SECONDS digit is a `3` or a `9` -- the digits the recognizer can
  flip without leaving any other trace. The formula routes through
  `TEXT(cell,"ss")` so a single rule covers both a real date/time serial and
  the plain-text fallback, and a blank cell never fires. Values are never
  changed by this; combined with the existing D1 hyperlink on the correl-id
  cell, one click gets the operator from a red digit to the snap image it came
  from. New config `ProcessTime.EmitDigitFormat` (default `$true`), threaded
  through `VerifyTool.ps1` and the `-EmitDigitFormat` script parameter.
  Existing rules on those columns are deleted first so reruns replace rather
  than stack.
- **`Get-OldSnapVerifyVerdict -DigitConflict`** (OldSnapVerify.ps1) -- a row
  whose three readings could not be reconciled can never auto-confirm; it lands
  on 要確認. `suspect` alone deliberately does NOT force the verdict: nearly
  every timestamp carries an ambiguous 3 or 9, so drowning the 検証 column
  would defeat it -- those are surfaced per-cell by the red marking instead.
- **`Select-GfixLogCandidate` / `Get-GfixCommandCorrelToken` /
  `Get-GfixCorrelStamp` / `Get-GfixLogRunKey`** (GfixLog.ps1) -- pure receive-run
  identity helpers, unit-tested.
- **`docs\Operations.md`** -- the day-to-day reference (phases, options, folder
  layout, mapping columns, per-phase behaviour) moved out of `README.md`.
- **`docs\Parked-Ideas.md`** -- designed-then-shelved work, with what it would
  take to resume.

### Changed
- **Only the newest matching file is downloaded** (`JenkinsDownload.ps1`).
  `Select-JenkinsDownloadFiles` matched on name alone and returned EVERY
  match, so a correl with several entries had the old file downloaded
  alongside the new one and the operator swapped in the right one manually.
  It now takes the newest (`Sort-JenkinsFilesNewestFirst`; entries whose
  timestamp did not parse sort last and can never outrank a dated one, name
  breaks a remaining tie). `Invoke-JenkinsFileDownload` reports the passed-over
  entries as `Superseded` and `JenkinsSnap.ps1` prints them as
  `[older] <name> <time> -- superseded, not downloaded`, because one of them
  may already be sitting in `DATA\` from an earlier run and only the operator
  can clear it out. The JOB_NAME fallback is deliberately NOT narrowed: those
  matches are normally different correls of one job, not reruns of one
  transfer. `-PreferNewest $false` restores the old behaviour.
- **`Parse-JenkinsList.ps1` picks the newest entry, not the first listed.**
  Its `-CorrelId` lookup ended in `Select-Object -First 1`, the same
  first-wins bug in the standalone parser. Its header comments were also
  migrated to ASCII per the source-encoding policy (the Japanese column word
  it matches on was already built from `[char]`).
- **The Jenkins readiness poll no longer burns its full timeout on a stamped
  id.** `Wait-JenkinsPageReady` was passed the raw `Correl_ID_S`; a
  batch-stamped id can never appear literally on a page that renders only the
  base id, so `$text.Contains($SearchTerm)` never matched and every such row
  waited out `PollTimeoutSec`. It now receives the resolved search term.
- `JenkinsSnap.ps1` builds each row's `Expected_Time` and archived-HM
  reference time BEFORE the capture loop (the Ctrl+F target resolution needs
  them); they used to be built after the screenshot, when only the verdict did.

- **ProcessTime no longer overrides the page's printed duration silently.**
  `Resolve-ProcessTimeSide` used to write the derived duration and merely note
  `page duration X != derived Y (kept derived)` -- attaching the note to a
  value it had already overwritten. It now runs the conflict resolver: a
  uniquely-explainable disagreement is repaired (start/end corrected, duration
  set to the printed one, explained in the row Note), and anything else keeps
  the values exactly as read and sets the new per-side `DigitFlag`.
- **`ConvertFrom-ProcessTimeOcrLines` rescues impossible digits instead of
  dropping the row** (ProcessTimeParse.ps1). A datetime token that fails
  `ParseExact` now gets one deterministic repair attempt before being
  discarded, and the page-duration token gets the same treatment. Previously
  `10:93:20` dropped the entire row and the correl was reported "not found".
  Repairs are recorded on the row as `DigitRepairs` and surface in the run's
  notes. The call is `Get-Command`-guarded and resolved once per call, so
  `ProcessTimeParse.ps1` still dot-sources standalone.
- **Per-side `DigitFlag`** (`''` / `'suspect'` / `'conflict'`) is carried on the
  ProcessTime result, persisted to the sidecar as `GiftDigitFlag` /
  `GfixDigitFlag`, and read back by the workbook writer. Sidecars written before
  this release read back as `''`.
- **The GFIX log matcher stopped warning about duplicate spellings of one run.**
  `Find-GfixLogForCorrel` now derives run identity from the log's own
  `Command:` line -- the recv-path correl token (batch stamp included) plus the
  log timestamp -- rather than from our download file naming. A folder holding
  both `<correl>_x.log` and `<correl>.<stamp>_x.log` for ONE download collapses
  to a single run and reports `Duplicates`, where it previously printed
  `[WARN] 2 logs matched; chose newest (...)` on every run despite there never
  having been an ambiguity. The stamped file name is kept as the
  representative so reruns are reproducible. A batch-stamped `Correl_ID_S` now
  also selects its own run outright: an exact stamp match wins over "newest".
  The warning is reserved for genuinely different receive runs and reworded to
  `N different receive runs matched`. New `Runs` / `Duplicates` fields on the
  result; `GfixLogDownload.ps1` logs collapsed duplicates at `[INFO]`.
- **`Find-DataFile` (DfSnap.ps1) prefers an exact spelling over newest-mtime.**
  It tried every alias glob, deduped, and took the newest by write time, so a
  side holding both the plain and the batch-stamped file warned on every row
  and could pick the merely-most-recently-touched one. It now returns an exact
  file-name match first (in alias order), then the configured glob per alias,
  and only warns when one spelling genuinely matches several files.

### Fixed
- **`Expand-DfZip` produced a compare file df.exe could not open.** The
  extracted file was named after `Correl_ID_S`; once that id could carry a
  transfer batch stamp, `JIDSU86S.260729.10515511` made Windows -- and df.exe's
  own file-type dispatch -- read `.10515511` as the extension. The extracted
  file now keeps the ZIP ENTRY's own name (what the transfer actually
  produced, and what the non-zip side of the compare is named) inside a
  per-correl subfolder of `DATA\<side>\unzip`, so two correls whose zips both
  contain e.g. `data.txt` cannot collide. The leaf is taken explicitly so a
  hand-built archive cannot write outside the target folder.

### Docs
- **`README.md` rewritten as a project front page.** It led with per-phase
  command blocks and carried stale claims (`DfSnap` / `GfixLodDownload`
  "registered but not implemented", ReplaceGfix "writes a placeholder"). It now
  opens with the slogan, says what the tool does and shows the single
  interactive entry point everyone actually uses, gives the phase pipeline as
  one diagram, and states the two things that make the project distinctive:
  **zero third-party dependencies** (a table of what most tools reach for vs
  what ships with Windows) and the **verification posture** (act only when the
  answer is forced, preview before touching shared documents, never auto-send,
  atomic state, verify the capture rather than just taking it). Framed as a
  working tool that doubles as a readable sample project, with the decoupled
  version pointed at `docs\Generalization-Roadmap.md`. The operational detail
  moved to `docs\Operations.md`; the 未来展望 vision prose moved verbatim into
  `docs\Generalization-Roadmap.md` Appendix A (that document already turned it
  into milestones and referenced it by name).
- **The D2 image check is parked, not pending.** `docs\ProcessTime-OldSnap-
  MockMatch-Plan.md` is marked PARKED and `CLAUDE.md`'s file map and TODO list
  updated to match. Both D2 generations need an office-PC calibration session
  that never happened, and the deterministic checks above cover the day-to-day
  problem without one. `OldSnapPixelVerify.ps1` and `PixelDigitMatch.ps1` stay
  in the tree, still off by default.
- **`Repair-ProcessTimeStartFromStamp` documented as never wired.** It has
  existed since v2.17.0 and is called by nothing but its own tests, so the
  "datestamp cross-check" earlier release notes described was never actually
  running -- the "completely ineffective" half of the operator's report. It is
  kept (tested, sound idea) but recorded in `docs\Parked-Ideas.md` as
  superseded by the arithmetic disambiguator, which uses three independent
  readings instead of two and refuses to act when the fix is not unique.

### Notes
- Pure logic is unit-tested (`Test-TimeDigitVerify.ps1` new;
  `Test-GfixLog.ps1`, `Test-ProcessTimeParse.ps1`, `Test-OldSnapVerify.ps1`,
  `Test-JenkinsDownload.ps1`, `Test-SnapVerify.ps1` extended). There is no
  PowerShell or Excel in this build environment, so the COM/SendKeys paths are
  static-checked only -- **confirm on an office PC**: (1) the D/E/F conditional
  formatting actually reddens the 3/9 seconds cells in Excel 2019 and survives
  a rerun without stacking; (2) a known 9->3 row reaches 要確認 rather than
  auto-confirming; (3) `df.exe` opens the newly-named extracted compare file
  for a batch-stamped isZip row; (4) a log folder holding both spellings of one
  download no longer warns; (5) on a correl with several Jenkins entries, the
  console prints the resolved `target:` line, the screenshot highlights the
  NEWEST row, and only that file is downloaded.
- The Jenkins target resolution costs one extra Ctrl+A/Ctrl+C page read per
  row (before the Ctrl+F, so the existing page-center click still clears the
  selection before the capture). If that proves too slow on the office PC,
  `SnapVerify.PreferNewestJenkinsFile = $false` turns the whole newest-wins
  path off and restores the previous behaviour.
- Behaviour change worth knowing: for a correl whose start/end and printed
  duration disagree uniquely, the WRITTEN start or end value now differs from
  the raw OCR read (that is the point). The row Note names the substitution
  and both durations, and column J still cross-checks the arithmetic on the
  sheet.

## 2026-07-29 - Timestamped correl id: DF evidence linking + snap-verify alias tolerance + Jenkins Ctrl+F fix (v2.20.0)

Review and follow-through on an in-progress change (Correl_ID_S can carry a
transfer-batch stamp, "<correl>.<YYMMDD>.<8-digit>") that had already landed
partial fixes in DfSnap.ps1/MappingStore.ps1/GfixLog.ps1. This release
finishes the DF evidence-linking gap those fixes left open, then expands the
same alias tolerance to every other place that matches a correl id against
real page/file text, and fixes a related Jenkins Ctrl+F screenshot bug.

### Added
- **`Resolve-CorrelFilePath` (MappingStore.ps1)** -- given a directory, a
  correl id, and an extension, resolves the file whether it is named under
  the plain id or the batch-stamped one (tries every `Get-CorrelIdAliases`
  spelling exactly first, then falls back to a directory scan for
  `<base>.<YYMMDD>.<8-digit><ext>`). `EvidencePlan.ps1`'s `Get-SnapPath`
  (used by every `New-PicOp` across the DF/GIFT/GFIX plans) now calls this
  when the exact plain snap filename is missing, so `ReplaceGift/Gfix/Df`
  Build-DfEvidencePlan links a DF snap PNG saved under its batch-stamped
  mapping id to a workbook whose Soushin-data sheet column A still shows the
  plain correl id -- the gap the in-progress patch's own pending test
  (`Test-EvidencePlan.ps1`) was written to catch. `Select-ValidCorrelIds`
  also accepts a batch-stamped token read directly off a sheet.
- **`Test-SnapCorrelIdMatch` / `Get-SnapCorrelIdBase` (SnapVerify.ps1)** --
  the same plain<->stamped tolerance, self-contained (SnapVerify.ps1 stays
  mapping-I/O-free) rather than depending on MappingStore.ps1. Wired into
  every place SnapVerify matched a row's own correl-id text against the
  mapping's `Correl_ID_S`: `Test-HmAbend` (F1), `Test-MqRecord` (F2),
  `Test-JenkinsFile` (F3/F4), `Get-MatchedRowIndex` (F5 pixel localisation).
  Previously an exact `-eq` comparison meant a correl whose mapping id
  carried the batch stamp (or whose archived page text did) could
  silently fail to match its own HM/MQ/Jenkins record.
- **`Get-HmArchivedCorrelTime` + `Test-JenkinsFile -PreferredTime`
  (SnapVerify.ps1)** -- instead of picking among multiple same-correl
  Jenkins list entries with no reference at all ("whichever the page
  listed first"), `JenkinsSnap.ps1` now reads this SAME correl's own
  already-archived HM Ctrl+A capture (`snap\<GIFT|GFIX>_HM\<correl>.txt`)
  and passes its newest run time in as `-PreferredTime`: a ground-truth,
  per-correl tie-break among duplicate Jenkins rows (`Select-
  JenkinsFileCandidate`), used only when no `Expected_Time`/time-check
  narrows things already. It can only help disambiguate -- it never turns
  an otherwise-`ok` verdict into `ng` the way `-Expected` does.
- Alias-tolerant matching also applied to `Select-JenkinsDownloadFiles`
  (`JenkinsDownload.ps1`, now checks both `StartsWith` directions, not just
  listed-name-is-longer), `Parse-JenkinsList.ps1` (legacy standalone parser,
  fixed in parallel per this repo's v2.16.1 precedent), `ProcessTime.ps1`'s
  two archived-HM-text lookups, `SendVsGift.ps1`'s `Find-GiftFileForZipRow`
  (mirrors `DfSnap.ps1`'s already-fixed `Find-DfZipFile`), and
  `Resolve-ExpectedTime.ps1`'s mapping-row lookup.

### Fixed
- **Jenkins Ctrl+F sometimes highlighted nothing in the screenshot for a
  batch-stamped correl.** Ctrl+F is a literal substring search; searching
  for the full stamped id fails outright the moment the Jenkins page's own
  rendered text shows only the base id (a superstring can't match a
  substring search), leaving the find bar at 0 hits and no highlighted row
  captured. `JenkinsSnap.ps1` now searches on the base id only (`Get-
  SnapCorrelIdBase`), which is always a prefix of either spelling.

### Notes
- Pure logic (MappingStore.ps1, SnapVerify.ps1, EvidencePlan.ps1) is
  unit-tested (`Tests\Test-MappingStore.ps1`, `Tests\Test-SnapVerify.ps1`,
  `Tests\Test-EvidencePlan.ps1`, `Tests\Test-JenkinsDownload.ps1`). The
  JenkinsSnap.ps1 Ctrl+F/PreferredTime wiring and the GIFT_HM/GFIX_HM
  archive-folder-per-Mode assumption are COM/SendKeys-adjacent and
  static-checked only (no Windows/Edge in this dev environment) -- confirm
  on an office PC that a batch-stamped correl's Ctrl+F highlight is now
  captured, and that a duplicate-candidate Jenkins row picks the one nearest
  this correl's own archived HM time.

## 2026-07-28 - ProcessTime: count check reworked + identified-snap promotion (v2.19.0)

Three fixes from the operator's review of v2.18.0's output.

### Changed
- **The count check is now a GIFT-vs-GFIX comparison, and 0 vs 0 is OK.**
  v2.16.0's K check called a zero count NG ("count parses to a POSITIVE
  number"), but a zero record count is a legitimate result -- an interface
  with no data that day -- and the check the operator actually wants is
  whether the two sides AGREE. L 件数チェック now compares the OCR-read count
  against the reference count (K) when K has a value, and otherwise against
  the SAME correl's other side. Equal reads `OK`, including `0` vs `0`;
  different reads `NG`; anything with nothing to compare against stays blank.
  The paired row is not at a fixed offset (the layout groups all GIFT rows
  then all GFIX rows per job, and retained rows sit wherever an earlier run
  left them), so the writer reads (row, side, correl) off the sheet and the
  pure `Get-ProcessTimeCountPairMap` resolves each partner into the template's
  `{1}`. This was listed as a deliberate follow-up in v2.16.0 -- it is done.
- **The check columns are now always I/J/K/L.** K 件数(参照) is emitted whether
  or not a reference workbook is configured, so the layout no longer shifts
  when `CountReference.Enabled` is turned on (v2.18.0's documented migration
  wart is gone).

### Added
- **K placeholder when no reference is configured**
  (`CountReference.PlaceholderWhenUnset`, default ON). K carries the real
  lookup shape with `<DIR>` / `<BOOK>` / `<SHEET>` tokens, written as TEXT so
  Excel never tries to resolve a reference that does not exist yet (no broken
  link prompt, no `#REF!`). The operator search-and-replaces the three tokens
  and converts the column back to formulas (Data -> Text to Columns -> Finish)
  once the real path is known. Set the flag `$false` to leave K empty.
- **Identified-snap promotion** (`OldSnapVerify.PromoteIdentifiedSnap`,
  default ON) -- the fix for D1 linking the WRONG picture. v2.18.0 guessed
  among a correl's exported pictures by tier rank, which could land on an
  above-label candidate the OCR had actually REJECTED (typically the Excel
  screenshot, not the HM page). `Resolve-ProcessTimeSide` now records the
  picture the accepted reading really came from, and when that picture is an
  evidence-workbook export -- i.e. this correl has no standalone snap -- it is
  saved under the canonical name `snap\<Stage>_HM\<correl>.png`. The hyperlink
  then points at the exact page the numbers were read off, the 検証 column
  sees a normal image, and later runs OCR that file directly (tier 1.5)
  instead of reopening the evidence workbook.
  Promotion never overwrites a real capture, and **never writes a
  `<correl>.txt`**: that tier means "exact Ctrl+A page text, immune to the
  9->3 misread" and is trusted absolutely by the verdict, so filling it with
  OCR output would launder an unverified read into a trusted one. A promoted
  file is marked with a `<snap>.promoted.json` sidecar, because from the next
  run on it is read through the ordinary snap path and would otherwise be
  indistinguishable from a real capture -- the D2 pixel check consults that
  marker and keeps excluding it (a workbook copy is re-scaled by the paste, so
  its geometry is not what the check is calibrated against).
- Hyperlink resolution order is now: the recorded accepted image -> the
  standalone snap PNG -> v2.18.0's ranked guess (kept only for rows whose
  cached OCR result predates this change).

### Notes
- Existing output workbooks: rows retained from a v2.18.0 run keep whatever
  K/L held then; rerun those rows with `-Force` to get the new columns.
  Correls already OCR'd need `-Force -Stage Ocr` (or a deleted sidecar) for
  promotion to happen, since a cached result opens no workbook.
- Pure logic unit-tested (`Test-ProcessTimeCheck.ps1` 99,
  `Test-OldSnapVerify.ps1` 75; suite green apart from the 2 known Linux-only
  path-separator cases). The COM paths -- the L formula evaluating in real
  Excel, the text placeholder staying text, and the promoted file opening
  from the hyperlink -- are static-checked only: confirm on an office PC.

## 2026-07-27 - ProcessTime: reference-workbook count check + D1 fallback image (v2.18.0)

Two fixes from the operator's first real run of the non-pixel ProcessTime
build, plus the mock-render plan that replaces v2.17.0's GDI+ D2.

### Added
- **件数チェック against the project's reference workbook**
  (`ProcessTime.CountReference`, default OFF). The K count check shipped in
  v2.16.0 only asserted that the OCR-read count parses to a positive number
  -- but the check the operator actually does by hand is "does this count
  match the number the project's monthly sheet lists for this job", with an
  INDEX/MATCH into that workbook. Enabling the reference emits exactly that:
  a new **K 件数(参照)**
  `=IFERROR(INDEX(<ValueColumn>,MATCH(LEFT(C行,KeyLength)&"*",<KeyColumn>,0)),"")`
  and an **L 件数チェック** T/F compare of the OCR-read count (col G,
  thousands commas stripped) against it. `FileName`/`SheetName` accept a
  `{Tag}` token (this output workbook's JOD/JRV/... tag) and a `{Month}`
  token (config `Month`, else the run's month number), so `GPCS({Tag})_
  {Month}月.xlsx` resolves per output workbook -- each tag looks its counts
  up in its own sheet. A miss is `""` (IFERROR), never `#N/A`, and L stays
  blank when either side is blank, so an unlisted job or a partial row does
  not read as a failure. Leaving `Enabled = $false` keeps the exact 3-column
  I/J/K layout, so an untouched config is unaffected.
  Pure + unit-tested (`Resolve-ProcessTimeCountReference`,
  `New-ProcessTimeExternalRange`, `New-ProcessTimeCountLookupFormula`,
  `Get-ProcessTimeCheckColumnSpec -CountReference`, `ProcessTimeCheck.ps1`).
- **D1 hyperlink fallback to the exported evidence picture**
  (`ProcessTime.OldSnapVerify.FallbackImage`, default ON). A correl whose HM
  page was only ever captured INSIDE the evidence workbook has no standalone
  `snap\<Stage>_HM\<correl>.png`, so v2.17.0 left its row with no hyperlink
  at all -- exactly the rows a human most needs to open, and they read
  `画像なし`. Those rows now link the picture this phase already exported out
  of the workbook for the same correl and side
  (`snap\ProcessTime\<correl>\<SIDE>_<correl>_NN.png`), ranked by the OCR
  tiers' own trust order (section > below-label > whole-sheet > above-label,
  lowest picture index first). The upscaled/contrast-stretched `*_pre.png`
  OCR derivatives are never linked -- a human must see the original pixels.
  Pure + unit-tested (`Select-OldSnapFallbackImageName`,
  `Resolve-OldSnapExportImageDir`, `OldSnapVerify.ps1`); the directory
  listing and the `Hyperlinks.Add` call are COM/IO glue in `ProcessTime.ps1`.

### Changed
- The 検証 verdict's `SnapExists` input now accepts EITHER image, so a
  fallback-image row is triaged like any other OCR row instead of always
  reading `画像なし`. This does not loosen anything: the deterministic checks
  (duration arithmetic, 3<->9 datestamp cross-check) never depended on which
  image exists. The D2 pixel check stays gated on the REAL snap PNG, whose
  crop geometry is what gets calibrated -- so once `PixelDiff` is on, a
  fallback-image row has no pixel result and lands on `要確認`, matching the
  plan's conservative rule for workbook-only snaps.
- `Write-ProcessTimeWorkbook` takes the resolved count reference and the
  fallback-image settings; the per-correl export root is now one constant
  (`$exportRootRel`) shared by the sidecar path and the fallback lookup.

### Docs
- `docs/ProcessTime-OldSnap-MockMatch-Plan.md` (PLANNED, not implemented):
  replaces v2.17.0's D2 layer. Instead of rendering MS Gothic `3`/`9`
  templates with GDI+ -- a different rasteriser than the Edge/DirectWrite
  snap, needing per-digit calibration -- render the reference row from the
  existing mock page in Edge on the office PC (same engine, same font, same
  calibrated CSS) and template-match the whole field. Pure PowerShell +
  Edge, no node on the office PC. Includes an evaluation section with the
  scale-alignment gate that must pass before anything downstream matters.

### Notes
- Turning `CountReference` on adds a column, which shifts the 検証 column one
  to the right in an EXISTING output workbook: rows retained from an earlier
  run keep their verdict in the old position (now overwritten by 件数
  チェック). Rerun those rows with `-Force` (or delete the workbook) so the
  whole sheet is rewritten in the new layout.
- A blank `Directory` emits Excel's short `'[Book.xlsx]Sheet'!...` form,
  which only resolves while that workbook is OPEN in the same Excel; set the
  folder to reference a closed workbook. Lookup ranges are bounded
  (`FirstRow`/`LastRow`, default 1..20000) because whole-column external
  references to a closed workbook are unreliable.
- The fallback only ever fires for rows read from an evidence-workbook
  picture (a row with a snap `.txt` or snap `.png` already has its own
  source). Those exported pictures are cleared and re-created by each OCR
  run for that correl, so a fallback hyperlink written in an earlier run can
  go stale if a later `-Stage Ocr` run picks different candidate pictures --
  rerun the write for that correl if the link stops resolving.
- Pure logic is unit-tested (`Test-ProcessTimeCheck.ps1` 70,
  `Test-OldSnapVerify.ps1` 72; full suite green apart from the 2 known
  Linux-only path-separator cases in `Test-EvidencePlan.ps1`). The COM
  write path -- the K/L formulas evaluating in real Excel against a real
  reference workbook, and the fallback hyperlink opening the right picture
  -- is static-checked only: confirm on an office PC.

## 2026-07-24 - ProcessTime old-snap 9->3 hand-verification: D1 + deterministic triage + D2 (v2.17.0)

Implements `docs/ProcessTime-OldSnap-Verify-Plan.md`. The ja Windows OCR
misreads MS Gothic digit `9` as `3` on the HM batch page when the capture
resolution is low; new snaps carry an immune Ctrl+A `.txt`, but a finite
backlog of OLD snaps have only a low-res PNG and fall back to OCR. This
triages that backlog into the `処理時間(*).xlsx` output: auto-confirm the
confident majority, route the rest to a fast human check.

### Added
- **D1 -- correl-ID -> snap hyperlink (always-on floor).** Each output row's
  相関ID cell becomes a clickable hyperlink to that correl's snap image
  (`snap\<GIFT|GFIX>_HM\<correl>.png`), so any row is one click from human
  confirmation. Gated by `ProcessTime.OldSnapVerify.EmitHyperlink` (default
  `$true`).
- **検証 (Verify) verdict column** appended after the I/J/K audit columns:
  `txt` (from the immune `.txt` tier, trusted) / `OCR-OK` (auto-confirmed) /
  `要確認` (needs check) / `画像なし` (no snap image). Gated by
  `OldSnapVerify.EmitVerifyColumn`; an end-of-write line reports the `要確認`
  count.
- **Deterministic checks (plan 4.3), the robust floor:** a PS-side duration
  arithmetic check (`Test-OldSnapDurationArithmetic`, mirrors the J column)
  and `Repair-ProcessTimeStartFromStamp` (adopt the clean 14-digit datestamp
  HH:mm when it differs from the OCR'd start by ONLY a 3<->9 swap). Both pure,
  unit-tested.
- **Phase-0 separability gate (node/CI): GO.** New `mock-page/pixeldiff.mjs`
  implements the D2 metric (grayscale ink -> binarize -> trim -> average-pool
  to a 16x24 grid -> normalized cross-correlation), unit-tested pure
  (`mock-page/tests/pixeldiff.test.mjs`, `node --test`). A Chromium render
  harness proves 3 vs 9 separates with a comfortable margin (worst-case 0.41
  at HM-cell size, 0 wrong picks; still separable and 0 wrong down to px=8),
  tolerant to anti-aliasing + sub-pixel offset. Decision recorded in the plan.
- **D2 -- per-digit 3/9 image discrimination** (Phase-0 passed, so implemented):
  pure scoring ported to `PixelDigitMatch.ps1` (unit-tested); GDI+ glue
  (`OldSnapPixelVerify.ps1`, no `param()`, dot-sourceable) renders MS Gothic
  3/9 templates, crops each 3/9 digit from the snap, and drives the scorer to
  a per-digit/row `ok`/`ng`/`''` verdict feeding the 検証 column. **Disabled
  by default** (`OldSnapVerify.PixelDiff.Enabled = $false`) until the crop
  GEOMETRY per snap-window size is calibrated on an office PC (plan 9); until
  then D1 + the deterministic checks are the always-on floor.
- Config: new `ProcessTime.OldSnapVerify` section (`Enabled` / `EmitHyperlink`
  / `EmitVerifyColumn` / `SnapDirPattern` / `PixelDiff.{Enabled,Threshold}` /
  `RenderFont` / `CrossEngine.Enabled`), threaded through `VerifyTool.ps1` and
  documented in `ConfigOverlay.ps1`'s README (nested under the already-grouped
  `ProcessTime`, so the schema-drift guard stays satisfied).

### Notes
- Pure logic (`OldSnapVerify.ps1`, `PixelDigitMatch.ps1`) is unit-tested via
  `Tests\Run-Tests.ps1` (`Test-OldSnapVerify.ps1` 50 cases, `Test-Pixel
  DigitMatch.ps1` 26 cases) and the node prototype via `node --test`. The COM
  hyperlink/verify-column write path and the GDI+/`System.Drawing` D2 glue are
  **static-checked only** (no PowerShell/Excel/MS Gothic in this dev env) --
  confirm on an office PC: (a) hyperlinks open the right snap, (b) a known
  9->3 row is flagged `要確認` not auto-confirmed, (c) a known-good row
  auto-confirms, (d) calibrate the D2 crop geometry + threshold on real
  captures before turning `PixelDiff.Enabled` on.
- `Resolve-OldSnapImagePath` uses `[System.IO.Path]::Combine` (not `Join-Path`)
  so a rooted Windows test path does not trip Join-Path's drive-qualifier
  resolution on a non-Windows CI host.

## 2026-07-24 - DfSnap: check file existence before isZip unzip attempt (v2.16.2)

An `isZip=1` mapping row whose GIFT/GFIX side had no data file at all
(neither a zip nor a plain file) still printed a "no readable zip found;
using the plain data file" warning right before the real "data file not
found" failure -- misleading, since no unzip was ever actually attempted.

### Fixed
- `DfSnap.ps1`'s `Resolve-DfCompareFile` now checks whether ANY file exists
  for the correl id first. If none does, it returns immediately with no
  zip-related warning, so the caller's existing "data file not found" fail
  line is the only log output for that case. It only attempts to open the
  file as a zip -- and only warns about falling back to the plain file --
  when a file is actually present but not a readable zip archive.

### Notes
- COM-adjacent phase script; no unit tests per project convention (static
  analysis only in this dev environment) -- confirm the log output on an
  office PC.

## 2026-07-24 - Jenkins file-list: fix single-digit-hour false NG (v2.16.1)

`JenkinsSnap.ps1`'s GfixRecv (F3) check was flagging files as `file not in
list` even though they were visibly present on the Jenkins page. Root cause:
Jenkins renders morning timestamps with a single-digit hour and no leading
zero (e.g. `2026/07/24 9:50:03`), but the list-page parser required an
exactly-2-digit hour, so those rows silently failed to parse and were
dropped from the result set before the "is this file in the list" check
ever saw them.

### Fixed
- `SnapVerify.ps1` (`ConvertFrom-JenkinsListText`) and the standalone
  `Parse-JenkinsList.ps1` now match `\d{1,2}` for the hour and parse with
  the single-character `H` format specifier (`'yyyy/MM/dd H:mm:ss'`),
  which accepts both `9:50:03` and `09:50:03` on input.

### Notes
- Added a single-digit-hour regression row to `Tests\Test-SnapVerify.ps1`.
  Pure logic, unit-tested -- no COM/Excel involved, no operator-facing
  workflow change.

## 2026-07-22 - ProcessTime: check-formula module + unified generation (v2.16.0)

Pure refactor of the ProcessTime output workbook's on-sheet audit ("check")
columns -- no OCR or extraction behavior changes. The check formulas were
previously inlined into `Write-ProcessTimeWorkbook`'s per-row data-write
loop (col I `=E-D`, col J `=IF(ROUND(F*86400,0)=ROUND(I*86400,0),"T","F")`),
where they were untestable and coupled to the data write. They are now a
data-driven module generated in one uniform finalizing pass, and the
operator's manual "count check" is formalized as a new column K.

Target runtime is Windows PowerShell 5.1; this Linux dev environment can
only prove parse-correctness + pure logic (pwsh 7). The COM finalizer and
the dynamic-range formatting are static-checked only -- confirm the I/J/K
column formulas and values on an office PC with Excel.

### Added
- **New pure module `ProcessTimeCheck.ps1`** (dot-source, no `param()`, no
  COM -- CLAUDE.md dot-source-safe; ASCII source, Japanese headers via
  `[char]`):
  - `Get-ProcessTimeCheckColumnSpec` returns the ordered, data-driven spec
    for the audit columns appended after the A..H data columns:
    - I `処理時間(検算)` -- worksheet re-derivation of the duration (`=E-D`),
      number format `[h]:mm:ss`.
    - J `チェック` -- T/F compare, to the second, of the written duration (F)
      against the re-derived one (I).
    - K `件数チェック` (NEW) -- formalizes the operator's manual record-count
      check. FIRST VERSION criterion: the per-row record count (col G)
      parses to a POSITIVE number once any thousands commas are stripped;
      a blank count leaves the cell blank (partial row), a zero/non-numeric
      count reads `NG`. A stricter GIFT-vs-GFIX cross-row equality check is
      a documented follow-up: the vertical layout groups all GIFT rows then
      all GFIX rows per job, so a GIFT row's paired GFIX row is not at a
      fixed offset a single-row formula template can reference.
    - Each spec formula is SELF-GUARDING (blank/text source cells yield `""`
      in the cell), so the "a partial row stays blank" rule is preserved
      with no per-row inspection.
  - `New-ProcessTimeCheckFormula -Template -Row` fills a formula template's
    `{0}` with the row number (pure string op, e.g. row 5 -> `=E5-D5`).
  - Unit-tested in `Tests\Test-ProcessTimeCheck.ps1` (formula fill for
    each column, spec shape/columns/headers).
- **`ProcessTime.EmitCheckColumns`** config (default `$true`; threaded
  VerifyConfig.psd1 -> VerifyTool.ps1 -> ProcessTime.ps1). `$false` writes
  the A..H data columns only and skips the whole check-column pass.
- **Reserved config** `ProcessTime.OcrPreprocessBinarize` (default `$false`)
  / `OcrPreprocessThreshold` (128): carried through config + CLI + docs but
  NOT wired into the OCR image pipeline yet -- a placeholder for a later
  stage. Toggling them today has no effect.

### Changed
- **`ProcessTime.ps1` -- unified check-column generation**:
  - `Write-ProcessTimeWorkbook` writes A..H data values only; the per-row
    inline I/J formula block is removed.
  - New COM finalizer `Set-ProcessTimeCheckColumns -Worksheet -HeaderRow
    -FirstDataRow -LastDataRow -Spec` walks the spec after all data rows
    exist, writing the check headers, per-row formulas (via the pure
    `New-ProcessTimeCheckFormula`) and number formats uniformly; value
    writes go through `Set-RangeValue2` (PS 5.1 COM binder hazard). Gated on
    `-EmitCheckColumns`; `ProcessTimeCheck.ps1` is dot-sourced.
  - The table range / borders / header fill / per-row fill / column widths
    now use a dynamic last-column letter (A..H with check columns off,
    A..K with them on); check-column widths come from the spec.
- **Comment cleanup (`ProcessTime.ps1`)**: the v2.15.x "Current template
  formatting settings" reference block and several over-long OCR-tier
  headers are compressed without losing information.
- **`CLAUDE.md`**: "Current state" trimmed to the recent versions
  (v2.16.0 / v2.15.3 / v2.15.2 / v2.15.1); v2.15.0 and earlier folded into
  a one-line pointer to this CHANGELOG. Dot-source-safe list + file map add
  `ProcessTimeCheck.ps1`.

### Notes
- `Tests\Test-ProcessTimeParse.ps1` source guards updated for the refactor:
  the COM-safe A1 table-range assertion now matches the dynamic
  `'A1:{0}{1}' -f $lastColLetter, $finalRow` form, and the formatting
  sub-step warning count is 8 (adds the check-columns step).
- `ConfigOverlay.ps1` readme text + `verify_config.example.json` document
  `EmitCheckColumns` and the reserved binarize fields. The
  `Test-ConfigOverlay` schema-drift guard already covers the `ProcessTime`
  top-level section (in the `excel` editor group), so the new sub-fields
  need no group change.

## 2026-07-22 - ProcessTime: code-review hardening -- strict derive regex, OCR image preprocessing, PS 5.1 guards (v2.15.3)

Three code-review findings against v2.15.2, all addressed.

### Changed
- **Tag auto-derivation now requires the FULL `?XXX????` shape** before
  trusting chars 2-4 as a project tag: `Get-ProcessTimeOutputTag
  -DeriveFromName` matches `^[0-9A-Za-z][A-Za-z]{3}[0-9A-Za-z]{4}$`
  (exactly 8 alphanumerics, letters in the tag slot) instead of only
  checking the name's first 4 characters. Any name outside the shape --
  shorter, longer, digits in the tag slot, embedded separators -- fails
  safe to `UnclassifiedTag`, so a malformed Excel_NAME can never mint a
  junk tag and silently route rows into a junk workbook. New unit tests
  cover 7-char / 9-char / separator / lowercase names.

### Added
- **OCR image preprocessing (root-cause fix for the ja `9`->`3` digit
  misreads, not a TODO)**: new `ConvertTo-ProcessTimeOcrImage`
  (System.Drawing) runs every picture through a high-quality-bicubic
  upscale (default 2x, auto-capped below the WinRT OCR engine's
  MaxImageDimension so RecognizeAsync cannot fail on an oversized bitmap;
  never downscales) plus a single ColorMatrix grayscale + linear contrast
  stretch (default 1.3 around mid-gray) BEFORE either recognizer reads it
  -- at the one choke point (`Read-ProcessTimeOcrLines`), so the snap-PNG
  tier and every evidence-workbook candidate all benefit. The preprocessed
  copy is written as `<stem>_pre.png` next to the OCR dumps (cleaned by
  the per-run stale-artifact pass); any preprocessing failure falls back
  to the original image with a `[WARN]` -- OCR is never blocked. New
  config `ProcessTime.OcrPreprocess` (default `$true`) /
  `OcrPreprocessScale` (2.0) / `OcrPreprocessContrast` (1.3), threaded
  from VerifyTool. Design note: the reviewer's alternative (regex-validate
  the ja timestamps, then bounding-box-crop + en-US re-read on anomaly)
  cannot trigger on this bug -- a `9`->`3` misread yields a FORMAT-VALID
  timestamp (`11:13:16`), so no post-hoc format check can detect it; the
  pixels must be unambiguous before the engine sees them, which is also
  why Snipping Tool (preprocessed rendering) reads the same page cleanly.
- **Broader PS 5.1 static guard**: the target runtime is Windows
  PowerShell 5.1, which this Linux dev environment cannot execute -- pwsh 7
  results here prove parse-correctness and pure-logic behavior only, and
  are no longer presented as evidence of 5.1 runtime safety. The unit
  suite now bans the entire `@($var[index])` collection-wrap shape from
  `ProcessTime.ps1` (both real-run "Argument types do not match" incidents
  -- the v2.15.0 bucket materialization and the v2.15.2 write-bit loop --
  were this exact pattern); enumeration of indexed collections must go
  through `ConvertTo-ProcessTimeBucketArray`. The new v2.15.3 code was
  additionally hand-audited against the known 5.1 divergences (array
  unrolling, `,`-wrap returns, COM/ctor overload binding).

### Notes
- Run `Tests\Run-Tests.ps1` under Windows PS 5.1 and confirm on an office
  PC: the strict derive regex against the real JOD mapping, the
  preprocessed OCR quality on the JIGPC06S GFIX picture (expect `11:19:`
  to read correctly in ja, or at least the pooled en-US line to win), and
  that `_pre.png` artifacts appear/clean up under `snap\ProcessTime\`.

## 2026-07-22 - ProcessTime: auto-derived output tags, snap-PNG OCR tier, real date/time cells + check formulas (v2.15.2)

Driven by a real office-PC `-Stage Write -Force` run over a 257-row JOD
mapping (console log + `result.json`/`.ocr.txt` artifacts supplied).

### Fixed
- **`[FAIL] ... 引数の型が一致しません` on the 'Other' workbook followed by a
  contradictory `[OK] wrote 257 correl(s)` for the SAME path**: the workbook
  had actually saved fine -- the exception came AFTER the save, from the
  write-bit marking loop's `@($writtenRowsByCorrel[$r.CorrelId])`. Wrapping
  a generic `List[object]` pulled out of a hashtable in `@()` can throw
  "Argument types do not match" on Windows PowerShell 5.1 -- the exact
  binder bug `ConvertTo-ProcessTimeBucketArray` was added to work around,
  one call site over. Because the throw landed inside the per-tag try/catch,
  the tag was reported both FAILED and written, and none of the 257 rows got
  their `ProcessTime_Inserted` write bit set (they would all have re-written
  next run). The loop now enumerates through
  `ConvertTo-ProcessTimeBucketArray`; a unit-test source guard keeps the
  `@()` pattern from coming back.
- **257 JOD rows all routed to `処理時間(Other).xlsx`**: every Excel_NAME in
  the run (`CJODWDEJ`, `KJODWWB5`, ...) matched neither default OutputTag
  (JDL/JRV), so the whole project family piled into the fallback bucket.
  New `ProcessTime.AutoDeriveTag` (default `$true`): when no configured
  OutputTags entry matches, the tag is derived from the Excel_NAME's own
  `?XXX????` shape (chars 2-4, letters only: `CJODWDEJ` -> `JOD`), so an
  unlisted project family still routes to its own `<label>(JOD).xlsx`; the
  UnclassifiedTag bucket now only catches names that don't fit the shape.
  Derived tags print an `[INFO]` naming them (pure, unit-tested
  `Get-ProcessTimeOutputTag -DeriveFromName`).

### Added
- **Snap-PNG OCR tier** -- the per-side source priority is now the full
  chain the snap phases already left on disk: archived Ctrl+A text
  (`snap\<Stage>_HM\<correl>.txt`) -> **OCR of the snap screenshot itself
  (`snap\<Stage>_HM\<correl>.png`)** -> OCR of pictures exported from the
  evidence workbook. The snap PNG was captured FOR that correl (per-correl
  file name), so a full time row from it is trusted like the evidence
  section tier (no correl-seen gate), and it is the cleaner OCR target
  (never rescaled by the evidence paste). Its pooled OCR dump is written to
  the per-correl export dir as `<side>_<correl>_snapocr.ocr.txt`; source is
  tagged `ocr:snap-png` (`ocr-partial:snap-png` when only the start read).
- **Real Excel date/time values + on-sheet check formulas** in the output
  workbook: start/end (cols D/E) are now written as OADate serials with a
  `yyyy/mm/dd hh:mm:ss` NumberFormat (format set BEFORE the value, the
  v2.10.7 lesson) and the duration (col F) as a real `[h]:mm:ss` time
  serial, with plain-text fallback for any unparseable value. Two new audit
  columns per row: I `処理時間(検算)` = `=E{r}-D{r}` and J `チェック` =
  `=IF(ROUND(F{r}*86400,0)=ROUND(I{r}*86400,0),"T","F")` -- left blank on a
  partial row (missing end time), which the manual-check summary already
  flags. New pure `ConvertTo-ProcessTimeDateTimeValue` /
  `ConvertTo-ProcessTimeDurationValue` (unit-tested; duration hours are NOT
  clamped to 24, matching `Get-ProcessDurationText`). Formatting ranges /
  fills / widths extended A:H -> A:J.
- **`Probe-SheetFormat.ps1`** (standalone, has `param()` -- call via `&`,
  never dot-source): read-only formatting probe that dumps a target
  workbook's / one sheet's full cell-format inventory -- column widths, row
  heights, and distinct format signatures (NumberFormat / font name, size,
  bold, color / Interior.Color as the raw BGR Long / alignment / border
  line style / merged), each with cell count + sample addresses, optional
  `-Json` report. The requested aid for matching generated output to a
  delivery template without inspecting cells by hand (Probe-Shapes.ps1's
  sibling, for formats instead of shapes).

### Notes
- **Recorded OCR confusion (recurring, per operator report): the ja
  recognizer misreads digit `9` as `3`** in time-of-day, datestamp AND
  record-count fields on the HM font -- JIGPC06S's real page reads
  `11:19:16 / 11:19:28 / 20260701111906 / 29,264` but the ja lines read
  `11:13:16 / 11:13:28 / 20260701111306 / 23,264`, while the en-US pass of
  the same picture read `11:19:` correctly. `ConvertTo-ProcessTimeCorrelKey`'s
  letter/digit folds do NOT cover digit-to-digit confusion, and
  `Get-ProcessTimeDateHints` only corrects the DATE portion. A
  time-of-day/count cross-check against the en-US read (adopt the en-US
  digits when the two disagree only on 3/9 positions) is the logical next
  step -- tracked as a TODO in CLAUDE.md; the new snap-PNG tier should also
  reduce the incidence by OCRing the cleaner source image first.
- Pure logic unit-tested (Tests\Test-ProcessTimeParse.ps1; full Run-Tests
  green under portable pwsh 7 here except the 2 known Linux path-separator
  failures in Test-EvidencePlan). The COM paths (snap-PNG tier wiring,
  OADate writes, check formulas, Probe-SheetFormat) are static-checked only
  -- confirm on an office PC against the same JOD work folder, and re-run
  `Tests\Run-Tests.ps1` under Windows PS 5.1.

## 2026-07-21 - ProcessTime: template-matched worksheet formatting + code-review fixes (v2.15.1)

### Fixed
- Excel on the office PC raised `argument type mismatch` before saving both
  JRV and JDL outputs because PowerShell selected an incompatible COM overload
  when two `Cells.Item(...)` proxies were passed to `Worksheet.Range`. All
  formatting ranges now use A1 addresses, and fill colours are passed as
  explicit `Double` values for compatibility with the Excel Variant binder.
- The formatting block's single bare `catch {}` silently skipped every
  remaining step (and any warning) the moment one COM call failed, so a
  workbook could save as "successful" while only partially formatted. Split
  into one try/catch per concern (range resolve / AutoFilter+borders /
  header fill+font / font+row-height / alignment / GIFT-GFIX row fill /
  column widths), each logging `Write-Warning` with the failing step and
  output path.
- `Generate-HostOpenMapping.ps1`'s snap `ID.txt`/`ID.png` bulk-ID selector
  (documented as only for `-FromBizCode JOD -Owner all`) actually fired for
  ANY call omitting `-CorrelIdsM`/`-JobNames`/`-ExcelNames`, so a stale
  `ID.txt` left over from an earlier JOD batch could silently hijack an
  unrelated run (e.g. `-FromBizCode JRV -Owner AAA`) into a tiny ID-file-
  limited temp mapping instead of the intended WBS+FromBizCode scan. Gated
  behind a new pure, unit-tested `Test-MappingIdBulkSelectorEnabled`.

### Changed
- ProcessTime output now uses Yu Gothic 11 pt text, compact 18-point rows,
  fixed template column widths, centered headers and row numbers, and the
  template's pale-green GIFT / white GFIX row fills. GFIX white is applied
  explicitly so incremental writes cannot retain stale manual formatting.
  Current settings are documented inline in `ProcessTime.ps1` as a reference
  point for future changes; a dedicated formatting module is a TODO (also
  note: Start/End are written as plain formatted TEXT, not real Excel
  date/time values with a cell `NumberFormat`).

### Notes
- No PowerShell/Excel in this dev environment -- confirm the formatting, the
  new per-step warnings, and the mapping bulk-selector gate on an office PC.

## 2026-07-21 - ProcessTime: bitmask ProcessTime_Inserted + config-driven output tags (v2.15.0)

A real office-PC run (`-Stage Both`, 43 rows spanning JRV/JDL/JDS-family
workbooks) surfaced a crash-on-unknown-tag bug and two usability requests.

### Fixed
- The Write stage's output classifier used a hard `throw` when a result
  row's Excel_NAME matched neither the literal `JDL` nor `JRV` substring,
  aborting the ENTIRE write -- including workbooks that had already resolved
  cleanly -- the moment the mapping contained a workbook from a different
  project family (the same run also carried JDS-family workbooks). Output
  classification is now driven by `ProcessTime.OutputTags` (default
  `@('JDL', 'JRV')`, extendable to any project tag, e.g. `'JDS'`); a row
  matching none of the configured tags is routed to a
  `ProcessTime.UnclassifiedTag` fallback bucket (default `'Other'`, with a
  console `[WARN]` naming the Excel_NAMEs involved) instead of throwing.
  Each tag is now written in its own try/catch so one tag failing to save
  does not block the others.

### Added
- `ProcessTime.OutputMode` (`'Split'` default / `'Single'`): `'Single'`
  writes every result row into one combined workbook instead of splitting
  by tag.
- `ProcessTime.OutputDirectoryByTag`: routes a tag to its own destination
  directory (e.g. each project's real J4 folder) instead of every tag
  sharing `OutputDirectory`.
- An end-of-run "needs manual check" summary listing every correl this run
  touched whose GIFT and/or GFIX side did not match, with the reason, so the
  operator does not have to scroll back through the OCR log to find which
  ids need a by-hand look.

### Changed
- `ProcessTime_Inserted` is now a BITMASK, matching this project's
  `isReplaced`/`isMarked`/`isReviewed` convention, instead of a plain 0/1
  flag: bit 1 (1) = this correl's OCR result has been extracted and cached,
  bit 2 (2) = the row has been written into an output workbook, `3` = both
  done. A pre-v2.15.0 mapping's plain `1` is migrated to `3` once, on load
  (never to just bit 2, since a legacy write could only happen after OCR
  succeeded). `PhaseOrder`'s `ProcessTime` entry gained `BitValue = 3`.

### Notes
- New pure helpers (`Get-ProcessTimeMigratedInsertedValue`,
  `Get-ProcessTimeOutputTag`, `Get-ProcessTimeOutputFileName`,
  `Resolve-ProcessTimeOutputDir`, `Get-ProcessTimeCheckSummaryLine`) are
  unit-tested in `Tests\Test-ProcessTimeParse.ps1`. `Resolve-ProcessTimeRowPlan`'s
  signature changed from a single `-Inserted` bool to `-OcrDone`/`-WriteDone`;
  the only callers (`ProcessTime.ps1` and its test file) were updated.
  Still no PowerShell/Excel in this dev environment -- confirm the legacy
  migration, the per-tag write + failure isolation, and the manual-check
  summary against a real work folder on an office PC.

## 2026-07-21 - ProcessTime: fix Write-stage cast crash + a broken unit test (v2.14.1)

Two bugs the operator hit on the first real office-PC run of v2.14.0
(`-Stage Write -Force` against 21 real rows), reported with the actual
console output.

### Fixed
- `-Stage Write` crashed writing the output workbook: `[FAIL] could not
  write process-time workbook: ... 型 'System.Int32' のオブジェクトを型
  'System.String' にキャストできません。` (`Unable to cast object of type
  'System.Int32' to type 'System.String'`). Root cause: PowerShell 5.1's COM
  property-set binder can cache a conversion rule for a `Range.Value2`
  setter call from the FIRST value type it sees and misapply that cached
  rule to a LATER `Value2` call with a different value type -- the exact
  same bug class already fixed once in this repo (`FillCheckSheet.ps1`'s
  `Set-RangeValue2`, v2.10.8). `Write-ProcessTimeWorkbook`'s new (v2.14.0)
  vertical layout writes column 1 (`No.`) as an `[int]` and every other
  column as a `[string]` on the same worksheet, which is exactly the
  alternating-type pattern that trips the stale cache. Promoted
  `Set-RangeValue2` into the shared `ExcelHelpers.ps1` (was local to
  `FillCheckSheet.ps1`) and switched every `Value2` write in
  `Write-ProcessTimeWorkbook` (header row, data rows, the renumber pass) to
  go through it; a genuinely bad cell (protected sheet, etc.) still surfaces
  its real COM error instead of being masked by the retry.
- `Tests\Test-ProcessTimeParse.ps1`: `[FAIL] a full row beats a NEWER
  partial row`. v2.14.0's `-MinimumTimeOfDay` default (09:00) on
  `Select-ProcessTimeRow` silently changed this PRE-EXISTING test's
  behavior -- one of its two rows starts at 01:21, which the new default
  now drops before rank is even compared, so only the partial row survived
  filtering and "won" by having no competition. This test predates v2.14.0
  and is about rank beating recency (a full row beats a newer partial row),
  not about the 09:00 history filter, so it now passes
  `-MinimumTimeOfDay ([timespan]::Zero)` explicitly to opt out, matching
  the parameter's own documented escape hatch. Audited every other
  pre-existing `Select-ProcessTimeRow` / `Get-NewestProcessTimeRow` call in
  the test file for the same class of silent breakage; none of the others
  were affected (their expected-winner row was already >= 09:00, or the
  filtered-out row was never the expected pick to begin with).

### Notes
- Still no PowerShell/Excel in this dev environment -- confirm `-Stage
  Write -Force` against a real work folder (the exact repro that surfaced
  the cast bug) and re-run `Tests\Run-Tests.ps1` on an office PC.

## 2026-07-21 - ProcessTime: JDL/JRV split output + OCR robustness fixes (v2.14.0)

Layered on top of v2.13.0's Stage/sidecar split, using real OCR content the
operator supplied for JDL/JRV correls. Same root cause class as v2.12.x: the
recognizer reconstructs a wide HM table imperfectly, and the exact-match /
column-position assumptions from earlier versions kept discarding correct
screenshots or picking the wrong row.

### Fixed
- Correlation ids with an OCR-inserted space (`J IDSCS4S`, `J IGPF05S`) now
  fold to the same key as the space-free id: `ConvertTo-ProcessTimeCorrelKey`
  (`ProcessTimeParse.ps1`) drops whitespace before applying the existing
  glyph-confusion folds (I/L/|/!->1, O/Q->0, S->5, B->8, Z->2). Previously
  these JDL screenshots were rejected outright because the exact-plus-glyph-
  fold comparison never accounted for inserted spaces.
- Correlation-id ownership is now evidence about the WHOLE exported picture,
  not just the one OCR line carrying the timestamps: Windows OCR frequently
  returns the far-right correl-id cell on a separate reconstructed line from
  the start/end timestamps. `ConvertFrom-ProcessTimeOcrLines` now also
  checks every line in the picture for the correl id (`CorrelSeen` is
  promoted picture-wide) instead of only the timestamp row's own line.
- History rows before the operator's actual working window no longer win
  by confidence rank against a genuine daytime row on the same picture: a
  real JRV sample showed a 13:44 daytime run and a 00:17 historical run for
  the same correl, and the old rank-based tiebreak could pick the midnight
  row when the daytime row's id read with lower confidence. `Select-
  ProcessTimeRow` and `Get-NewestProcessTimeRow` gained `-MinimumTimeOfDay`
  (default 09:00, both the OCR and archived-text tiers) that drops rows
  before it; a picture whose rows are ALL pre-09:00 is now diagnosed as
  "skipped as history" instead of a generic "no usable time row" miss.
- Record-count (shori-kensu) recovery: (1) English OCR sometimes reads only
  the date and the 14-digit creation stamp cleanly (dropping the ja
  recognizer's fuller time-of-day read) but reads the count fine --
  `ConvertFrom-ProcessTimeOcrLines` now joins that count onto the matching
  ja timestamp row by the shared creation stamp instead of losing it; (2)
  some JDL rows lose the blank data-creation column entirely, so
  `Get-ProcessTimeRecordCount` falls back to reading the count immediately
  before the black result diamond (unambiguous, and only used when the
  normal datestamp anchor is absent); (3) the count regex now requires a
  non-alphanumeric boundary on both sides so a digit embedded in the correl
  id itself (e.g. `JIGPFO5S`) is never mistaken for the count.

### Added
- `ProcessTime.OutputDirectory` config + `-OutputDirectory` param: output is
  now two operator-requested workbooks, `<label>(JDL).xlsx` and
  `<label>(JRV).xlsx` in this directory (default `<WorkDir>`; legacy
  `OutputPath` is still honored as a directory hint when `OutputDirectory`
  is blank), each correl classified by whether its mapping `Excel_NAME`
  contains "JDL" or "JRV" (a row matching neither aborts the write with an
  explicit error rather than filing it under a guess). `Write-
  ProcessTimeWorkbook`'s layout changed to the requested vertical form --
  `No.` / `GIFT/GFIX` / correl / start / end / duration / count / job, one
  row per side per correl, grouped by job (all GIFT rows then all GFIX rows
  per job) -- with autofilter, borders, header styling, and GIFT rows
  highlighted. Composes with v2.13.0's `-Stage`: the per-correl sidecar
  cache (`snap\ProcessTime\<correl>\result.json`) stores the same combined
  GIFT+GFIX row either stage reads from, so `-Stage Write` still needs no
  evidence workbook or OCR to produce the JDL/JRV split.
- New real-OCR-derived unit test fixtures in `Tests\Test-ProcessTimeParse.ps1`
  covering the whitespace-tolerant id fold, split-line picture ownership,
  the daytime-vs-midnight selection case, the JDL diamond-anchor count
  fallback, and the en-US/ja count join.

### Notes
- No PowerShell/Excel in this dev environment -- the pure `ProcessTimeParse.ps1`
  logic is unit-tested; the `Write-ProcessTimeWorkbook` flattening/styling and
  the JDL/JRV classification are static-checked only. Confirm on an office PC:
  a real JDL screenshot whose id OCR'd with a leading-space, a picture whose
  correl id lands on a different OCR line than its timestamps, a correl with
  both a genuine daytime run and pre-09:00 history on the same page, and the
  two output workbooks' styling (autofilter/borders/GIFT highlight).

## 2026-07-21 - ProcessTime: staged Ocr/Write control + sidecar-based re-run detection (v2.13.0)

PR #118 (Codex, "picture-wide correl ownership, split JDL/JRV outputs, and
OCR robustness fixes") was opened and closed within seconds with an EMPTY
diff -- its head branch pointed at the exact same commit as `main` (0 files
changed, 0 commits), even though the PR description and follow-up comments
described substantial work. None of that work actually exists in this repo.
This release is a fresh implementation of a related, explicitly requested
follow-up: independent control over the ProcessTime phase's two stages, and
smarter non `-Force` re-run detection.

### Added
- `-Stage Ocr | Write | Both` (default `Both`) on `ProcessTime.ps1`, plus a
  matching `ProcessTime.Stage` config default and a `stage` interactive menu
  option (`VerifyConfig.psd1`, `VerifyTool.ps1`). `Ocr` extracts GIFT/GFIX
  for pending correls and caches the result to a new per-correl sidecar
  (`WorkDir\snap\ProcessTime\<correl>\result.json`) without ever opening or
  writing the output workbook. `Write` writes the output workbook purely
  from already-cached sidecars, without opening any evidence workbook or
  running OCR at all -- a correl with no cached sidecar is reported as a
  `[MISS]` and left pending rather than silently triggering OCR. `Both`
  (the previous, only behavior) OCRs whatever is still needed and then
  writes whatever is still needed, reusing any sidecar already on disk
  instead of redoing OCR for it.
- Sidecar-based per-row re-run detection: non `-Force` re-runs used to gate
  BOTH stages off the single shared `ProcessTime_Inserted` flag (set only
  once a row is written into the shared output `.xlsx`), which cannot tell
  "already OCR'd, just needs writing" apart from "never touched at all" --
  exactly the distinction a `-Stage Write` rerun needs. The OCR stage is now
  considered done for a correl once its `snap\ProcessTime\<correl>\
  result.json` sidecar exists (a per-correl filesystem check, independent of
  the shared output workbook); the write stage is still gated on
  `ProcessTime_Inserted`, as before. New pure `Resolve-ProcessTimeRowPlan`
  (`ProcessTimeParse.ps1`, unit-tested) resolves `-Stage` + both signals +
  `-Force` into per-row `NeedsOcr` / `NeedsWrite` decisions. A row already
  fully done before this cache existed (`ProcessTime_Inserted=1`, no
  sidecar) is treated as OCR-already-done rather than needing a fresh redo,
  so upgrading to this version does not trigger a mass re-OCR of every
  historical row on the next run.
- `Both`-stage runs now skip opening any evidence workbook at all when every
  pending row already has a cached sidecar (only the write phase runs), and
  a pure `-Stage Write` run never opens one either -- a real efficiency
  change, not just a bookkeeping one.

### Notes
- No PowerShell/Excel in this dev environment (consistent with this
  project's established constraint) -- `Resolve-ProcessTimeRowPlan`'s
  decision table is unit-tested (`Tests\Test-ProcessTimeParse.ps1`); the
  sidecar read/write, the two-phase `ProcessTime.ps1` driver, and the new
  CLI/menu wiring are static-checked only. Confirm on an office PC: a fresh
  `-Stage Ocr` run caches sidecars and leaves the output workbook untouched;
  a follow-up `-Stage Write` run (no Excel/OCR opened) writes them and sets
  `ProcessTime_Inserted`; a plain `-Phase ProcessTime` (Both, non `-Force`)
  re-run against an already-fully-processed work folder does no OCR and
  writes nothing (fully skipped); and a `-Stage Write` run against a correl
  with no prior `-Stage Ocr` pass reports a `[MISS]` instead of silently
  running OCR.

## 2026-07-21 - ProcessTime: OCR date correction + no-label picture fallback (v2.12.4)

Two follow-ups the operator asked for after v2.12.3, both driven by the same
GFIX debug data.

### Fixed
- OCR date-digit correction. The ja recognizer misreads a DATE digit in the
  start-time column (`2026/05/29` read as `2026/05/23`) while the time of day
  is correct; the 14-digit data-creation datestamp is a pure Latin-digit run
  that the en-US recognizer reads cleanly. New pure `Get-ProcessTimeDateHints`
  (`ProcessTimeParse.ps1`) parses en-US datestamps into trusted start
  datetimes; `ConvertFrom-ProcessTimeOcrLines` gained `-StartDateHints` -- a
  row whose start time-of-day matches a hint's but whose date differs adopts
  the hint's date (end time shifted by the same delta), keeping the ja
  recognizer's more complete time-of-day read. `Read-ProcessTimeOcrLines`
  (`ProcessTime.ps1`) now keeps the en-US-only rows separately and returns
  `@{ Lines; DateHints }`; the corrected row is tagged `DateCorrected` and
  surfaced as a `note:` on the console line. No hint / matching-date hint =
  no change (workbooks that already read correctly are untouched).

### Added
- No-label positional fallback. When a side has no per-correl `Correl_ID_S`
  text label in column B (some hand-made workbooks omit it),
  `Resolve-ProcessTimeSide` no longer returns immediately -- it now scans
  EVERY picture on the sheet (`wholesheet` tier, up to 12) and accepts the
  one that OCRs as a full HM row for THIS correl (fuzzy id, from v2.12.3).
  The HM row's two-datetime structure is itself the type classifier: the
  Excel send-metadata strip, the MQ transfer table, and the Jenkins file
  list never produce a full start+end HM row, so only the HM screenshot
  qualifies, and `RequireCorrel` keeps a multi-correl no-label sheet from
  returning a neighbor's picture. Picture order (confirmed via `Probe-Shapes`:
  GIFT = Excel-strip, HM, MQ, ..., Jenkins; GFIX = Excel-strip, HM, ...,
  Jenkins) is therefore not relied on -- content is.

### Notes
- No PowerShell/Excel here -- pure logic (date hints/correction, the fuzzy
  matcher, the whole-sheet tier's selection reuse) is unit-tested and static-
  checked; run `Tests\Run-Tests.ps1` on Windows PS 5.1. The `wholesheet`
  fallback OCRs up to 12 pictures on a no-label side; it early-exits on the
  first accepted HM row, but a side that genuinely has no data for the correl
  (e.g. the GIFT side of a GFIX-only correl) will OCR all candidates before
  reporting "not detected" -- correct, but slower than the old immediate
  label-not-found return. Confirm on an office PC.

## 2026-07-21 - ProcessTime: fuzzy correl-id matching + record-count column (v2.12.3)

Driven by a second office-PC debug session on the GFIX side. Real `.ocr.txt`
dumps + the source screenshots proved TWO root causes behind rows that came
out `GFIX: not detected` even though the HM screenshot was present and its
time rows were read cleanly:

1. The correct HM picture WAS found (above the label) and OCR'd two full
   time rows, but was thrown away because the content gate did an EXACT
   correl-id substring match and the recognizer reads `JIGPKB1S` as
   `JIGPKBIS` (the digit `1` as letter `I`). Every above-label candidate
   (`RequireCorrel`) was rejected with "correl id not in OCR text".
2. Some workbooks (e.g. `KJRVWD50`) carry no per-correl text label on a
   side, so the label anchor is not found at all. (For those GFIX-only
   correls the GIFT side genuinely has no data, so the label-not-found ->
   return is correct there; the general no-label positional fallback is
   still open -- see below.)

The operator also asked for the HM row's record count (shori-kensu, e.g.
`11,262` / `2,370`) in the output.

### Fixed
- Correl-id content validation is now OCR-glyph tolerant. New pure
  `ConvertTo-ProcessTimeCorrelKey` / `Test-ProcessTimeCorrelSeen`
  (`ProcessTimeParse.ps1`) fold the letter<->digit pairs the recognizer
  confuses on the fixed-pitch id (`I/L/|/!`->1, `O/Q`->0, `S`->5, `B`->8,
  `Z`->2) on BOTH the correl id and the OCR line before comparing;
  `ConvertFrom-ProcessTimeOcrLines`'s `CorrelSeen` uses it instead of the
  old exact `IndexOf`. This alone recovers the GFIX HM rows that were being
  rejected purely for the `1<->I` misread, and does NOT touch the trusted
  in-section path, so workbooks that already resolved are unaffected. The
  distinguishing letters (J G D M K P C R F Y U) and digits 3/4/6/7/9 are
  left alone so two genuinely different correls do not collapse.

### Added
- Record-count column. New pure `Get-ProcessTimeRecordCount`
  (`ProcessTimeParse.ps1`) reads the HM row's count after the 14-digit
  data-creation datestamp (stripping OCR's internal spaces: `1 1 ,262` ->
  `11,262`, and `0`), anchored so the proc-time column is never mistaken
  for it. Surfaced as a per-row `RecordCount` field, threaded through
  `Resolve-ProcessTimeSide`, and written as new `GIFT Count` / `GFIX Count`
  columns in `ProcessTime_<Owner>.xlsx` (also shown in the console line as
  `count=...`). The archived tier fills it too: `ConvertFrom-HmPageText`
  (`SnapVerify.ps1`) now returns the `RecordCount` field (fields[7]).
- Unit tests (`Tests\Test-ProcessTimeParse.ps1`) use the REAL office-PC OCR
  strings: `JIGPKBIS` folds equal to `JIGPKB1S`; a `K`-vs-`M` neighbor does
  NOT false-match; `1 1 ,262` -> `11,262`; a `0` count; no-datestamp -> ''.

### Notes
- No PowerShell/Excel in this dev environment -- the pure logic is
  unit-tested (static-checked here; run `Tests\Run-Tests.ps1` on a Windows
  PS 5.1 host) and the Excel COM / column-write path is static-checked only.
  Confirm on an office PC that the previously-`not detected` GFIX rows (the
  `*B1S` / `*O5S` correls) now resolve and that `GIFT Count` / `GFIX Count`
  populate.
- OCR date noise is unchanged and out of scope: the ja recognizer can misread
  a date digit (observed `2026/05/29` read as `2026/05/23`) while the times
  are correct -- the derived duration and the count are right, the date may
  be off by a digit. A "merge en-US date + ja time" pass is possible later.
- Still open (deferred): the no-label positional fallback (pull every picture
  on a side when the label is not found, classify each as HM/MQ/Jenkins by
  OCR content, take the HM one). The picture ORDER is confirmed by
  `Probe-Shapes` (GIFT: Excel-strip, HM, MQ, ..., Jenkins; GFIX: Excel-strip,
  HM, ..., Jenkins), so it is buildable, but was not needed for the confirmed
  failing rows (their misses were the `1<->I` gate, not a missing label).

## 2026-07-20 - ProcessTime: parse the OCR the recognizers ACTUALLY produce + content-validated picture candidates (v2.12.2)

Driven by the first full office-PC run (43 rows, ALL `not detected [none]`,
32 export folders): the real `.ocr.txt` dumps showed the ja recognizer reads
the HM rows COMPLETELY but injects spaces inside every time token
(`10 :58 :20`, `00 :00 : 0 1`) and garbles the status literal
(sei-TEI-shuuryo for normal-end), while the en-US recognizer reads the date
columns but drops the time-of-day entirely -- so the strict
`\d{2}:\d{2}:\d{2}` datetime anchor matched zero lines on every one of the
43 rows. Separately, 11 of the 43 rows (the hand-made `*JDLW*` workbooks;
9 unique correls -- `JIDSCS4S` / `JIDSQS4S` are each mapped twice) hit
`[MISS] no exportable HM picture`: their HM picture sits ABOVE the found
correl label (picture Tops 29-688 vs label Tops 886-1469) where neither
search tier ever looked, which is also why only 32 (not 43) per-correl
export folders were created.

### Fixed
- `ConvertFrom-ProcessTimeOcrLines` (`ProcessTimeParse.ps1`) now repairs
  OCR-injected whitespace inside time tokens before anchoring: new pure
  `ConvertTo-ProcessTimeNormalizedLine` rewrites every loose H:M:S cluster
  (spaces around the colons and even between the two digits of one field)
  to canonical zero-padded `HH:mm:ss`, leaving 14-digit datetime columns
  and `1 ,036` record counts untouched. The date-to-time gap in the
  datetime anchor is capped at 5 spaces so a date whose own time was
  dropped by OCR can never pair with a time from a later column (the
  en-US date-only rows now correctly yield NO row instead of a potential
  invented-midnight row).
- Status literal matching is fuzzy: after the exact normal-end/abend
  literals miss, a `...shuuryo` match classifies by the preceding
  characters (sei -> normal-end, i -> abend) and reports the CANONICAL
  literal, so the observed sei-TEI-shuuryo garble still counts.

### Added
- Cross-check mechanism: every parsed row now also carries
  `PageDuration` (the page's own proc-time column, first standalone
  `HH:mm:ss` after the datetimes) and `CorrelSeen` (whether the target
  correl id appears verbatim in the OCR line). `Resolve-ProcessTimeSide`
  compares the derived end-start duration against `PageDuration` and
  prints a `note:` on mismatch (derived wins); a row picked from a
  relaxed picture candidate without `CorrelSeen` is flagged.
- Partial extraction instead of blanket misses: a line with ONE readable
  datetime plus a status-ish literal becomes a `Partial` row (start
  kept, end `$null`); the phase reports `start <t>; end NOT read`, fills
  the duration from `PageDuration` when available (real on-page
  evidence, tagged in the note), writes the partial row into the
  ProcessTime workbook with source `ocr-partial[:<tier>]`, and keeps the
  per-side mapping flag at `2` (only a full start+end read sets `1`).
  New pure `Select-ProcessTimeRow` / `Get-ProcessTimeRowRank` implement
  the preference order (full beats partial, correl-seen beats unseen,
  newest StartTime among equals -- the established newest-wins rule).
- Detailed miss reporting: new pure `Get-ProcessTimeOcrMissNote`
  summarizes WHY a pooled OCR read yielded nothing ("N with a date but
  no readable time-of-day", "no date/time tokens recognized"), printed
  per candidate and folded into the final `not detected` note; a missing
  recv sheet or unfound correl label now also says so explicitly
  (previously silent `[none]`).
- Non-standard workbook layouts: `Resolve-ProcessTimeSide` now tries
  CONTENT-VALIDATED picture candidates in confidence order -- (1) the
  correl's section picture (position trusted, as before); (2) up to 2
  pictures below the label (the first is position-trusted only when the
  section itself had no picture, i.e. the old v2.12.1 retry target; the
  second must show the correl id in its OCR text); (3) up to 3 pictures
  ABOVE the label, nearest first, accepted ONLY when the correl id is
  seen (position proves nothing up there). This reaches the `*JDLW*`
  hand-made workbooks whose HM picture sits above the label / whose
  label column collapses the section to one row.
  `Export-SheetPicturesToPng` (`EvidenceImageExport.ps1`) gained an
  optional `FromBottom` flag (existing callers unchanged) for the
  nearest-above-first order. Candidate PNGs/dumps are name-tagged
  (`<side>_<correl>_belowlabel_01.png` etc.); the trusted section tier
  keeps the v2.12.1 names.
- `Tests\Test-ProcessTimeParse.ps1`: the REAL office-PC OCR lines (ja
  spaced-time + garbled-literal rows, en-US date-only row) are now
  fixtures; 46 assertions cover normalization, fuzzy status, partial
  rows, PageDuration capture, rank/selection, and the miss notes.
- `-Force` reruns no longer stack duplicate rows in the output workbook:
  `Write-ProcessTimeWorkbook` deletes any existing row whose
  (Excel_NAME, Correl_ID_S) pair is being rewritten this run before
  appending, so the workbook keeps ONE row per correl (the first
  office-PC run already wrote 43 all-blank rows; the redo replaces them
  instead of appending 43 more).
- Duplicate mapping rows for one correl (observed: `JIDSCS4S` /
  `JIDSQS4S` each mapped twice) are extracted ONCE per run; later
  duplicates mirror the first occurrence's per-side flags with a
  `[DIAG]` pointing at the mapping instead of redoing export+OCR and
  writing a second identical workbook row.

### Notes
- The 43-rows-vs-32-folders question from the run log: 32 rows exported at
  least one PNG (32 unique correls -> 32 folders under `snap\ProcessTime`);
  the 11 `[MISS]` rows never created a folder. Two of those correls are
  duplicated mapping rows (`JIDSCS4S`, `JIDSQS4S`) -- worth checking whether
  the duplication is intended.
- Pure logic green under portable pwsh 7 in this dev env
  (`Tests\Test-ProcessTimeParse.ps1` 46/46; full `Run-Tests.ps1` has only
  the 2 pre-existing Linux path-separator failures in Test-EvidencePlan,
  which pass on Windows). The COM/OCR candidate loop is static-checked
  only -- confirm on the office PC, especially: a standard workbook still
  resolves from the section picture in one OCR pass; a `*JDLW*` workbook
  now finds its above-label picture; and the GIFT side of the `*JDLW*`
  workbooks now explains itself (missing sheet vs missing label).

## 2026-07-16 - ProcessTime OCR robustness + workbook loose-match (v2.12.1)

Synthesis of the open ProcessTime follow-up PRs (#111, #112, #113); PR #112
was closed with no committed diff, so its intent is folded in here.

### Fixed
- `ProcessTime.ps1` OCR tier ran too rarely and left nothing to debug when it
  did. `Export-CorrelPicture` now prints `[DIAG]`/`[MISS]` instead of silently
  returning `$null`, and when the strict correl-section bounds find no picture
  it retries once from the correl label down to the sheet end (still capped at
  the first picture). `Resolve-ProcessTimeSide` logs each `[OCR] ... lang=...`
  invocation and writes the pooled OCR lines to a `<base>_NN.ocr.txt` sidecar
  next to the exported PNG so a zero-match run is diagnosable from the actual
  recognized text.
- `ProcessTime.ps1` `-OcrLanguage` now defaults to `''` (en-US only); set it
  to e.g. `ja` to also pool the Japanese recognizer. The startup banner and
  per-image dumps make the effective language explicit.
- The two sides of one correl no longer collide on the same
  `<correl>_NN.png` / `.ocr.txt` in the shared per-correl export dir:
  `Export-CorrelPicture` takes a `BaseName` and `Resolve-ProcessTimeSide`
  threads `GIFT_<correl>` / `GFIX_<correl>`. Stale `<base>_*.png` / `<base>_*.txt`
  from a previous run are cleared before export so a fresh MISS can't be
  masked by last run's leftovers.
- `Tests\Test-ProcessTimeParse.ps1` compares parsed datetimes via
  `.ToString('yyyy/MM/dd HH:mm:ss')` instead of the culture-dependent
  `[string]$dt` cast, so the assertions pass on a JP-locale host (PR #111).

### Added
- `Export-SheetPicturesToPng` (`EvidenceImageExport.ps1`) gained an optional
  `MaxPictures` cap (0 = unlimited, existing callers unchanged) so
  ProcessTime's "label to sheet end" retry exports only the one HM screenshot
  it needs instead of chart-exporting every picture on a busy sheet
  (PR #112 intent).
- `WorkbookResolver.ps1` gained `Convert-WorkbookNameForLooseMatch` /
  `Find-LooseWorkbookCandidates`, used as a last-resort fallback in
  `Find-WorkbookByExcelName` (after exact / wildcard / full-width all miss) to
  tolerate transposed J/W prefixes and full-width/half-width variants, emitting
  a `[WARN]` when the loose match is used (PR #113).

### Notes
- No Windows/Excel/OCR in this dev environment: `ProcessTimeParse.ps1` pure
  logic is unit-tested; the Excel COM / picture-export / real OCR paths are
  static-checked only. Confirm on an office PC that the retry export, the
  `.ocr.txt` dumps, the per-side base names, and the loose workbook match
  behave against a real evidence workbook.

## 2026-07-16 - ProcessTime phase: HM processing start/end/duration extraction (v2.12.0)

### Added
- New `ProcessTime` phase (`ProcessTime.ps1`) extracts each correl's HM
  batch processing start time / end time (and derives the duration) for
  both the GIFT and GFIX sides, then appends one summary row per correl to
  a standalone evidence workbook (`ProcessTime_<Owner>.xlsx` by default).
- Two-tier source per side, cheapest/most-accurate first: (1) the archived
  Ctrl+A page text `HmSnap.ps1` already saved at snap time
  (`snap\GIFT_HM\<correl>.txt` / `GFIX_HM`, when `SnapVerify.SaveText` was
  on), re-parsed with the existing `SnapVerify.ps1` `ConvertFrom-HmPageText`;
  (2) OCR of the HM screenshot already inserted into the evidence workbook
  by ReplaceGift/ReplaceGfix (new `Export-CorrelPicture`, which locates the
  correl's `Correl_ID_S` label in column `Replace.ColAnchor` on the
  GIFT/GFIX jushin-kekka sheet and exports the first picture in that
  section -- always the HM screenshot, even on the GFIX sheet where a log
  block follows in the same section), read via `OcrWindows.ps1`'s
  `Invoke-WinOcrFile` in both en-US and a configured secondary language.
- New pure library `ProcessTimeParse.ps1` (unit-tested in
  `Tests\Test-ProcessTimeParse.ps1`): `Get-ProcessDurationText`,
  `ConvertFrom-ProcessTimeOcrLines` (anchors on two datetime tokens + a
  status literal per OCR'd row instead of trusting column position), and
  `Get-NewestProcessTimeRow` (newest-by-StartTime).
- Three new mapping columns (`MappingStore.ps1`): `GIFT_ProcessTime` /
  `GFIX_ProcessTime` (informational per-side result) and
  `ProcessTime_Inserted` (this phase's plain 0/1 `Get-PendingRows` field).
- New `ProcessTime` config block in `VerifyConfig.psd1`, `Scripts.ProcessTime`,
  a `PhaseOrder` entry (after `ReplaceDf`, before `MarkGift`), and `Aliases`
  (`ProcessTime`/`Pt`/`ProcTime`). Wired into `VerifyTool.ps1`
  (`-Phase ProcessTime`, respects `-Force`/`-DryRun`). `ProcessTime` added to
  `ConfigOverlay.ps1`'s `excel` editor group per this repo's schema-drift
  convention. New `ProjectLabels.ps1` `SheetProcessTime` label.

### Notes
- No Windows/Excel/OCR in this dev environment: `ProcessTimeParse.ps1`'s
  pure logic is unit-tested, but the Excel COM (label-cell find,
  section-bounds, picture export, workbook create/append) and the real HM
  screenshot OCR quality are static-checked only -- confirm on an office PC
  against a real evidence workbook, including a correl whose archived
  `snap\GIFT_HM\<correl>.txt` is missing (forces the OCR tier), before
  trusting this in production.

## 2026-07-14 - Four-direction snap crop, per-side + per-snap-folder (v2.11.0)

### Added
- Snap screenshot cropping (HM/MQ/Jenkins) is now directionally controllable
  instead of a single uniform `Window.CropPx` trimmed off all four sides.
  New `Window.CropLeft`/`CropTop`/`CropRight`/`CropBottom` (default `-1` =
  inherit `CropPx` for that side) let an operator crop one edge by a
  different amount than the others. New `Window.CropByFolder` (empty `@{}`
  by default) narrows this further to one snap folder (`GIFT_HM`, `GFIX_HM`,
  `GIFT_MQ`, `GIFT_Jenkins`, `GFIX_Jenkins`, `GIFT_noGfixfile`): each entry
  may set any of `Left`/`Top`/`Right`/`Bottom` (px), falling back to the
  resolved global `Crop<Side>`/`CropPx` value for any side left out --
  mirrors the existing `Df.CropLeft/Top/Right/Bottom` pattern, applied
  per-folder.
- New pure `Resolve-DirectionalCrop` (`ScreenRegion.ps1`, unit-tested)
  resolves `CropPx` + global per-side overrides + a per-folder override into
  four concrete non-negative ints. `VerifyTool.ps1`'s new `Resolve-FolderCrop`
  wraps it per phase dispatch and threads the result as new
  `-CropLeft`/`-CropTop`/`-CropRight`/`-CropBottom` params to
  `HmSnap.ps1`/`MqSnap.ps1`/`JenkinsSnap.ps1`/`Crop-Snap.ps1` (each script's
  own `Invoke-CropPng`/`Invoke-CropDir` extended in place with the same
  `-1`-sentinel-inherits-`cropPx` fallback, so a bare `-CropPx`-only
  invocation is unchanged).
- The interactive menu's `c` option now accepts a plain number (uniform,
  unchanged) or `L,T,R,B` (e.g. `6,8,6,10`) to set the four sides
  individually; the status display shows `CropPx : 6` when uniform or
  `CropPx : 6 (L6/T8/R6/B10)` once any side diverges. New CLI params
  `-CropLeft`/`-CropTop`/`-CropRight`/`-CropBottom` (default `-1`) mirror
  `-CropPx`'s CLI > config precedence and are remembered in
  `verify_session.json`.

### Notes
- Every new field defaults to inherit-CropPx / empty-CropByFolder, so no
  existing work folder's crop behavior changes until an operator opts in.
  Documented in `ConfigOverlay.ps1`'s InitConfig readme text,
  `verify_config.example.json`, and `README.md`. `Window` was already a
  named `snap` group in `Get-ConfigOverlayGroups`, so `CropByFolder`'s
  nested per-folder hashtables walk/edit generically in the
  `-Phase InitConfig -Interactive` field walker with no further code change
  (confirmed by reading `Expand-ConfigWalkPath`'s generic hashtable
  recursion). No PowerShell/Excel in this dev environment -- static-checked
  only (parse review + hand-traced logic); confirm the resolved crop math
  against a real HM/MQ/Jenkins screenshot and the `-Phase InitConfig` walker
  on an office PC.

## 2026-07-10 - Mark image-match: PadWidth/PadHeight box-size margin (v2.10.10)

### Added
- `Find-MarkBoxByImage` (`Mark.ps1`) now accepts optional `PadWidth`/
  `PadHeight` keys on a `Mark.Boxes` entry, alongside the existing `PadX`/
  `PadY`: a constant amount added to the drawn box's `Width`/`Height` (fixed-
  size branch) or to the matched crop's own pixel size before scaling
  (crop-sized branch, same as `PadX`/`PadY`'s existing `2 * pad` treatment).
  Motivating case: `GFIX_Jenkins` marks a Jenkins file-list entry whose on-
  page position differs from `GIFT_Jenkins` (confirmed via `Probe-Shapes.ps1`
  -- their `Template` anchor position genuinely differs, `PadX`/`PadY` fixes
  that), and the entry's filename length varies per correl, so a single
  fixed `Width` sometimes falls short.

### Notes
- `PadWidth`/`PadHeight` are a FIXED number applied to every correl in the
  folder -- they widen/heighten the box by a constant margin, they do NOT
  make it track each correl's actual on-page content length. This is step
  one of an iterative fix (operator explicitly asked for the constant-pad
  knob first); a true per-correl auto-size still needs a measured source
  (e.g. SnapVerify's M5 `loc.json` pixel-localisation rect, or an OCR-based
  text-width measurement like `GfixLog.AutoHighlightWidth` uses for the GFIX
  log highlight) and is not wired into plain `Template` boxes yet -- tracked
  as a follow-up. Documented in `mark_templates/README.txt`'s per-box
  overrides list and `verify_config.example.json`'s `_TemplateExample`.
  Static-checked only (no Windows/Excel in this dev environment) -- confirm
  on an office PC.

## 2026-07-09 - MarkDf: Template image-match now works on cell-range (CellCols) boxes (v2.10.9)

### Fixed
- **A `Mark.Boxes` entry with BOTH `CellCols` and `Template` silently ignored
  the `Template`**: the box-placement loop in `Mark.ps1` branched on
  `CellCols` FIRST and only ran the image-recognition path
  (`Find-MarkBoxByImage`, v2.9.23) in the non-cell branch, so a cell-range
  box could never opt into template matching -- the operator's DF config
  (`CellCols='AW:BC'; RowsFromBottom=2; Template='DfSame.png'`) kept
  producing plain `[MARK]` lines at the fixed cell position. This matters
  for DF specifically: since v2.9.31 `Df.CaptureMode` defaults to `window`,
  so the df.exe same-content button's on-image position moves with however
  the operator sized the window -- a cell-anchored rectangle cannot track
  it (confirmed on a real workbook: marks landed off the button). The
  template match is now tried FIRST for both box kinds; a cell-range box
  falls back to its legacy cell placement (and an offset box to its fixed
  offset) when there is no `Template`, the file is missing, or no match --
  behavior for boxes without `Template` is unchanged. `[MARK-IMG] ...
  (live)` in the console confirms the match fired; `Find-MarkBoxByImage`
  itself is untouched (DF snap PNGs already live at `snap\DF\<correl>.png`,
  so the source-image lookup just works).
- `mark_templates/README.txt` documents the cell-range case + the DF
  example.

### Notes
- Sizing on a match keeps the v2.9.31 rules: this DF box has no
  `Width`/`Height`, so the drawn rectangle takes the template crop's own
  size (scaled to sheet points; add `PadX`/`PadY` for margin). Add
  `Width`/`Height` to the box to force a fixed size with the match as
  anchor. Static-checked only -- confirm `[MARK-IMG]` placement on the DF
  sheet on an office PC.

## 2026-07-09 - CheckSheet date root cause fixed (PS COM binder cast) + DeliverMail filename prefix fallback (v2.10.8)

### Fixed
- **FillCheckSheet column-B date -- actual root cause identified from the
  office-PC log**: the write threw a managed InvalidCastException ("Unable
  to cast object of type 'System.Double' to type 'System.String'", Japanese
  .NET message in the log) out of `$cell.Value2 = <OADate double>` while the
  five STRING columns in the same rows wrote fine. That cast never happens
  inside Excel -- it is PowerShell 5.1's COM binder: the dynamic call site
  for the `Value2` setter caches a conversion rule from a previous (string)
  binding and force-casts the next value through it. Fixes, layered:
  1. New `Set-RangeValue2` helper routes every cell write: normal assignment
     first, and on any exception one retry via IDispatch `InvokeMember`
     (`SetProperty`), which bypasses the PS binder and its cached rule
     entirely. A genuinely bad cell (protected sheet etc.) fails the retry
     too and the ORIGINAL error message propagates.
  2. Last-resort tier for the date only: write it as TEXT (`yyyy/MM/dd`) --
     the cell already carries the date NumberFormat (v2.10.7 sets it before
     the value), so Excel parses the text into a real date; the verify
     accepts the parsed serial via the new `AcceptSerial` argument. Tier-1's
     warning is only surfaced when this tier also fails, and a recovered
     date prints an `[INFO] ... recovered by writing the date as text` line.
  3. Verify warnings now also report which write path ran (`via assign` /
     `via invokemember`).
- **DeliverMail body listed a bare workbook filename** (e.g. `KJODWWB5.xlsx`
  instead of `J4検証資料(...)_KJODWWB5.xlsx`) whenever neither the mapping
  row's legacy `Excel_Prefix` nor `Workbook.ExcelPrefix` was set -- the
  on-disk prefix fallback FillCheckSheet gained in v2.9.29 was never applied
  to the mail body. The fallback is now a shared
  `Resolve-ExcelPrefixWithDisk` (WorkbookResolver.ps1, unit-tested,
  non-interactive `FullWidthFallback Reject`): legacy row column ->
  `Workbook.ExcelPrefix` -> the prefix the real evidence file already
  carries on disk. FillCheckSheet's inline copy was replaced by the shared
  helper; DeliverMail now uses it for the `{3}` body filename, with the same
  `[INFO] ... using prefix found on disk` console note.

### Notes
- The proper per-project fix remains setting `Workbook.ExcelPrefix` in the
  work folder's `verify_config.json` -- the on-disk fallback is a safety
  net, not the primary source. The legacy mapping `Excel_Prefix` column is
  no longer generated anywhere and is safe to delete from existing mapping
  CSVs; it is still honored as a per-row override when present.
- Pure logic (prefix recovery) is unit-tested; the COM write paths are
  static-checked only. Confirm on an office PC: a real date in column B
  (watch for `via invokemember` / the text-fallback INFO in the console),
  and the DeliverMail body now carrying the full prefixed filename.

## 2026-07-09 - CheckSheet date-write hardening + config layering consolidation (v2.10.7)

### Fixed
- **FillCheckSheet column-B (date) write**: two robustness fixes for the
  operator-reported "date write failed" WARN (office-PC log still pending;
  these address the two failure modes reproducible from the code alone):
  1. The date NumberFormat is now applied BEFORE the value is written.
     Writing the OADate serial into a cell still formatted `@` (text)
     stores the digits as text, and re-formatting afterwards does not
     convert it back -- the cell keeps showing `46212`-style text.
     Format-first makes the serial land as a real date in one pass. A
     failed format-set is now itself a visible `[WARN]` instead of a bare
     `catch {}`.
  2. The date format mirrored from the row above is no longer trusted
     blindly: `@` (text) and `General` are rejected (either one renders
     the serial as a bare number / text -- the exact blank/garbled column-B
     symptom) and the configured `CheckSheet.DateFormat` fallback is used
     instead.
- **FillCheckSheet write-verify diagnostics**: `Set-CellChecked`'s WARN
  line now reports the written value, the raw readback (value + .NET type),
  and the cell context -- address, NumberFormat, merged-cell flag, sheet
  `ProtectContents` -- so the next failure log pinpoints WHICH of the known
  causes (protected sheet / merged cell / text format / silent no-op) fired,
  instead of only "did not verify". The numeric verify no longer does a
  blind `[double]` cast on the readback (a text readback used to throw
  inside the check and surface as a misleading "write failed" exception);
  it parses and compares, so number-stored-as-text is reported as a
  mismatch with the actual readback shown.

### Changed
- **CheckSheet path now persists to the WORK FOLDER, not the global session
  file**: the first-run prompt's answer is written into this work folder's
  `verify_config.json` as `CheckSheet.Path` via the new
  `Save-ConfigOverlayValue` (ConfigOverlay.ps1) -- the check sheet is
  project-scoped, and remembering it in `verify_session.json` (old
  behavior) leaked one project's path into every other work folder that had
  no explicit config. The session file remains a legacy read fallback and
  the fallback store when the JSON cannot be written (locked/open file).
  `verify_session.json` is now reserved for machine/operator state
  (WorkDir pointer, Owner, window size, DfExePath -- df.exe location is a
  property of the PC, so it deliberately stays session-first).

### Added
- `Save-ConfigOverlayValue` (ConfigOverlay.ps1): persist ONE dotted-path
  value into a sparse `verify_config.json`, creating the file when absent,
  preserving every operator value and the `_README`/`_SCHEMA` metadata
  keys, and refusing to touch an unparseable file or overwrite through a
  non-object ancestor. Unit-tested in `Tests\Test-ConfigOverlay.ps1`.
- `docs/Configuration.md`: the config layering reference -- the three
  files (`VerifyConfig.psd1` = shipped defaults only / `verify_config.json`
  in WorkDir = single source of truth for everything project-scoped /
  `verify_session.json` = machine+operator ephemera), runtime precedence,
  the travels-with-the-work-folder rule of thumb, a field-by-field
  inventory of paths/prefixes, and the known sharp edges (array-wholesale
  overlay merge, global-session leaks, editor-group drift guard).

### Notes
- Static-checked only (no Windows/Excel in this dev environment). Confirm
  on an office PC: the CheckSheet first-run prompt writing
  `CheckSheet.Path` into `verify_config.json`, and column B landing as a
  real date on the shared check sheet. If the date WARN fires again, the
  new diagnostic suffix (`addr=... fmt=... merged/sheetProtected`) in the
  console log identifies the cause -- send that log.

## 2026-07-08 - Repo hygiene: untrack IDE workspace + session state; generalization roadmap + sanitization audit (v2.10.6)

### Changed
- Stopped tracking `.metadata/` (a whole committed Eclipse/RAD workspace: IDE
  logs carrying the corporate proxy hostname and `C:\Users\<employee-id>`
  paths, server configs, caches), `.project`, and `verify_session.json` (live
  per-operator session state with real work paths / owner name / internal UNC
  share). Files stay on disk; a new `.gitignore` keeps them and other runtime
  or evidence artifacts (`snap/`, `status/`, `bk/`, `mapping_*.csv`,
  workbooks, screenshots, `mark_templates/*.png`) from ever being committed
  again. First step (M0) of the main-branch sanitization plan.
- **Pull caveat for existing clones**: pulling this change tries to DELETE the
  now-untracked files where they are unmodified and raises modify/delete
  conflicts where they are modified. `verify_session.json` is safe to lose
  (regenerated; re-asks WorkDir/Owner once). Close Eclipse/RAD first and copy
  `.metadata` aside if its workspace state matters; being gitignored, a
  restored copy is not re-tracked.

### Added
- `docs/Generalization-Roadmap.md`: staged plan for evolving the tool into a
  generic, profile-driven "evidence workbench" -- branch strategy
  (`spec/gift-gfix` snapshot + progressively sanitized `main`, fresh-history
  repo for any public release since git history is not sanitizable in place),
  tip-sanitization checklist S1-S10 from the 2026-07 repo audit, target
  core/engine/adapters/profiles layering with a file-by-file map, AI
  onboarding (`Describe` phase) design, and milestones M0-M6.
- `docs/Sanitization-Audit.md`: the full audit report (masked literals):
  repo-visibility headline + flip-private recommendation, tip findings
  mapped to S-items, why git history can never be published, module
  coupling classification for all files, split-now vs defer-to-M6
  strategy analysis.

## 2026-07-07 - MarkGfix log highlight: fix auto-width measurement (DPI + GDI/GDI+ mismatch) + per-row diagnostics (v2.10.5)

### Fixed
- The MarkGfix / MarkGfixLog auto-width yellow highlight
  (`GfixLog.AutoHighlightWidth`) kept computing a wrong width on the office
  PC even after the v2.9.24 GenericTypographic fix. Two independent math
  defects in the measurement chain:
  1. **Hardcoded 96-DPI conversion (highlight too LONG on scaled
     displays).** `Get-AutoHighlightColEnd` converted the measured pixel
     width to points with a fixed `* 0.75`, but `Get-TextPixelWidth`
     measures on a `Graphics` from a fresh `Bitmap(1,1)`, which inherits the
     PROCESS'S SCREEN DPI -- and powershell.exe is DPI-aware, so on a
     125%/150%-scaled laptop (the common office setup) the pixels came back
     at 120/144 DPI and the fixed conversion inflated the width by
     1.25x/1.5x. `Get-TextPixelWidth` now pins its bitmap to 96 DPI
     (`SetResolution`), making the documented px->points contract (x 0.75)
     exact on every display scale.
  2. **GDI+ vs GDI renderer mismatch (highlight too SHORT).** Excel renders
     cell text with GDI, whose hinted/bitmap advance widths for classic
     Japanese fonts like MS Gothic run wider than the ideal typographic
     advance (8 px vs 7.33 px per half-width char at 11pt/96dpi -- MS Gothic
     carries embedded bitmap strikes at these sizes). Measuring with GDI+
     `GenericTypographic` (the only path until now) therefore undershot ~8%
     on a long `Command:` line, ending the highlight before the text does.
     New `Get-TextPointWidthInfo` (`ExcelHelpers.ps1`) measures with GDI
     first (`System.Windows.Forms.TextRenderer`, `NoPadding|SingleLine`,
     converted with the REAL screen DPI), falling back to the 96-DPI-pinned
     GDI+ path when WinForms is unavailable.
- Whichever tier measured, the result is now floored at the ideal
  fixed-pitch character-cell width -- new pure `Get-TextCellUnits`
  (half-width chars incl. halfwidth katakana = 0.5 em, full-width = 1.0 em)
  times the font size in points -- so the highlight can never end short of
  the text's nominal advance ("mark enough cells"); the `HighlightColEnd`
  cap still bounds it above, exactly as before. A total measurement failure
  still falls back to the fixed `HighlightColEnd` (legacy full width).
- The COM column-width read's fallback default was corrected from 59.0 to
  48.0 points (the real width of Excel's standard 8.43-char column at
  96 DPI: 64 px x 0.75); it is only used when the per-column `.Width` read
  throws.

### Added
- Per-row width diagnostics: every `Get-AutoHighlightColEnd` decision or
  fallback (no text in the cell, measurement failure, and the full success
  breakdown: char count, font/size/bold, points, measurement source
  `gdi`/`gdiplus`/`floor` (+`+floor` when the char-cell floor won), DPI,
  pixels, floor points, final column range/pad/cap, any failed column-width
  reads) is returned in a new `Diag` array from `Invoke-GfixLogHighlight`
  and printed by both callers (`[GfixLog width]` in Mark.ps1, `[width]` in
  MarkGfixLog.ps1). Previously every failure path silently returned the
  fixed `HighlightColEnd`, which is indistinguishable from AutoWidth being
  off -- same lesson as the v2.10.2 `[rowinfo]` diagnostics.
- `Mark.ps1` / `MarkGfixLog.ps1` now `Add-Type System.Windows.Forms`
  (try/catch, warn-only) for the TextRenderer tier; a failed load just
  drops that tier.
- `Tests\Test-ExcelHelpers.ps1`: unit tests for `Get-TextCellUnits`
  (empty/null, ASCII, trailing space, full-width A/katakana/kanji,
  halfwidth katakana, mixed, ASCII Command: line = len/2 units).

### Notes
- No new config fields; `GfixLog.AutoHighlightWidth` / `HighlightPadCols` /
  `Replace.GfixLogFontName/Size` drive it exactly as before.
- Pure logic verified under portable pwsh 7 in this dev env
  (`Tests\Test-ExcelHelpers.ps1` 19/19 green; full `Run-Tests.ps1` parse
  check clean -- the 2 EvidencePlan failures are pre-existing Linux
  path-separator artifacts, confirmed identical on the unmodified tree).
  The GDI/GDI+/COM paths are static-checked only -- confirm the measured
  width on an office PC and read the new `[GfixLog width]` line: `Source`
  says which renderer answered and `dpi` exposes the display scale that
  used to corrupt the math.

## 2026-07-06 - GIFT_MQ row-info: fall back to the "Number of records" header when the per-record regex misses (v2.10.4)

### Fixed
- Real-world `.ocr.txt` dumps (v2.10.3) showed the actual bug behind the
  wrong GIFT_MQ box position: OCR read `Number of records 1` cleanly (the
  `en-US` pass), yet `ConvertFrom-MqPageText`'s strict 9-field-per-line regex
  never matched the record line itself (mangled by OCR spacing/noise), so
  `ConvertTo-MarkMqRowInfo` returned `$null` for every one of 4 correls in a
  workbook -- all four were genuine 1-record correls, so the box should have
  shifted up one row (`(1-2) * 63.8 = -63.8`) but instead silently kept the
  row-2 baseline, landing on the wrong spot.
- `ConvertFrom-MqPageText` already extracts this same header into
  `$parsed.NumRecords` (`Number of records\s+(\d+)`), it just was never
  consulted as a fallback. `ConvertTo-MarkMqRowInfo` now falls back to it
  whenever the per-record row match comes up empty: individual records can't
  be told apart without a parsed row, so this assumes the target -- always
  the LAST/newest one per this project's convention -- is the final row
  (`NumRecords`). `NumRecords = 1` is the common, fully unambiguous case:
  there is only one row to point at, no assumption needed. Source is tagged
  `<tier>-header` (e.g. `ocr-header`) so it's visible in `[ROW ]`/`[rowinfo]`
  output that this came from the header count rather than a matched record.
- This applies to both the `.txt` and `ocr` tiers (they share this parsing
  tail); the `.mqrow.json` sidecar tier is unaffected (already exact, since
  it is computed live at snap time).

## 2026-07-06 - GIFT_MQ OCR tier: dump reconstructed rows for debugging (v2.10.3)

### Added
- `Get-MarkMqRowInfoFromOcr` now writes every reconstructed row from both
  `en-US` and `ja` to `<WorkDir>\snap\GIFT_MQ\<correl>.ocr.txt` (labeled per
  language, including a `FAILED` marker if a language's OCR call threw), and
  prints a `[rowinfo] ocr: dumped reconstructed rows to ...` line pointing at
  it. Same idea as SendVsGift Stage 2's per-correl `_ocr.txt` dump.

### Notes
- First real-world OCR run (v2.10.2) showed OCR genuinely reading
  substantial text (`en-US`: 17 rows/506 chars, `ja`: 16 rows/593 chars) yet
  matching 0 MQ records -- with counts alone there was no way to tell whether
  that's mostly non-table page furniture (title/buttons/column headers)
  crowding out the ~4 real record lines, a single OCR misread breaking
  `ConvertFrom-MqPageText`'s strict anchored regex (it has no fuzzy-match
  tolerance, unlike `Compare-SendRecordCheck`), or a row-reconstruction
  tolerance issue splitting one real record line into several fragments.
  This dump makes that diagnosable directly from the actual text instead of
  guessing further regex/tolerance changes blind.

## 2026-07-06 - GIFT_MQ row-info fallback chain: diagnostics on every failure path (v2.10.2)

### Fixed
- All three GIFT_MQ row-position fallback tiers (`Get-MarkMqRowInfoFromSidecar`
  / `-FromArchivedText` / `-FromOcr`, `Mark.ps1`) failed completely silently:
  a missing sidecar/`.txt`/PNG, a read/parse error, or an OCR engine failure
  each just returned `$null` with a bare `catch {}`, so an operator seeing the
  `[WARN] ... row info unavailable` line had no way to tell which of the 3
  tiers were tried or why each one came up empty (first real-world report:
  all 4 correls in a workbook hit the WARN with zero visibility into whether
  it was a missing sidecar, a missing archive, or a failed OCR call).
- Every failure path now prints a `[rowinfo]` diagnostic line before falling
  through to the next tier: sidecar/txt report the exact path checked and
  whether it was missing/unreadable/had no matching row; the OCR tier
  additionally reports the PNG path, and on a successful OCR call, the actual
  recognizer language used, its text-read strategy, and the character count
  it extracted -- so it's visible when the English pack isn't installed and
  `Get-WinOcrEngine` silently fell back to the user-profile (e.g. Japanese)
  recognizer, or when OCR ran but read too little/garbled text to match any
  MQ record row.

### Added
- The OCR tier (`Get-MarkMqRowInfoFromOcr`) now applies the two lessons
  already learned the hard way in the SendVsGift Stage 2 OCR work (see
  `docs/SendVsGift.md` "Troubleshooting: OCR reads nothing"), since MQ's raw
  page text is the same shape of problem (9 TAB-separated fields per
  record): (1) the recognizer can fragment ONE wide row into SEVERAL OCR
  "lines", so it no longer trusts the engine's own line breaks -- it reuses
  `SendMetadata.ps1`'s `ConvertTo-SendRowLines` to reconstruct true rows by
  re-clustering word boxes on vertical position; (2) the `ja` recognizer
  garbles ASCII digit runs on this font family while `en-US` reads them
  cleanly (and vice versa), so it now OCRs with BOTH `en-US` and `ja` and
  pools every reconstructed row from both languages before parsing -- a
  garbled read from one language just fails to match and is ignored, a clean
  read from the other produces the hit. `[rowinfo]` now prints one line per
  language attempted (engine, strategy, row count, char count).
- No behavior change to box placement -- purely additive/improved fallback
  logic and console output.

### Changed
- `Mark.Boxes.GIFT_MQ.RowHeight` changed from `0` (disabled) to `63.8`, so the
  v2.10.0 row-position feature is now active by default instead of needing a
  manual opt-in. Measured via `Probe-Shapes.ps1` against a real J4 evidence
  workbook: two 2-record correls (`JIDSM01S`, `JIGPM01S`) had their
  hand-verified mark box at `OffsetY` 177.0 / 176.9 (matching the existing
  `BaseRow=2` default almost exactly), while a 1-record correl (`JIGPMA1S`)
  landed at `OffsetY` 113.2 -- one row up, a delta of 63.75, essentially
  identical to the box's own `Height` (63). `BaseRow` stays `2`.
- `verify_config.example.json` updated to match.

### Notes
- **Per-work-folder `verify_config.json` overlays do NOT auto-pick this up.**
  `Mark.Boxes.<folder>` is an array; `Merge-ConfigHashtable`
  (`ConfigOverlay.ps1`) replaces arrays wholesale rather than merging their
  contents, and `-Phase InitConfig` repair treats a whole array as one atomic
  schema field -- so a `verify_config.json` that already has a `GIFT_MQ`
  entry (from any earlier `InitConfig` run) keeps overriding this default,
  `BaseRow`/`RowHeight` included, until the operator adds those two keys to
  that JSON entry by hand (or deletes the `GIFT_MQ` key from their overlay's
  `Boxes` object to fall through to this default).
- Still static-checked only in this dev environment -- confirm the box lands
  correctly on a real 1-record and 3+-record correl on an office PC, and
  re-measure via `Probe-Shapes.ps1` if it looks off (a 3+-record sample would
  further validate the linear `RowHeight` assumption beyond the 1-vs-2-record
  data point above).

## 2026-07-06 - GIFT_MQ Mark: row-position aware red-box placement (v2.10.0)

### Added
- `Mark.Boxes.GIFT_MQ` (and any other box, opt-in) can now carry `BaseRow` /
  `RowHeight` keys. Some correls show only 1 MQ record on the transfer-status
  page, most show 2, and some show 3 or more retries; the red box must always
  land on the LAST/newest record for that correl (the same row
  `Test-MqRecord`'s newest-wins verdict already picked), not always the row
  the box's fixed `OffsetY` was originally calibrated against (`BaseRow`,
  default 2 = the common 2-record case). When `RowHeight` (points, > 0) is
  set, `Mark.ps1` adds `(actualRow - BaseRow) * RowHeight` to `OffsetY`
  before drawing.
- The actual row index + total record count are resolved through a 3-tier
  fallback chain, every tier reading only files already saved under
  `WorkDir\snap\<folder>\<correl>.*` (no Excel/Edge involved, never blocks
  Mark):
  1. `<correl>.mqrow.json` -- a new sidecar `MqSnap.ps1` writes right after
     the F2 verdict, using the exact same pure `Get-MatchedRowIndex`
     (`SnapVerify.ps1`) that already backs the M5/F5 `.loc.json`
     pixel-localisation sidecar, but decoupled from that feature's pixel
     geometry calibration (`SnapVerify.Localize.MqRow1Top/RowHeight/...`) --
     this path only needs the row's parse-order position, not its pixel
     rect, so it works with zero extra config.
  2. A re-parse of the archived Ctrl+A page capture `<correl>.txt` (already
     saved whenever `SnapVerify.SaveText` is on) via the same pure
     `ConvertFrom-MqPageText` + `Get-MatchedRowIndex` (`Expected = $null` ->
     newest-overall, matching the common `SnapVerify.TimeCheck = $false`
     default), for evidence snapped before this feature existed or where the
     sidecar is otherwise missing.
  3. Last resort: English Windows OCR (`OcrWindows.ps1`) of the source PNG,
     parsed the same way -- MQ records are ASCII/numeric, a reasonable OCR
     target. Only reached when both the sidecar and the archived `.txt` are
     missing.
- New `Mark.ps1` functions: `Get-MarkMqRowInfoFromSidecar`,
  `Get-MarkMqRowInfoFromArchivedText`, `Get-MarkMqRowInfoFromOcr`, the
  dispatcher `Get-MarkMqRowInfo`, and shared parser `ConvertTo-MarkMqRowInfo`.
  `Mark.ps1` now dot-sources `SnapVerify.ps1` and `OcrWindows.ps1` (both
  already no-`param()` dot-source-safe) for this chain; either file being
  missing only disables its own fallback tier and never blocks marking.

### Notes
- Ships with `RowHeight = 0` on `GIFT_MQ` in both `VerifyConfig.psd1` and
  `verify_config.example.json`, which keeps the legacy fixed-offset behavior
  byte-for-byte unchanged until an operator sets a real value. The actual
  row-to-row point spacing (and whether `BaseRow = 2` needs adjusting) must
  be measured on an office PC -- e.g. via `Probe-Shapes.ps1` against a sample
  evidence workbook with a 1-record or 3-record correl -- since this dev
  environment has no Windows/Excel/MQ page access to derive it. Static-
  checked only: confirm the `.mqrow.json` write, the `.txt`/OCR fallback
  parsing, and the resulting box position on an office PC once `RowHeight`
  is set.

## 2026-07-06 - Mark image-match anchor-only sizing + snap-time template-hit sidecar; DfSnap window default; FillCheckSheet write verification (v2.9.31)

### Fixed
- **A `Mark.Boxes` entry with `Template` sized the drawn red box from the
  template crop's own pixel dimensions whenever a match was found, ignoring
  the box's own `Width`/`Height`.** This was fine for a box whose whole point
  IS the crop (`GIFT_noGfixfile`'s `StampImage`), but broke as soon as
  `Template` was added to an existing fixed-size box (`GIFT_Jenkins`/
  `GFIX_Jenkins`, previously `Width=288.8`/`Height=18.8` via
  `OffsetX`/`OffsetY`): the box shrank to the anchor crop's own size instead
  of staying `288.8x18.8`. `Find-MarkBoxByImage` (`Mark.ps1`) now checks for
  `Width`/`Height` on the box first -- when either is present, `Template`
  only supplies the anchor (top-left corner, still shiftable via
  `PadX`/`PadY`) and the configured `Width`/`Height` are used as-is; a box
  with neither keeps the old crop-derived-size behavior.
- **`FillCheckSheet.ps1`'s cell writes could fail silently.** Each of the 6
  written columns (date + 5 others) was a bare `try { ... } catch {}` around
  `.Value2 = ...` with no readback, so an exception or a silent no-op write
  was swallowed with zero diagnostic and the run still printed `[OK] wrote N
  row(s)` even when column B (date) came back blank. New `Set-CellChecked`
  writes then reads back every cell and compares; a mismatch/exception is now
  logged (`[WARN] <label> write failed/did not verify (row N)`) and the final
  `[OK]` summary + `status\progress.jsonl` event reflect actual outcomes.

### Added
- **Snap-time template-hit sidecar.** `JenkinsSnap.ps1` (GiftJenkins /
  GfixJenkins / GiftJenkinsNoFile) accepts `-MarkBoxes`
  (`Config.Mark.Boxes[<folder>]`, threaded from `VerifyTool.ps1`) and, right
  after each screenshot is saved, runs the same `Locate-ByImage.ps1` match
  for every box carrying a `Template` key against the page as just captured,
  caching hits to `snap\<folder>\<correl>.tplhit.json`
  (`SnapLocalize.ps1`'s new `Write-MarkTemplateHits`). `Mark.ps1` reads this
  sidecar first (`Get-MarkTemplateHitFromSidecar`) instead of re-scanning the
  archived PNG, falling back to a live match when the sidecar is missing, has
  no entry for that box, names a different Template, or was recorded against
  a different-sized PNG. Zero new config fields -- reuses the existing
  `Mark.Boxes[<folder>].Template` opt-in key. Console output now tags which
  anchor source fired: `[MARK-IMG]`/`[STAMP-IMG]` each print `(sidecar)` or
  `(live)`.
- `Df.CaptureMode` default changed from `'region'` to `'window'`: DF snap now
  auto-fits the actual df.exe window size instead of assuming a fixed
  `1250x657` rectangle. The existing fallback to `region` on an invalid
  handle/rect is unchanged and is now the safety net rather than the
  default.

### Notes
- Static-checked only (no Windows/Excel/Edge in this dev environment):
  confirm the anchor-only sizing once real `GIFT_Jenkins`/`GFIX_Jenkins`
  `Template` crops are added, confirm the `.tplhit.json` sidecar is written
  and actually consumed (not silently falling back to live every run),
  confirm `window` capture mode against a real df.exe window, and confirm
  `FillCheckSheet`'s verified writes on the real check-sheet workbook.

## 2026-07-03 - Document versioning policy and automation guidance (v2.9.30)

### Added
- Added `docs/Versioning.md` to document the repository version format, bump decision guide, changelog expectations, and a lightweight PowerShell-friendly release automation approach.
- Linked the versioning policy from `README.md` and `CLAUDE.md` so operators and future LLM sessions can find the rule quickly.

### Notes
- Documentation-only change; no runtime behavior changed.

## 2026-07-03 - FillCheckSheet: on-disk prefix fallback + CheckSheetPath remembered (v2.9.29)

### Fixed
- **Check-sheet row F (review target) could list a filename that didn't
  match the real workbook.** `FillCheckSheet.ps1` built the filename purely
  from `Resolve-ExcelPrefix` (mapping row's legacy `Excel_Prefix` column,
  else `Workbook.ExcelPrefix`) with no way to tell "deliberately no prefix"
  from "nothing configured for this row" -- a row lacking both (e.g. an
  older-vintage mapping row, or a run where `Workbook.ExcelPrefix` isn't set
  in `verify_config.json`) silently produced a bare, unprefixed name even
  when every sibling row in the same run got the full
  `J4...(...)_<Excel_NAME>.xlsx` prefix from their own legacy column value.
  `FillCheckSheet.ps1` now takes a new `-EvidenceDir` param (default
  `<WorkDir>\evidence`, same convention as `DeliverFiles`/`DeliverMail`) and,
  whenever the resolved prefix comes back blank, looks up the real evidence
  file on disk (`Find-WorkbookByExcelName`) and recovers its actual prefix
  via the existing `Get-PrefixFromFilename` (previously only used by
  `DeliverFiles`'s bare-name-fallback path, read here in the opposite
  direction) -- so the check sheet always lists the filename that is
  actually on disk. `VerifyTool.ps1`'s `CheckSheet` dispatch threads
  `State.EvidenceDir` through.
- **`CheckSheetPath` prompted on every single run even after answering it.**
  The path prompt lived inside `FillCheckSheet.ps1` itself; whatever the
  operator typed there was a local variable that vanished when the script
  returned -- `VerifyTool.ps1`'s session save (`verify_session.json`) had
  already run *before* dispatch, so the answer was never persisted and the
  next run prompted again from scratch (this was silent: config *was* being
  read correctly, `CheckSheet.Path` was just genuinely unset). The prompt
  moved up into `VerifyTool.ps1`'s `CheckSheet` dispatch itself (mirroring
  the existing `DfExePath` first-run-prompt-then-remember pattern): State
  (CLI/session/menu `k`) wins, then config `CheckSheet.Path`, and only if
  both are empty does it prompt once and immediately save the answer to
  `verify_session.json` with a `[TIP]` pointing at `-Phase InitConfig` to set
  `CheckSheet.Path` permanently instead.

### Added
- The check-sheet row preview (`Show-Plan`) now prints column B's date
  (`yyyy/MM/dd`) alongside each planned row, so the operator can see the
  date that's about to be written (today, real date value, format mirrored
  from the row above -- unchanged behavior, equivalent to pressing Ctrl+;)
  without having to inspect the workbook directly.

### Notes
- Static-checked only (no Windows/Excel in this dev environment); confirm
  the on-disk prefix fallback and the CheckSheetPath remember-once flow on
  an office PC.

## 2026-07-03 - InitConfig: fix GetNewClosure() losing ConfigOverlay.ps1 functions (v2.9.28)

### Fixed
- `-Phase InitConfig`'s repair/full-snapshot writer (`$writeOverlay`, built
  via `{...}.GetNewClosure()` so it can be invoked from more than one call
  site with its own captured `$dest`/`$dryRunFlag`/etc.) threw
  `Get-ConfigOverlayJson`/`Get-ConfigOverlayReadmeText : ... 用語 ... 認識
  されません` (`CommandNotFoundException`) on a real Windows/PowerShell run.
  `GetNewClosure()` snapshots *variables* from the defining scope into a
  detached session state, but does not carry over *functions* -- the two
  `ConfigOverlay.ps1` functions only exist because that file is dot-sourced
  at the top of `VerifyTool.ps1`, so they were unreachable from inside the
  closure.
- The same detachment silently dropped the script's top-level
  `$ErrorActionPreference = 'Stop'` override -- the closure's own scope
  falls back to PowerShell's true default `Continue` -- so the
  `CommandNotFoundException`, and a real follow-on `WriteAllText`
  `IOException` (verify_config.json open in another program), were both
  non-terminating: the run printed `[OK] wrote/updated work-folder config
  overlay` and `[OK] wrote config field guide` even though neither file was
  written correctly.
- Fix: capture `Resolve-ToolPath $Config 'ConfigOverlay'` (a plain string,
  which `GetNewClosure()` DOES preserve) and re-dot-source it at the top of
  the closure body -- this loads the functions into the closure's own
  scope regardless of where/when it is invoked -- and set
  `$ErrorActionPreference = 'Stop'` there too, so a real failure (e.g. a
  locked destination file) now stops and reports instead of limping on to
  a false `[OK]`.

### Notes
- Root-caused from an operator's actual console output on the first real
  Windows/PowerShell exercise of the InitConfig repair path -- confirms the
  repo's long-standing "static-checked only" caveat on InitConfig was
  hiding this. No PowerShell in this dev environment to re-run
  `Tests\Run-Tests.ps1`; confirm both the default (non-interactive) repair
  path and the `-Interactive` editor's save on an office PC, including the
  locked-file retry behavior in `Invoke-ConfigEditorSave`.

## 2026-07-03 - Mark.Boxes: StampImage image-recognition-only stamp (v2.9.27)

### Added
- **`StampImage`**: a new key usable alongside `Template` on any
  `Mark.Boxes` entry. When the `Template` crop matches on the source snap
  PNG (`Locate-ByImage.ps1`, the existing LockBits scan used by plain
  Template boxes), `StampImage` is inserted (native size, brought to front)
  at the matched+scaled location instead of a red rectangle.
- **Deliberately no fixed-offset fallback.** Unlike a plain Template box
  (falls back to `OffsetX/OffsetY` on a miss), a `StampImage` box only ever
  draws when the pattern is actually found -- a miss means nothing is
  inserted (`[SKIP-STAMP]` in the console), because for this use case "not
  found" is itself the correct, common outcome (no past-data file exists).
- New `ExcelHelpers.ps1` `Insert-PictureAtPointBringToFront` (raw
  point-coordinate insert, mirrors `Add-RedRectangle`'s shape but for a
  whole picture).
- Wired the default `Mark.Boxes.GIFT_noGfixfile` (previously `@()`) to
  `@{ Template = 'NoGfixHit.png'; StampImage = 'already_exists.png' }`.

### Notes
- This is a simpler, self-contained alternative to v2.9.26's
  `Mark.NoteStamps` for the same GIFT_noGfixfile past-data-hit annotation:
  it runs directly against the source snap PNG via live template matching
  and does not depend on `SnapVerify.Localize.Enabled` or a `.note.json`
  sidecar -- both are off/absent by default, which is why `Mark.NoteStamps`
  alone never actually fired in practice. Both mechanisms coexist without
  conflict (they trigger on different shape-metadata paths).
- Static-checked only (no Windows/Excel in this dev environment); needs a
  real `NoGfixHit.png` crop and `already_exists.png` added to
  `mark_templates/` before it does anything on an office PC.

## 2026-07-03 - Mark: NoteStamp images on verifyNote annotations (v2.9.26)

### Added
- **`Mark.NoteStamps`**: an opt-in way to insert a whole stamp image (e.g.
  `already_exists.png`, dropped into `mark_templates/`) next to a
  `verifyNote` annotation, alongside the existing red rectangle +
  `SnapVerify.NoGfixNoteColumn` text note. Keyed by the note's `Folder`
  value (the first `|` field of the AltText payload `EvidenceExecutor.ps1`
  stamps via `Set-ShapeMetadata 'verifyNote'`), so future note kinds can
  register a stamp later without touching `Mark.ps1`; only
  `GIFT_noGfixfile` (the F4/M6 past-data hit) is wired today. Each entry:
  `@{ Image; Column; RowOffset }` (default column `AF`, `RowOffset=0`).
- Reuses the pixel rect already carried in the `verifyNote` payload (from
  the snap-time `<correl>.loc.json` / `.note.json` sidecars, M5/M6) instead
  of re-scanning the source PNG for the orange Ctrl+F highlight band a
  second time at Mark time: the existing verifyNote block's scaled sheet-Y
  (`$top`) is fed through `Get-RowAtOrBelow` (with the same `-1`
  off-by-one correction `Get-PictureBottomRow` already uses, since
  `Get-RowAtOrBelow` returns the row *after* the target pixel) to get an
  Excel row, then the image is inserted at `(row + RowOffset, Column)`.
- New `ExcelHelpers.ps1` `Insert-PictureBringToFront` (same shape as
  `Insert-PictureSendToBack` but `ZOrder(0)`, since a stamp must sit on
  top of the base screenshot). The inserted picture is named
  `<NamePrefix>verifyNoteStamp_<correl>_0` so `Remove-MarkShapes` cleans
  it up on every idempotent Mark re-run like any other mark shape. A
  stamp failure (image not found, bad config) only warns; it never fails
  the surrounding verifyNote mark or blocks `isMarked`.
- Threaded `VerifyConfig.psd1` / `verify_config.json` -> `VerifyTool.ps1`
  (`-Mode Gift` only, mirroring `NoGfixNoteColumn`) -> `Mark.ps1
  -NoteStampConfig`. Documented in `mark_templates/README.txt` and
  `ConfigOverlay.ps1`'s InitConfig readme text.

### Notes
- Static-checked only (no Windows/Excel in this dev environment); confirm
  the row math and stamp placement on an office PC once `already_exists.png`
  is added to `mark_templates/`.

## 2026-07-02 - DeliverFiles unzip delivery, Review -J4 option, config field merge + _SCHEMA repair + walker rework (v2.9.25)

### Added
- **DeliverFiles: DATA unzip subfolders are delivered too** (operator item 1).
  DfSnap's isZip rows (v2.9.24) extract zips into `work\DATA\GIFT\unzip` /
  `work\DATA\GFIX\unzip`; DeliverFiles now copies those extracted files
  (matched per correl id, same `<correl>*` filter as the plain DATA files)
  into the matching `J4\DATA\GIFT\unzip` / `J4\DATA\GFIX\unzip` folders,
  creating the J4 `unzip` subfolder on first delivery. The unzip specs are
  optional: a work folder without them prints nothing. `-Backup` covers the
  overwritten J4 unzip files exactly like the plain DATA files.
- **Review phases: `-J4` / menu option `j4`** (operator item 2). All four
  review phases (`ReviewGift`/`ReviewGfix`/`ReviewDf`/`ReviewEvidence`) can
  now open the DELIVERED J4 workbook instead of the work `evidence` copy:
  new `VerifyTool.ps1 -J4` switch and a `j4` toggle in the interactive
  option prompt (shown as `ReviewJ4`), wired like `f=Force`. When ON, the
  Review dispatch resolves the J4 folder via the new canonical
  `J4EvidenceDir` (legacy fields honored, see below) and passes it as
  `ReviewEvidence.ps1 -EvidenceDir`; a missing J4 folder fails with the
  where-to-set-it message instead of opening nothing. Saves land on the J4
  file; the local mapping's review bits update as usual.
- **Config: duplicated fields merged into canonical top-level fields**
  (operator item 3a). `Mail.EvidenceFolder` and `DeliverFiles.J4EvidenceDir`
  were the same J4 evidence folder typed twice, `Reviewer.Address` the only
  address -- now there is ONE top-level `J4EvidenceDir` (read by
  DeliverFiles, BackupJ4, DeliverMail's body path `{2}`, and Review `-J4`)
  and ONE top-level `Address` (DeliverMail's To). New pure helpers
  `Get-ConfigJ4EvidenceDir` / `Get-ConfigReviewerAddress`
  (`ConfigOverlay.ps1`, unit-tested): a non-empty legacy field still WINS so
  existing configs behave unchanged, but InitConfig no longer generates the
  legacy duplicates, and a legacy value migrates into the canonical field
  when the snapshot is (re)generated (the live runtime config is never
  mutated by the scrub). `VerifyConfig.psd1`, `verify_config.example.json`,
  the editor groups (`path`/`mail` now list `J4EvidenceDir`/`Address`), the
  overlay README text, and every "set DeliverFiles.J4EvidenceDir or
  Mail.EvidenceFolder" error message were updated to the new field names.

### Fixed
- **InitConfig walker was broken: a group collapsed into ONE bogus
  "System.Object[]" field.** `Expand-ConfigWalkPath` / `Get-ConfigWalkLeaves`
  (v2.9.22) returned `,$array`; every caller wraps the call in `@(...)`, and
  that combination NESTS (exactly the PS 5.1 convention documented since
  v2.8.1: shared functions must return plain arrays). So `w` never actually
  walked the group's fields -- it prompted once for a stringified array and
  wrote garbage keys if answered. Both functions now return plain arrays;
  verified end-to-end with a scripted-input harness (group `wbs` walks its
  real 3+ fields, set/keep/delete all land on the right paths). This was
  found by actually RUNNING the editor under PowerShell 7 in this dev
  environment (portable pwsh), which previous static-check-only sessions
  could not do.
- **InitConfig repair dumped the whole snapshot into a sparse file**
  (operator item 3b: "the repair seems to repeat the whole file").
  v2.9.24's repair added every default field missing from the operator's
  file -- it could not tell "field the tool gained since" apart from "field
  the operator deliberately left out", so a sparse hand-written overlay
  ballooned into the full snapshot on the first repair. Snapshots now carry
  a `_SCHEMA` metadata key (the dotted field-path inventory at write time;
  stripped at runtime by the existing `Remove-ConfigMetadataKeys`, excluded
  from the group walker), and `Update-ConfigOverlayData` was reworked around
  it: repair appends ONLY default fields that are NOT in the file's stamp
  (i.e. genuinely new to the tool), never re-adds a field the operator
  deleted (stamp keeps it "known" via a union refresh), and a stamp-less
  file (older InitConfig or hand-written) is only STAMPED on its first
  repair -- values untouched, nothing added, with a console note pointing at
  `f=Force`/`i=Interactive` for the full field set. New pure
  `Get-ConfigSchemaPaths` + path helpers in `ConfigOverlay.ps1`; repair
  tests rewritten in `Tests\Test-ConfigOverlay.ps1` (stamp-less, stamped,
  deleted-field, second-run-idempotent cases).

### Changed
- **InitConfig `-Interactive` walker + save flow reworked to the operator's
  spec** (operator item 3c). `w` now runs a walk LOOP: pick a group (number
  or key), walk its fields one at a time (`Enter`=keep, value=set,
  `-d`=delete -- `-del` still accepted, delete confirm is a light `y/N` since
  nothing is on disk yet, `q`=stop), and when the group finishes the prompt
  offers the NEXT group / `s`=save / Enter=back to the menu instead of
  silently returning. Saving now happens INSIDE the editor through a writer
  callback (`Invoke-ConfigEditorSave`): a failed write (typically
  verify_config.json open/locked in another program) no longer crashes the
  phase and loses every edit -- the operator is told to close the file, then
  `r`=retry the write, Enter=back to the menu with all edits kept,
  `q`=quit discarding. The editor tracks unsaved edits and warns on `q`.
  The same writer serves the non-interactive paths (repair/Force/dry-run),
  so backup/README behavior is identical everywhere.

Verified in this dev environment under portable PowerShell 7: full
`Tests\Run-Tests.ps1` (all suites green; the 2 EvidencePlan "\\ vs /" fails
are Linux path-separator artifacts), an end-to-end InitConfig
snapshot/repair/overlay-load smoke, a scripted-input harness driving the
editor's walk loop + `-d` delete + save-retry + dirty-quit paths, and a real
`DeliverFiles -SkipExcel` run against a fake work folder (unzip files landed
in `J4\DATA\...\unzip`, sources untouched). Excel COM paths (the `-J4`
review open) are static-checked only -- confirm on an office PC, and re-run
the suite once under Windows PS 5.1.

## 2026-07-02 - GFIX log font size + highlight measurement fixes, InitConfig repair mode, DfSnap isZip unzip-compare (v2.9.24)

### Added
- **ReplaceGfix: forced font SIZE on the pasted GFIX log** (operator bug 1:
  "all text should be MS Gothic and size 11"). v2.9.23 forced only the font
  NAME; the size still came from the workbook default. `Write-LogLines`
  (`ExcelHelpers.ps1`) gained a `FontSize` parameter, threaded through
  `EvidenceExecutor.ps1`'s `Invoke-EvidencePlan -GfixLogFontSize` and a new
  `ReplaceEvidence.ps1 -GfixLogFontSize` parameter (default `11`). New
  `Replace.GfixLogFontSize` config field (default `11`; `0` leaves the
  workbook's default size untouched), threaded by `VerifyTool.ps1` and
  documented in `verify_config.example.json` + the ConfigOverlay README text.
- **InitConfig repair/update mode** (operator bug 3: "it always generates a
  new one; sometimes I just want to update it"). When `verify_config.json`
  already exists, a plain `-Phase InitConfig` run now REPAIRS it instead of
  rewriting a full snapshot: the operator's file is kept exactly as-is
  (values untouched, a sparse hand-written file stays sparse) and only
  config fields the tool gained since the file was written are added -- each
  added dotted path is listed on the console, and a run with nothing to add
  changes nothing. `f=Force` performs the old full-snapshot regenerate
  (loaded values still survive via the merge; a `.bak` is kept either way).
  A file that fails to parse is NOT touched (explicit error + hint instead).
  New pure `Update-ConfigOverlayData` in `ConfigOverlay.ps1` (recursive
  add-missing-keys; existing scalars/arrays kept wholesale, matching the
  runtime merge semantics), unit-tested in `Tests\Test-ConfigOverlay.ps1`.
- **DfSnap: isZip rows compare the UNZIPPED data** (operator bug 4). Rows
  whose mapping `isZip`/`isZIP` flag is `1` hold ZIP archives on both sides;
  df.exe used to be launched on the two zip binaries, which compares
  nothing meaningful. DfSnap now extracts each side's zip into
  `DATA\GIFT\unzip` / `DATA\GFIX\unzip` (named after the correl id, same
  convention as SendVsGift's `data\unzip`) and launches df.exe on the two
  extracted files. Zip discovery + entry selection mirror SendVsGift's
  proven logic (exact `<correl>.zip` first, then prefixed zips, then any
  readable prefixed file; entry matched by name/basename, else the single
  entry). A flagged row with no readable zip on one side falls back to the
  plain data file with a warning; an extraction failure (e.g. multi-entry
  zip with no matching entry) fails the row (`progress.jsonl` `unzip/fail`)
  instead of silently comparing zips. Zip helpers were exercised end-to-end
  with real archives (PS 7 on the build box); the df.exe/capture flow is
  unchanged.

### Fixed
- **GFIX-log highlight width detection** (operator bug 2: "highlight longer
  or shorter"). Three fixes in `ExcelHelpers.ps1`:
  (1) `Get-TextPixelWidth` now measures with `StringFormat.GenericTypographic`
  (+ `MeasureTrailingSpaces`) -- plain `MeasureString` pads the result with
  layout margins (roughly an em of slack), which pushed the auto-sized
  highlight several grid columns LONGER than the text on narrow-column
  evidence sheets.
  (2) `Get-AutoHighlightColEnd` / `Invoke-GfixLogHighlight` gained optional
  `FontName`/`FontSize` overrides: `VerifyTool.ps1` passes
  `Replace.GfixLogFontName/GfixLogFontSize` into MarkGfix (`Mark.ps1
  -GfixLogFontName/-GfixLogFontSize`) and `MarkGfixLog.ps1`
  (`-FontName/-FontSize`), so the width is measured with the font the log
  was actually PASTED in -- previously a log pasted before the font forcing
  existed (or a failed cell-font read) was measured with the wrong font,
  making the highlight longer OR shorter than the real text.
  (3) The per-column width read uses `$ws.Columns.Item($c)` (canonical COM
  form used everywhere else in this codebase) instead of `$ws.Columns($c)`.
  Also fixed a latent case-collision in the new override code: PowerShell
  variables are case-insensitive, so the measurement locals are named
  `$measureFont`/`$measureSize` (NOT `$fontName`/`$fontSize`, which would
  silently overwrite the `$FontName`/`$FontSize` parameters).
- GDI+/COM paths (font-size assignment, typographic measurement on the
  JP-locale host, the column-width read) are static-checked only -- no
  Windows/Excel in this dev environment; parse checks + the pure unit tests
  (`Tests\Run-Tests.ps1`) run clean under PowerShell 7 on the build box
  (2 pre-existing `Test-EvidencePlan` failures are Linux path-separator
  artifacts only). Confirm the size-11 paste, the tightened highlight, the
  InitConfig repair flow, and the DfSnap unzip-compare on an office PC.

## 2026-07-01 - Mark image-recognition placement + GFIX highlight auto-width + forced log font (v2.9.23)

### Added
- `Mark.Boxes` entries can now add a `Template` key (PNG filename, resolved
  against `Mark.TemplateDir` then `mark_templates/`). When set, `Mark.ps1`
  tries `Locate-ByImage.ps1` (existing LockBits template matcher) against the
  original snap PNG for that folder/correl before drawing the red rectangle,
  scales the pixel hit to the inserted picture's on-sheet point size, and
  falls back to the existing fixed `OffsetX/OffsetY/Width/Height` box when
  there is no Template, the file is missing, or nothing matches -- this never
  blocks Mark. Per-box `Tolerance`/`PadX`/`PadY` overrides; console lines are
  tagged `[MARK-IMG]` vs `[MARK]` so a run shows which path was used. New
  `Mark.TemplateDir` / `Mark.ImageMatch.Tolerance` config; new (empty)
  `mark_templates/` folder with a `README.txt` explaining how to capture and
  wire up a reference crop per mark target.
- The GFIX-log yellow highlight (`-Mode Gfix` in `Mark.ps1`, and the
  standalone `MarkGfixLog.ps1`) now sizes itself to the Command: row's
  ACTUAL pasted text width by default, instead of always filling the fixed
  `HighlightColStart..HighlightColEnd` range -- a long Command: path no
  longer risks running past a short fixed range, and a short one no longer
  leaves an oversized highlight band. New `ExcelHelpers.ps1` helpers:
  `Get-TextPixelWidth` (GDI+ `MeasureString`), `Get-AutoHighlightColEnd`
  (walks the sheet's real column widths to find where the measured width
  lands, capped at the existing `HighlightColEnd` so this only ever tightens
  the old behavior, then pads by `GfixLog.HighlightPadCols`), and a pure
  `Get-ColumnsForWidth` (the column-accumulation math, unit-tested in the new
  `Tests\Test-ExcelHelpers.ps1`). New `GfixLog.AutoHighlightWidth` config
  (default `$true`; `$false` restores the old fixed-width behavior).
- `ReplaceGfix` now forces a fixed font on every pasted GFIX receive-log
  line. `Write-LogLines` (`ExcelHelpers.ps1`) gained a `FontName` parameter,
  threaded through `EvidenceExecutor.ps1`'s `Invoke-EvidencePlan` and a new
  `ReplaceEvidence.ps1 -GfixLogFontName` parameter defaulting to `'MS
  Gothic'` (the ASCII-typeable name Windows/Excel resolve to the Japanese
  fixed-width font "MS ゴシック" -- kept ASCII per this repo's source-encoding
  rule). New `Replace.GfixLogFontName` config field (blank leaves the
  workbook's default font untouched).
- `VerifyTool.ps1` threads all three new settings from
  `VerifyConfig.psd1`/`verify_config.json` into the `Mark`/`MarkGfixLog`/
  `Replace` dispatch blocks. `ConfigOverlay.ps1`'s `excel` editor group now
  includes `GfixLog`; its README text and `verify_config.example.json`
  document the new fields.
- Pure logic (`Get-ColumnsForWidth`) is unit-tested. The COM/GDI+ paths
  (image-match pixel->point scaling, live column-width reads, font
  assignment, the 96-DPI pixel<->point assumption in `MeasureString`) are
  static-checked only (no Windows/Excel in this dev environment) -- confirm
  image-match placement (needs real template PNGs captured first per
  `mark_templates/README.txt`), the auto-width highlight, and the forced log
  font on an office PC.

## 2026-07-01 - InitConfig editor: grouped field walker (v2.9.22)

### Added
- `-Phase InitConfig -Interactive` gained a `w` editor command: pick a group
  (same number/key lookup as the other commands) and it walks every editable
  field in that group one at a time -- current value shown, Enter=keep,
  a value=set it, `-del`=delete it, `q`=stop walking -- so the operator never
  has to type a dotted JSON path (e.g. `Mark.Boxes.GIFT_HM.0.OffsetX`) from
  memory. `v`/`e`/`d` are unchanged for operators who already know the exact
  path they want.
- New `VerifyTool.ps1` helpers: `Expand-ConfigWalkPath` (recurses a group's
  top-level paths to leaf fields -- hashtables always recurse per key; an
  array recurses by index only when every element is a hashtable, e.g.
  `Mark.Boxes` entries / `PhaseOrder` rows, otherwise the whole array is one
  atomic edit leaf), `Get-ConfigWalkLeaves` (expands a group's `Paths`,
  including `all`'s `*`), and `Invoke-ConfigFieldWalk` (the per-field prompt
  loop; edits apply in memory and still require `s` + typed `YES` to save).
  Walking a group with more than 30 fields (e.g. `phase`) asks for
  confirmation first.
- Updated the editor's intro text, `InitConfig` phase notes,
  `ConfigOverlay.ps1`'s `_README` snapshot text + `Get-ConfigOverlayReadmeText`,
  `README.md`, and `verify_config.example.json` to document `w` alongside
  `v`/`e`/`d`.
- Static-checked only (no PowerShell in this dev environment) -- confirm the
  walk prompts and the >30-field confirmation on an office PC.

## 2026-07-01 - DeliverFiles rework + config error messages + GfixLogDownload naming (v2.9.20)

### Changed
- `DeliverFiles.ps1` no longer has a "move" mode: it only ever copies, and
  source DATA\GIFT/GFIX files are never deleted. `-MoveData` (and the
  `DeliverFiles.MoveData` config key) is removed, replaced by `-SkipExcel` /
  `-SkipData` (default: copy both the evidence Excel and the DATA files) and
  a new `-Backup` switch that copies any J4 file about to be
  overwritten/removed into `J4EvidenceDir\_bak\<name>.<timestamp>.bak` first.

### Fixed
- DeliverFiles now falls back to the bare `Excel_NAME` when the local
  evidence workbook predates the configured `Workbook.ExcelPrefix`, and
  always names the J4 copy with the resolved prefix regardless of the
  source's on-disk name.
- DeliverFiles detects a same-stem full-width-ASCII duplicate already sitting
  in J4EvidenceDir (e.g. a workbook name typed with `０` instead of `0`) and,
  after asking the operator to confirm, removes it so only the half-width
  (work-folder) copy remains -- `-Backup` saves the removed file first.
- `VerifyTool.ps1`'s DeliverFiles dispatch now fails with an explicit
  "set DeliverFiles.J4EvidenceDir (or Mail.EvidenceFolder) in
  verify_config.json -- run -Phase InitConfig" message instead of only the
  child script's bare `-J4EvidenceDir is required` error; DeliverMail's
  missing-reviewer error and phase notes got the same "where to configure
  this" treatment, including a full breakdown of every `{n}` placeholder in
  `Mail.SubjectTemplate` / `Mail.BodyLines`.
- `GfixLogDownload.ps1` downloaded logs as
  `<JobNo>_<timestamp>_<originalName>.log`, but GoAnywhere itself names the
  file after the job number, so the first and last filename fields were
  always identical. The job number is now replaced with the mapping
  `JOB_NAME`(s) that needed it (joined with `+` for the duplicate-IF_NO
  case), falling back to the job number only if no JOB_NAME is known.
- Static-checked only (no Windows/Excel/Edge in this dev environment) --
  confirm the full-width J4 prompt, the prefix fallback, and the new
  GfixLogDownload log filenames on an office PC.

## 2026-06-30 - Align same-name workbook open fix + sheet-order preserve (v2.9.17)

### Fixed
- **Align reported every sheet "missing in J4" with an empty "J4 sheets present:"
  list** (the diagnostic added in v2.9.16 made the cause visible). Real root
  cause: Excel cannot have two workbooks with the **same leaf filename** open in
  one instance, and the J4 baseline shares the *identical* filename with the work
  evidence by design (`J4...(_<Excel_NAME>).xlsx` in both the evidence dir and the
  J4 baseline dir). `Open-Workbook` opens the work file first; the second
  `Workbooks.Open` for the same-named J4 file, with `DisplayAlerts = $false`,
  has Excel **suppress** the "can't open two workbooks with the same name" error
  and return `$null` (no throw). `$j4Wb` was therefore `$null`; Align has no
  `StrictMode`, so every `Get-AlignSheetMatch $j4Wb ...` iterated `$null.Worksheets`
  (zero iterations, no error) -> all sheets "missing in J4", empty present-list,
  no `[FAIL]`. The one workbook that DID sync (`JJODWDB2`) only worked because its
  J4 file carried a full-width `W` (`..._JJODＷDB2.xlsx`), so its leaf name
  *differed* from the work file -- the only pair Excel could open at once. This
  affected every same-named pair, i.e. the normal case. `Align.ps1` now opens the
  J4 baseline through a new `Open-J4Safely`: when the J4 leaf name collides with
  the work leaf name (or it is literally the same path), it copies the J4 file to
  a uniquely-named temp file (`%TEMP%\verify_j4_<guid>.xlsx`) and opens that copy,
  so both workbooks can be open simultaneously; the temp file is removed in the
  `finally`. A `$null`-workbook guard now `throw`s (-> `[FAIL]`) instead of
  silently misreporting.
- **Synced sheets landed in the wrong position** ("the order is chaos"):
  `Sync-Sheet` deleted the work sheet first, then re-inserted the J4 copy by
  index -- but the delete shifted every later sheet's index, so the copy landed
  in the wrong slot. It now copies the J4 sheet to immediately **before** the work
  sheet and then deletes the work sheet, keeping the synced sheet at its original
  position.
- COM/Excel path -- static-checked only (no PowerShell/Excel in the cloud build
  env); confirm on an office PC + Excel 2019.

## 2026-06-30 - Align sheet-name miss diagnostics + tolerant match (v2.9.16)

### Fixed
- **Align still reported sheets "missing in J4" for some workbooks** even after
  v2.9.15. `[WARN] sheet missing in J4` fires only when the J4 workbook has no
  sheet whose name is byte-for-byte identical to the canonical label
  (`Get-SheetByName` uses an exact `-eq`). Two distinct causes were
  indistinguishable because the code never showed what the J4 file actually
  contained: (a) the opened J4 file is a blank/stale template (the exact-named
  file on disk was picked over a prepared but differently-named one -- note the
  one workbook that DID sync, `JJODWDB2`, was resolved through the full-width
  filename fallback), or (b) the sheet name differs only by stray whitespace or
  full-width vs half-width ASCII (e.g. full-width `GIFT`/`GFIX`).
  `Align.ps1` now matches sheet names with a new `Get-AlignSheetMatch`: exact
  match first, then a normalized compare (trim + `Convert-FullWidthAsciiToHalfWidth`
  from `WorkbookResolver.ps1`), so width/whitespace mismatches resolve. When a
  sheet is still missing it now prints the J4 file leaf and the full list of
  worksheet names present in that J4 file, so the operator can see immediately
  whether it is the wrong file (cause a) or a naming variant (cause b).
  COM/Excel path -- static-checked only; confirm on an office PC + Excel.

## 2026-06-30 - Align Host->Open default + J4 no-content guard + picture-aware diff (v2.9.15)

### Fixed
- **Align always failed (every sheet "missing in J4")**. Root cause: with
  `Align.HostSystemTypes` unset, `Get-MigrationType` returns `Unknown`, and the
  `Unknown` scope was the three *receive* sheets -- but J4 baselines never carry
  recv sheets (operator evidence), so every sheet was reported
  `[WARN] sheet missing in J4` and nothing synced. Align now defaults an
  unclassifiable migration to `Align.DefaultMigrationType` (default `HostToOpen`):
  it deletes the work `Soushin data` / `GIFT send result` / `GFIX send result`
  sheets and copies J4's, in order. Set `HostSystemTypes` for true per-row
  classification; the warning now prints the actual FROM_sys/TO_sys literals.
- **Picture sheets compared as "same" and were skipped.** `Compare-SheetGrid`
  only diffs cell values, so the image-based send-data sheet (few/no cell values)
  read identical even when the work copy had no screenshot. New picture-aware
  `Compare-AlignSheet` (in `AlignCompare.ps1`) also compares pasted-picture count
  (msoPicture / msoLinkedPicture / msoGroup) so the send-data sheet syncs, and an
  already-aligned sheet (equal grid + equal picture count) is correctly `[same]`
  and skipped.

### Added
- **J4 "no contents" guard.** Before replacing, Align checks the J4 sheet: the
  send-data sheet must hold >= 1 picture; the GIFT/GFIX send-result sheets must
  hold more than `Align.MinSendResultRows` (default 3) rows of text. A J4 sheet
  that is still a blank template is reported `[NO CONTENTS] ... replace skipped`
  and never overwrites the work evidence. New pure helpers `Get-AlignSheetKind`
  and `Test-J4SheetPrepared` (unit-tested in `Tests\Test-AlignCompare.ps1`);
  `Align.ps1` reads `PictureCount` / `TextRowCount` via the new COM
  `Get-SheetMetrics`. New config keys `Align.DefaultMigrationType` /
  `Align.MinSendResultRows`, threaded from `VerifyTool.ps1`. Pure logic +
  tests run via `Tests\Run-Tests.ps1`; the COM paths are static-checked only and
  need an office-PC + Excel run to confirm.

---

## 2026-06-30 - DfSnap df.exe path: configurable default + first-run prompt (v2.9.14)

### Added
- **`Df.DefaultExePath`** (`VerifyConfig.psd1`, default `C:\tools\DF\DF.exe`):
  the df.exe path the first-run prompt pre-fills (press Enter to accept). Also
  added to `verify_config.example.json`.
- **DfExePath is now remembered between runs.** VerifyTool persists the resolved
  df.exe path in `verify_session.json` (`DfExePath`) and loads it on startup, so
  the prompt fires only on the first DfSnap run and is silent afterward.

### Changed
- **DfSnap df.exe path resolution** is now CLI `-DfExePath` > `verify_session.json`
  > `Df.ExePath` > prompt(`Df.DefaultExePath`). `Df.ExePath` stays empty by
  default (= ask on first run); set it to a real path to lock it and never be
  prompted. The first-run prompt + persistence live in VerifyTool's DfSnap
  dispatch; `DfSnap.ps1` gained a `-DefaultExePath` param and pre-fills its own
  standalone prompt with it. (`VerifyTool.ps1` DfSnap dispatch + session load/save,
  `DfSnap.ps1` prompt, `VerifyConfig.psd1`/`verify_config.example.json` Df block.)
- COM/Excel parts are static-checked only (no PowerShell/Excel in the cloud env);
  confirm the prompt + session persistence on an office PC.

---

## 2026-06-29 - Snap TimeCheck menu toggle + -Add owner filter (v2.9.13)

### Added
- **`tc` menu toggle for the run-time window check** on the HM / MQ / Jenkins
  snap phases. Previously `SnapVerify.TimeCheck` could only be set in config; now
  the interactive options menu shows `TimeCheck : ON/off` and accepts `tc` to
  flip it per run. It seeds from `SnapVerify.TimeCheck` (still usually off) and
  threads `$State.TimeCheck` into the three snap dispatch blocks. (`VerifyTool.ps1`:
  `Get-PhaseOptionKeys`, `Show-PhaseNotes`, `Ask-RunOptions`, the option loop, the
  `$State` seed, and the GiftHmSnap/GfixHmSnap/GiftMqSnap/Jenkins dispatch.)
- **`Generate-HostOpenMapping -Add` now composes with the owner filter.** Explicit
  `JOB_NAME` / `Correl_ID_M` / `Excel_NAME` selectors are looked up in the WBS
  (col A) and dropped when their owner cell (col P) belongs to another operator.
  A JOB_NAME absent from the WBS is kept (a temp / not-yet-listed job the WBS
  can't judge) and reported in the warnings. The WBS-range `-Add` path already
  owner-filtered (Step C) and is unchanged.
- **New pure lib `OwnerFilter.ps1`** (`Test-OwnerMatch` + `Select-JobsByOwner`),
  unit-tested in `Tests\Test-OwnerFilter.ps1`. `Test-OwnerMatch` moved out of
  `Generate-HostOpenMapping.ps1` so both the WBS scan and the new `-Add` path
  share one implementation. The WBS scan glue (`Build-WbsJobOwnerMap`) is COM and
  static-checked only.

---

## 2026-06-25 - SnapVerify field fixes (time window, focus, NoGfix poll)

### Changed
- **Time-window check is now OFF by default** across HM / MQ / Jenkins snap phases.
  New `SnapVerify.TimeCheck` (default `$false`): detection still flags missing
  data / abends / missing files, but no run-time prompt or +-tolerance compare
  unless `TimeCheck = $true`. The window was mostly nice-to-have and the prompt
  was slowing every run.
- **NoGfix poll no longer waits out the full timeout.** `Wait-JenkinsPageReady`
  takes `-RequireTerm`; NoGfix passes `$false` so a loaded file-list page is
  "ready" as soon as it classifies as a Jenkins result (the correl is expected
  to be absent, so waiting for it always burned the whole `PollTimeoutSec` and
  re-read the clipboard ~20x per row).

### Fixed
- **Run-time input parsing.** `Resolve-SnapRunTime` now accepts time-only input
  `HH:mm:ss` / `HH:mm` (1- or 2-digit hour, anchored to today) in addition to the
  full `yyyy/MM/dd HH:mm[:ss]` forms, validates the input, and no longer lets a
  blank/garbage tolerance zero the default. New unit tests in `Test-SnapVerify.ps1`.
- **Edge focus after an operator prompt.** After the HM `o/n/s` ask (and the
  HM/MQ page-kind sentinel retry), the shell is foreground; the phase now
  `Switch-ToEdge` before continuing so subsequent keystrokes hit the Edge page
  instead of the CLI.
- **Stale NoGfix note sidecar.** A NoGfix row that now reads OK deletes any
  leftover `<correl>.note.json`, so a past-data annotation is not re-stamped once
  the file is gone.
- **MarkGift NoGfix note** uses the `過去分データー` label from `ProjectLabels.ps1`
  (was inlined `[char]`), and the `verifyNote` branch is guarded to `-Mode Gift`.

### Notes
- COM/SendKeys/Excel portions remain office-PC-validated only (no PowerShell/Excel
  in this container). Pure logic is covered by `Tests\Run-Tests.ps1`.

## 2026-06-22 - SnapVerify M6: NoGfix past-data annotation

### Added
- **NoGfix detection is wired into JenkinsSnap.** `GiftJenkinsNoFile` now uses the Jenkins page text with `Test-JenkinsFile -ExpectExists:$false`; unexpected files set `GIFT_noGfixfile_snap = 2` and can emit `<correl>.note.json` when localisation is enabled.
- **NoGfix note sidecars flow through Replace/Mark.** `ReplaceEvidence` stamps NoGfix pictures with `verifyNote` AltText from the note sidecar, and `MarkGift` converts screenshot pixels to Excel points, draws the red rectangle, and writes the past-data note to the configured column.

### Notes
- The COM/SendKeys/Excel portions still require office-PC validation; this container does not provide PowerShell/Excel.

# Changelog

Tracks iterations across Misaki's browser (work) ↔ IDE (home) workflow.
Bump the date heading whenever a new bundle is delivered.


## 2026-06-22 - JenkinsSnap: stop page-body click navigating into a queued job (v2.9.10)

### Fixed
- **Consecutive Jenkins screenshots opened a job page
  (`.../job/sc_str1_50_21_stop_appserver/`) and left the second file in a
  `TO_code` group unscreenshotted.** The per-row flow called `Click-PageBody` (a
  fixed `Left+150, Top+150` left-click) to focus the page before `Ctrl+F` and
  before the page-text read. On a Jenkins folder page `(150,150)` lands in the
  LEFT sidebar; when a build is queued the "Build Queue" (`実行予定のビルド`) widget
  shows a job hyperlink right there, so the click navigated Edge into that job.
  Every later capture in the group then shot the wrong page and the correl `Ctrl+F`
  found nothing. The queue widget only renders while something is queued, which is
  why this surfaced intermittently ("it didn't used to happen"). The `(150,150)`
  `Click-PageBody` was actually doing double duty -- focusing the page AND
  collapsing the previous row's `Ctrl+A` select-all so it was not captured in the
  next screenshot -- so it is replaced, not removed, with a new
  `Click-JenkinsPageCenter` that clicks the window centre. On these Jenkins pages
  the centre carries no hyperlink (confirmed by the operator), so the click is
  safe; it still clears the selection and focuses the page. (`Esc` does **not**
  clear an Edge text selection -- only a click does -- so an Esc-only fix would
  leave the select-all highlight in the following capture.) Used at both sites:
  before `Ctrl+F` in the per-row loop (clears the prior selection before the
  screenshot) and in `Get-JenkinsPageTextOnce` (document focus for the
  `Ctrl+A`/`Ctrl+C` read). Same approach as `MqSnap`'s `Click-MqPageCenter`;
  `MqSnap`/`HmSnap` keep their own clicks (MQ/HM pages are text, not hyperlink
  lists, so they have no navigation hazard).
- **Mojibake comment decorations removed repo-wide.** Box-drawing `─` (U+2500)
  and em-dash `—` (U+2014) characters used as comment rules render as garbage
  (e.g. `笏笏`) when Windows PowerShell 5.1 reads a no-BOM `.ps1` on the CP932
  JP-locale host. Replaced with ASCII across all 12 affected scripts:
  `JenkinsSnap.ps1` (645x), `MarkGfixLog.ps1` (267x), `Validate.ps1` (267x),
  `ExcelHelpers.ps1` (270x), `Mark.ps1` (182x), `ExcelSnap.ps1` (52x),
  `Generate-HostOpenMapping.ps1` (32x), `ReviewEvidence.ps1` (31x), `Common.ps1`
  (24x), `GfixLogDownload.ps1` / `ReplaceEvidence.ps1` (4x each) and
  `JenkinsDownload.ps1` (1x em-dash). Only the two decoration codepoints were
  changed (comment-only; BOM state and line endings preserved). Note: ~13 older
  scripts still carry *raw Japanese* comments (e.g. `# 正常終了`) -- a separate,
  larger `[char]` migration, not this box-rule garbage.


## 2026-06-19 - SnapVerify: ASCII-clean library + M5 pixel localisation (v2.9.9)

### Fixed
- **`SnapVerify.ps1` failed at runtime on the JP-locale host with
  `The variable '$script:SV_Abend' cannot be retrieved because it has not been
  set.`** The file still carried raw Japanese in ~18 comments (e.g. `# 正常終了`,
  `# 異常終了`, `# バッチ処理状況一覧 ...`). Windows PowerShell 5.1 reads a no-BOM
  `.ps1` with the system ANSI codepage (CP932), so the Shift-JIS misread of those
  multibyte comment bytes shifts tokenisation (the operator's stack even reported
  line 75 where the clean file has line 79 -- ~4 lines collapsed), which drops the
  top-of-file `$script:SV_Normal` / `$script:SV_Abend` constant assignments. Under
  `Set-StrictMode` (JenkinsSnap sets `Latest`; an interactive/profile strict mode
  hits the HM path too) reading the unset variable throws instead of returning
  `$null`. Replaced every non-ASCII character in `SnapVerify.ps1` (and the
  now-dot-sourced `Find-ActiveHighlightRow.ps1`) with ASCII per the project's
  ASCII-source rule -- the runtime Japanese values are still built from `[char]`
  code points, so behaviour is identical; the file now tokenises the same on every
  codepage. Same class of bug fixed for `Test-SnapVerify.ps1` in v2.9.8.

### Added
- **SnapVerify M5 -- object-data pixel localisation (F5).** New pure, unit-tested
  geometry/builder functions in `SnapVerify.ps1` produce a `<correl>.loc.json`
  sidecar (screenshot pixel rect) for the exact data row a verdict is about, so a
  later Mark pass can red-box it:
  - `Get-MatchedRowIndex` -- the 1-based **screen** row (parse order) of the row a
    verdict selects (newest-wins inside the time window, else newest overall),
    mirroring `Test-HmAbend` / `Test-MqRecord` so the box lands on the judged row.
  - `Get-RowPixelRect` -- HM/MQ fixed geometry `Row1Top + (n-1)*RowHeight` (same
    model as `Find-Abend.ps1`), in the cropped-PNG coordinate space.
  - `Get-JenkinsHighlightRect` -- turns a `Find-ActiveHighlightRow` orange-band
    `@{Top;Bottom}` into a rect.
  - `New-SnapLocRect` / `Save-SnapLocSidecar` -- build + persist the sidecar
    (`{ correl, source, rowIndex, x, y, w, h, imageWidth, imageHeight, created }`;
    `imageWidth` lets Mark scale pixel->point via `Shape.Width / imageWidth`).
  Tests added to `Tests\Test-SnapVerify.ps1` (HM/MQ row selection, geometry +
  crop offset + clamping + throws, highlight-band rect, sidecar JSON round-trip).
- **Localisation wiring (default OFF).** New non-pure glue `SnapLocalize.ps1`
  (`Write-SnapLocalize`) combines the pure geometry with System.Drawing image
  sizing + the Jenkins highlight scan; it swallows every error (returns `$null`)
  so it can never block snapping. `HmSnap.ps1` / `MqSnap.ps1` / `JenkinsSnap.ps1`
  dot-source it and write the sidecar after each verdict when enabled; VerifyTool
  threads `Config.SnapVerify.Localize` through as `-Localize`. New
  `SnapVerify.Localize` config block (`Enabled=$false` by default; HM/MQ geometry
  fields are 0 until calibrated with `Calibrate-HmGeometry.ps1`, so the leg is
  inert until an operator opts in -- Jenkins needs no geometry). M6 (NoGfix
  annotation: consume the sidecar via AltText -> Mark + AZ note) still remains.

### Notes
- Pure logic + tests run on Windows via `Tests\Run-Tests.ps1`. The COM/SendKeys/
  GDI+ wiring (`SnapLocalize.ps1` + the three snap scripts) is static-analysis
  only in the cloud build env and needs an office-PC + Excel run to confirm, and
  geometry calibration before the HM/MQ leg emits sidecars.


## 2026-06-19 - SnapVerify M4: HM abend detection + HmSnap migration (v2.9.8)

### Fixed
- **`Tests\Test-SnapVerify.ps1` failed to parse on the JP-locale host.** Three
  `Assert-Equal` messages embedded raw Japanese (`正常終了` / `異常終了`) *inside
  single-quoted strings*, and several comments carried raw CJK. Windows PowerShell
  5.1 reads a no-BOM `.ps1` with the system ANSI codepage (CP932), so a Shift-JIS
  lead byte swallowed the string's closing quote -- the string ran away and the
  parser only surfaced the failure much later as a bogus "missing terminator" at
  the `Set-EmptyRunTimeCells` block (hence the misleading line numbers). Replaced
  every non-ASCII character with ASCII per the project's ASCII-source rule. The
  assertions still compare against the `[char]`-built `$normal` / `$abend` values,
  so the test logic is unchanged.

### Added
- **SnapVerify M4 -- HM instant NG detection (F1).** `HmSnap.ps1` rewritten from
  the legacy bare `Import-Csv`/`Export-Csv` version to the modern stack:
  MappingStore (atomic writes), ProgressLog events, and the pure `SnapVerify.ps1`
  detection library -- while keeping HM's per-`TO_code` appl grouping (one HM page
  opened per appl). After the search it polls the page text (A2), classifies the
  page (`Get-SnapPageKind -Phase Hm`, sentinel A3), archives the Ctrl+A text as
  `snap\<Stage>_HM\<correl>.txt` (A1), screenshots, then `ConvertFrom-HmPageText`
  + `Test-HmAbend` decide the verdict (plan 2.3):
  - **ok** -> `<Stage>_HM_snap` = 1. The newest run inside the `Expected_Time` ±
    tolerance window ended normally; earlier in-window abends (a retried run)
    become "retried, last run ok" warnings.
  - **ng** -> = 2. The newest in-window run is an abend. `2` stays pending and is
    re-offered next run; an end-of-run NG summary lists them.
  - **ask** -> the operator decides `o`=OK(1) / `n`=NG(2) / `s`=skip(pending) /
    `q`=quit. Triggered when the correl has 0 rows, no rows inside the window, or
    an abend in no-time-check mode (plan 4.F1 steps 3-4).
  Out-of-window historic abends only warn (never auto-NG). A one-time batch
  run-time prompt (`Resolve-SnapRunTime`) fills empty `Expected_Time` cells on the
  pending rows (plan 2.2). Off-page kinds (OuterFrame/Empty/Unknown) stop and ask
  `r=retry / s=skip / q=quit`. Pending uses a local `Test-HmSnapDone` (done ==
  exactly `'1'`) so NG=`'2'` rows are not hidden. `SnapVerify.Enabled=$false`
  reverts HmSnap to pure screenshot (legacy behavior).
- **VerifyTool dispatch** for `GiftHmSnap` / `GfixHmSnap` now passes the
  `SnapVerify` (Enabled / ToleranceMinutes / SaveText / PollTimeoutSec /
  PollIntervalMs) and `ExpectedTime` (TimeColumn / TimeFormat) config, mirroring
  the `GiftMqSnap` block.

### Notes
- The v2.9.7 focus-safe pattern is preserved: per-row refocus is
  `Reset-FocusToBody` only; `Switch-ToEdge` runs once per appl (after the
  page-ready Read-Host) and inside the interactive branch (after
  `Bring-ShellToFront`) -- never blindly between rows.
- F1's pure functions (`ConvertFrom-HmPageText`, `Test-HmAbend`,
  `Get-SnapPageKind`) and their unit tests shipped in M1; this change is the
  COM/SendKeys wiring only. M5 (pixel localisation) and M6 (NoGfix annotation)
  remain. Authored in a Linux env without PowerShell/Excel -- run
  `Tests\Run-Tests.ps1` and smoke-test GiftHmSnap/GfixHmSnap on a copy before
  production use.


## 2026-06-18 - MqSnap focus regression fix (v2.9.7)

### Fixed
- **`MqSnap.ps1` no longer clicks the console/ISE window instead of the MQ page.**
  The v3 rewrite (v2.9.4) called `Switch-ToEdge` + `Click-PageBody` at the top of
  every per-row attempt. `Switch-ToEdge` does an `Alt+Tab`, which toggles relative
  to the *current* foreground window. After the previous row's screenshot Edge is
  already foreground, so the `Alt+Tab` flipped to the previously-used window (the
  PowerShell ISE / console), and `Click-PageBody` (which clicks
  `GetForegroundWindow()`) then clicked that window's border instead of the MQ
  page. Restored the known-good pattern used by the legacy MqSnap and the
  still-current `HmSnap.ps1`:
  - `Switch-ToEdge` runs **once before the loop** and **only inside the
    interactive branch** (right after `Bring-ShellToFront`, where the console is
    foreground so `Alt+Tab` correctly lands on Edge).
  - Per-row refocus is `Reset-FocusToBody` only (`Activate-EdgeWindow` ->
    AppActivate **by title** + `Click-PageBody`) -- no blind `Alt+Tab`, so focus
    never flips away from Edge between rows.
  Detection / screenshot behavior is unchanged.


## 2026-06-18 - SendVsGift OCR-dropout tolerance + clean-read preference (v2.9.6)

### Changed
- **`Compare-SendRecordCheck` gains an OCR-dropout tier** (`SendMetadata.ps1`).
  The JP recognizer drops runs of characters from long ASCII record strings
  (field-observed: ~12 digits lost off the first record), which symmetric
  edit-distance scored as a hard `mismatch`. After the existing exact /
  prefix-similarity / compact checks fail, a new tier asks whether the shorter
  side is materially shorter (length ratio `<= 0.85`) AND almost entirely an
  in-order subsequence of the other (`LCS / shorter >= 0.9`): if so the chars
  were dropped, not changed, so it scores `fuzzy` instead of `mismatch`. A
  survivor too short to judge (`< 6` chars) scores `unknown`, never a false
  `mismatch`. Genuine comparable-length conflicts still score `mismatch`.
  Thresholds are function params (defaults `0.85 / 6 / 0.9`).
- **`Find-SendRecordByRowNumber` prefers the fullest read** of a row. Each
  image is OCR'd with both `ja` and `en-US` and the lines are merged, so one
  row label can carry a garbled/short `ja` record and a clean `en-US` one. It
  now returns the LONGEST record after the label (the most complete read)
  instead of the first, so a clean en-US read is no longer shadowed by a
  dropped ja read.
- **Verdict rule made explicit: a matching row count is authoritative.** When
  the max row label matches the gift's `MaxRowNumber` the verdict stays `ok`
  even if a record disagrees -- record text is too OCR-noisy to auto-flag NG.
  The disagreement is still surfaced in the per-field `Checks` for the
  operator. The `Test-SendMetadata.ps1` "first record disagrees" case now
  expects `ok` (was `ng`) to match this rule and asserts the check still
  reports `mismatch`.

### Added
- **`Get-SendLcsLength`** pure helper (longest-common-subsequence length) in
  `SendMetadata.ps1`, backing the OCR-dropout tier. Unit-tested.
- New `Tests/Test-SendMetadata.ps1` cases: LCS length; clean-read-wins record
  selection; dropout -> fuzzy; comparable conflict -> mismatch; heavy dropout
  -> unknown.

### Note
- Pure-function changes only; validated by static analysis (no PowerShell /
  Excel in the cloud build env). Run `Tests\Run-Tests.ps1` on Windows to
  confirm green. The OCR-dropout thresholds can be lifted into the `SendVsGift`
  config block in a follow-up if on-site tuning is wanted.


## 2026-06-17 - SnapVerify M3: JenkinsSnap instant NG detection (v2.9.5)

### Added
- **`JenkinsSnap.ps1` is wired to SnapVerify F3** (plan `docs/SnapVerify-Plan.md` M3),
  for the `GiftRecv` / `GfixRecv` modes. After the Ctrl+F search and screenshot it
  now polls the page text (A2), classifies the page with `Get-SnapPageKind`
  (sentinel A3), archives the Ctrl+A text as `snap\<folder>\<correl>.txt` (A1),
  then runs `ConvertFrom-JenkinsListText` + `Test-JenkinsFile` to decide:
  - `<field>_snap = 1` when the file is in the list and within the
    `Expected_Time` +- tolerance window (or no time check).
  - `<field>_snap = 2` (NG) when the file is missing from the list or its
    timestamp is outside the window. NG stays **pending** (re-offered next run)
    and is listed in an end-of-run NG summary.
  The same polled page text feeds the existing receive-file download, so the
  page is read once per row.
- **Batch run-time prompt** (`Resolve-SnapRunTime`) and **page-kind sentinel**
  (`r=retry / s=skip / q=quit`, max 3 retries) mirror the M2 MqSnap wiring.

### Changed
- **`JenkinsSnap.ps1` migrated off `Get-PendingRows`** to a local "done == exactly
  '1'" rule (`Test-JenkinsSnapDone`) so NG='2' rows stay pending and are not
  hidden. `Ensure-MappingColumns` now also defaults the `Expected_Time` column.
  `VerifyTool.ps1` threads the `SnapVerify` + `ExpectedTime` config into the
  GiftJenkins / GfixJenkins / GiftJenkinsNoFile dispatch.
- **NoGfix mode keeps the pure-screenshot path** (`<field>_snap = 1`) even when
  SnapVerify is enabled; its F4 detection lands in M6. `SnapVerify.Enabled=$false`
  reverts all Jenkins modes to pure screenshot.
- The pure F3 library functions (`ConvertFrom-JenkinsListText`, `Test-JenkinsFile`)
  and their unit tests already shipped in M1; M3 is wiring only, no library change.


## 2026-06-17 - SnapVerify M2: MqSnap instant NG detection + MappingStore migration (v2.9.4)

### Added
- **`MqSnap.ps1` is wired to SnapVerify F2** (plan `docs/SnapVerify-Plan.md` M2).
  After the inquiry search it now polls the page text (A2), classifies the page
  with `Get-SnapPageKind` (sentinel A3), archives the Ctrl+A text as
  `snap\GIFT_MQ\<correl>.txt` (A1), screenshots as before, then runs
  `ConvertFrom-MqPageText` + `Test-MqRecord` to decide the verdict:
  - `GIFT_MQ_snap = 1` when the record is found, in the time window, and
    Rtncd/Rsncd are zero.
  - `GIFT_MQ_snap = 2` (NG) on "No Data!", no matching Correl_ID, RecvDate outside
    the window, or non-zero Rtncd/Rsncd. NG stays **pending** (re-offered next run)
    and is listed in an end-of-run NG summary.
- **Batch run-time prompt** (`Resolve-SnapRunTime`): one question at start
  (`[Enter]`=now / `yyyy/MM/dd HH:mm:ss` / `n`=no time, plus tolerance). Empty
  `Expected_Time` cells on the pending rows are filled and persisted; existing
  values are kept (plan 2.2).
- **Page-kind sentinel**: an off-page text (OuterFrame / Empty / Unknown) stops
  and asks the operator `r=retry / s=skip / q=quit` (max 3 retries), logging a
  `warn` event with the page kind + a 200-char preview.
- **Two pure helpers in `SnapVerify.ps1`**, unit-tested in `Tests/Test-SnapVerify.ps1`:
  - `ConvertTo-ExpectedDateTime` — per-row `Expected_Time` cell -> `[datetime]`
    or `$null` (empty/unparseable = no time window; never throws).
  - `Set-EmptyRunTimeCells` — batch-fill empty time cells, keep existing values,
    return the count filled.

### Changed
- **`MqSnap.ps1` migrated off bare `Import-Csv`/`Export-Csv`** to MappingStore
  (`Import-Mapping` / `Ensure-MappingColumns` / `Export-MappingAtomic`, atomic
  writes that never clobber non-target rows) and ProgressLog (`status\progress.jsonl`
  events). Source is now ASCII-only per the encoding policy. `VerifyTool.ps1`
  threads the `SnapVerify` + `ExpectedTime` config into the GiftMqSnap dispatch.
- Pending filter uses a local "done == exactly '1'" rule (`Test-MqSnapDone`), not
  `Get-PendingRows`, so NG='2' rows are not hidden. `SnapVerify.Enabled=$false`
  reverts MqSnap to pure screenshot (legacy behavior).

### Docs / cleanup
- Removed the stale `TODO-2026-05-29.md` (its actionable items -- JenkinsSnap
  phantom-functions, JIGPMB1S log move, DfSnap df.exe path, GoAnywhere 100-rows --
  are resolved or already captured in CLAUDE.md TODOs) and the leftover
  `Align.ps1.bak.20260601_153221` backup. Refreshed CLAUDE.md "Current state"
  (was still on v2.8.1) and the SnapVerify milestone status.

### Not yet wired
M3 (JenkinsSnap NG=2) / M4 (HmSnap) / M5 (pixel localisation) / M6 (NoGfix) pending.
M3/M4 should copy MqSnap's `Test-MqSnapDone` (done == '1') so NG='2' stays pending.

---

## 2026-06-16 - ReplaceGfix: thread an optional SS_CODE mapping column (v2.9.3)

### Added
- **SS_CODE override is now wired end to end** (closes the GfixLog SS_CODE TODO).
  `GfixLog.ps1` always supported an SS override, but the plan never carried it, so
  every GFIX log match fell back to inferring SS from `Correl_ID_S`. Now:
  - `New-LogOp` carries an `SsCode` key; `Build-GfixEvidencePlan` gains a
    `-CorrelToSs` map and a `Resolve-GfixSsForCorrel` helper that fills each log
    op's `SsCode` (empty when the correl is not in the map).
  - `ReplaceEvidence.ps1` builds `$correlToSs` from an optional `SS_CODE` mapping
    column and passes it in; `EvidenceExecutor` already forwards `op.SsCode` to
    `Find-GfixLogForCorrel`.
  - Behavior is unchanged unless the mapping actually has an `SS_CODE` column with
    a value, so this is a safe, forward-compatible addition. New unit assertions
    in `Tests/Test-EvidencePlan.ps1` cover the override and the empty-default case.

---

## 2026-06-16 - ReviewGift/Gfix/Df: open the mode sheet, review per workbook (v2.9.2)

### Fixed
- **`ReviewEvidence.ps1` now matches its documented behavior** (VerifyTool help:
  "ReviewGift/Gfix/Df open the matching sheet up front ... per-workbook prompt").
  The implementation had drifted: it always activated the *send-data* sheet
  (`送信データ`) and searched column A for each correl id, then prompted **per
  id**. For ReviewGift the ids live on `GIFT 受信結果`, not `送信データ`, so every
  id logged `[WARN] ID not found in 送信データ column A` and the operator was
  marched through the workbook one id at a time.
  - Each workbook now brings the mode's own evidence sheet to the front via the
    already-present (but previously dead) `Open-SheetForReview` + `$openSheetName`
    switch: ReviewGift -> `GIFT 受信結果`, ReviewGfix -> `GFIX 受信結果`,
    ReviewDf -> the DF compare sheet; ReviewEvidence (bit 7) leaves the default.
  - Review is now **per workbook**: one Enter marks the review bit for every id
    in the Excel_NAME group, then saves + closes (the whole mode sheet is
    reviewed in one pass, since all correls are stacked on it). `s` skips the
    whole workbook (left pending, no save); `q` quits; `-m "comment"` records a
    per-group note. Removed the per-id `Move-ToSendDataId` navigation and the
    per-id inner loop.

---

## 2026-06-16 - Replace: fix NoGfix image overlap past row 2000 (v2.9.1)

### Fixed
- **`ExcelHelpers.ps1` anchor-row math no longer caps at row 2000.**
  `Get-RowAtOrBelow` / `Get-NextAnchorRow` / `Get-PictureBottomRow` carried a
  hard-coded `maxScanRows = 2000` ceiling. On a GIFT evidence sheet the NoGfix
  block is the trailing (4th) section — excel.png, then HM/MQ per correl, then
  Jenkins per correl, then NoGfix per correl — so once a workbook held ~10+
  correl ids the running anchor crossed row 2000. Past that the
  `startScan = floor(shape.Top / 15)` approximation also exceeded the cap, so
  `Get-RowAtOrBelow`'s `while ($r -le $maxScanRows)` never ran and returned the
  2000 cap for every lookup. Result: all further NoGfix pictures stacked on the
  same rows (overlapping images) and every correl-id `text` op overwrote the
  same capped cell (ids "not entered" — only the last one survived).
  - New `Get-MaxSheetRow` returns the worksheet's real row limit (1,048,576 on
    .xlsx/.xlsm; 65,536 on legacy .xls). The three helpers now default
    `maxScanRows = 0`, meaning "use that limit". The `shape.Top / 15` start-row
    approximation keeps the scan only a handful of rows long, so dropping the
    fixed cap costs nothing in speed.
  - Added a `startScan > ceiling` guard so an over-approximated start row
    returns the ceiling instead of silently skipping the scan.

---

## 2026-06-12 - SnapVerify M1: pure detection library (v2.9.0)

### Added
- **`SnapVerify.ps1`** — pure dot-source library (no COM, no SendKeys) providing
  all shared base logic for snap-phase instant NG detection (M1 per plan):
  - `ConvertFrom-HmPageText` / `Test-HmAbend` — HM page parse + abend verdict
    (window-based, newest-wins retry logic, ok/ng/warn/ask, per spec F1 / 2.3)
  - `ConvertFrom-MqPageText` / `Test-MqRecord` — MQ parse (absorbs Parse-GiftMq.ps1
    regex) + 3-condition verdict: no-row / time window / non-zero Rtncd (spec F2 / 2.4)
  - `ConvertFrom-JenkinsListText` / `Test-JenkinsFile` — Jenkins file-list parse
    (absorbs Parse-JenkinsList.ps1) + file exists/absent verdict + NoGfix mode (F3/F4)
  - `Get-SnapPageKind` — page-type sentinel: HmResult / MqResult / MqNoData /
    JenkinsResult / OuterFrame / Empty / Unknown (spec A3 / 3.6)
  - `Resolve-SnapRunTime` — pure logic for batch time inquiry (spec 2.2):
    '' = Now, n = no-time, explicit datetime, tolerance override
- **`Tests/Test-SnapVerify.ps1`** — unit tests covering all functions above using
  real-world fixtures from Appendix A (HM) and Appendix B (MQ / outer-frame).
- **`SnapVerify`** config section in `VerifyConfig.psd1` (Enabled, ToleranceMinutes,
  SaveText, PollTimeoutSec, PollIntervalMs, NoGfixNoteColumn) + `SnapVerify` entry
  in Scripts table.
- `SnapVerify.ps1` added to dot-source whitelist in CLAUDE.md.

### Not yet wired
M2 (MqSnap) / M3 (JenkinsSnap) / M4 (HmSnap) integration pending.
`SnapVerify.Enabled=$false` to revert to pure screenshot mode.

## 2026-06-11 - SendVsGift OCR pipeline field fixes (v2.8.1)

First end-to-end field run of Stage-2 OCR surfaced a chain of bugs; all
fixed (PRs #42-#45 + follow-up branch `claude/affectionate-wozniak-vq4j71`):

### Fixed
- **PS 5.1 array-nesting bug** across the OCR stack: library functions
  returned `,@($arr)` while callers wrapped the call in `@(...)`, which
  NESTS. Symptoms fixed: empty-string `LiteralPath` binding error, section
  filter dying on `Object[]`->`Double`, every image counting as ONE OCR
  "line" (`images=8 lines=8`), multi-image OcrTool joining all paths into
  one. Convention now: these lib functions return plain arrays; callers
  keep `@(...)`.
- **Section export with Ctrl+G groups**: section membership now uses the
  top-level shape's Top (children can report group-relative Top);
  GroupItems failures warn instead of dropping a strip.
- **Export resolution**: temp chart is created at `Scale` x shape size
  (default 3.0) and the pasted picture stretched (Chart.Shapes with
  Chart.Pictures fallback) so Excel re-renders from the original media;
  GDI+ bicubic min-width upscale as belt and braces; `[DIAG]` prints the
  first export's pixel size.
- **Legacy parse errors**: raw-Japanese comments (UTF-8 no BOM -> CP932
  mojibake) replaced with ASCII in `Read-ClipboardJson.ps1`,
  `Resolve-ExpectedTime.ps1`, `Probe-Shapes.ps1`.
- **Mirror CI**: feature-branch pushes no longer ask GitLab to delete all
  other branches (push `refs/remotes/origin/*` instead of local heads).

### Added
- `OcrTool.ps1 -Diag`: per-image sweep over every installed recognizer
  language (+ user-profile engine) with line/word counts, sample line,
  pixel size and `MaxImageDimension` check.
- `Probe-Shapes.ps1` recurses into groups (indented children).
- SendVsGift warns (with the `-Diag` command) when OCR reads nothing;
  OCR failures print the script stack trace.

### Open TODO
- **OCR still returns zero lines on the upscaled evidence PNGs** even
  though export/resolution are confirmed good; see
  `docs/SendVsGift.md` -> "Troubleshooting: OCR reads nothing" for the
  next-session checklist (engine sanity test, `-Diag` sweep, dark-
  background preprocessing, en-US engine).

## 2026-06-11 - SendVsGift OCR auto-compare + standalone OcrTool (v2.8)

### Added
- **`OcrTool.ps1`** (new, standalone): command-line OCR tool over the existing
  dot-source libs so OCR is reusable outside SendVsGift. Accepts image files /
  folders / wildcards, or `-Workbook <xlsx>` (+ optional `-Sheet`) to export
  the embedded pictures first; `-Json` / `-OutFile` / `-OutDir` outputs;
  `-ListLanguages` probes the engine. Has `param()` -> call via `&`, never
  dot-source.
- **SendVsGift review-flow rework** (operator items 2-4):
  - pending rows are grouped per evidence workbook; each workbook opens ONCE
    and the cursor just moves between correls (no close/reopen inside a group);
  - per correl the cursor jumps to the `Correl_ID_S` label cell in column A of
    the send-data sheet (`Application.Goto`, scrolled into view);
  - after every console answer Excel is brought back to the foreground
    (SetForegroundWindow on the Excel hwnd; SendKeys Alt+Tab fallback);
  - new `n` answer marks `SendVsGift=2` (NG) from the manual prompt.
- **OCR verdict rules** (pure, unit-tested in `SendMetadata.ps1`):
  - 0-byte gift file: `used CYLINDERS : 0` dataset-info screen, or
    begin-of-data + end-of-data markers on the SAME image with no `000001`
    line (custom `ZeroBytePattern` still overrides);
  - data gift file: the zero-padded max row number (000003 / 004644 style)
    must appear, and first/last records (after their row labels) must match
    by exact first token or >= 80% prefix similarity (Levenshtein, first 20
    chars) to absorb OCR noise;
  - `Compare-SendGiftEvidence` -> verdict ok / ng / unknown.
- **OCR auto-mark** (`SendVsGift.AutoMark`, default on): ok -> `SendVsGift=1`,
  ng -> `SendVsGift=2` + red end-of-run NG summary, unknown -> manual prompt.
  `2` stays pending. `-NoAutoMark` keeps the verdict advisory.
- **Per-correl picture sections**: only the pictures between a correl's
  column-A label and the next label are exported/OCR'd, so multi-correl send
  sheets no longer cross-contaminate.
- **Ctrl+G group support** in `EvidenceImageExport.ps1`: grouped pictures were
  previously skipped entirely (type filter); groups are now flattened and each
  child picture is exported on its own (also dodges the OCR engine max image
  dimension on wide grouped strips).

### Fixed
- `VerifyTool.ps1` SendVsGift phase now has an OCR option: `o`/`ocr` toggle at
  the option prompt (the `-ocr` "unknown option" dead end), plus a `-Ocr`
  CLI switch; config `SendVsGift.Ocr` is the persistent default.
- `SendVsGift.ps1` standalone launch no longer dies on `mapping_.csv`:
  WorkDir/Owner fall back to `verify_session.json`, then to the single
  `mapping_*.csv` in the work folder, then to a prompt.

### Notes
- Authored in a Linux cloud env: parse/unit tests are cloud-runnable, but the
  Excel COM section export, Find/Goto cursor jumps, foreground switching and
  the WinRT OCR call need a Windows + Excel 2019 smoke test.
- Copying a child picture out of a Ctrl+G group uses `Shape.Copy` on the
  group item; if a given Excel build refuses that, ungroup once or report it
  (a whole-group export fallback can be added).

## 2026-06-11 - Full-width filename fallback

### Added
- **Reusable full-width filename resolver** in `WorkbookResolver.ps1`:
  `FullWidthFilenameResolver` normalizes full-width ASCII to half-width,
  detects candidate filenames, and enumerates matching files by filter.
- **Generic fallback helpers** (`Resolve-FullWidthFileName`,
  `Find-FullWidthFilenameCandidates`) so any not-found filename path can warn
  and optionally prompt before using a full-width candidate.
- **Workbook integration**: `Find-WorkbookByExcelName` still prefers exact and
  wildcard evidence/J4 matches, then uses the full-width fallback with
  `Prompt` / `Accept` / `Reject` policy.
- **Unit coverage** in `Tests/Test-WorkbookResolverFullWidth.ps1` for workbook
  and generic filename fallback behavior.

### Notes
- Interactive phases should keep `Prompt` so the operator approves the
  full-width filename. Non-interactive tests/batch flows should pass `Accept` or
  `Reject` explicitly.


## 2026-06-11 - SendVsGift Stage 2 OCR skeleton

### Added
- **Windows built-in OCR wrapper** `OcrWindows.ps1` (dot-source lib): calls the
  `Windows.Media.Ocr` WinRT API from PowerShell 5.1 -- the same engine family
  as the Snipping Tool text extraction, zero installs. Returns plain
  line/word objects with pixel bounding boxes; never throws at dot-source
  time on non-Windows hosts.
- **Pure send-metadata lib** `SendMetadata.ps1` (unit-tested,
  `Tests\Test-SendMetadata.ps1`): rebuilds the spacing the Japanese
  recognizer drops from word boxes, detects the 0-byte pattern, guesses row
  counts, builds `send_metadata.csv` records parallel to `gift_metadata.csv`,
  and compares the two sides (match / mismatch / unknown per field; absence
  of OCR evidence is never a mismatch).
- **Evidence picture export** `EvidenceImageExport.ps1` (dot-source lib):
  exports embedded send-sheet screenshots to PNG via a temp ChartObject,
  top-to-bottom, skipping `verifyMark_*` shapes.
- **SendVsGift `-Ocr` flow**: with `-Ocr` (CLI) or `SendVsGift.Ocr = $true`
  (config / work-folder overlay), each pending workbook gets its send-sheet
  pictures exported to `data\send_images\<Correl_ID_S>\`, OCR'd, recorded in
  `data\send_metadata.csv`, and a per-field send-vs-gift verdict is printed
  before the unchanged manual Enter-to-mark prompt. OCR failure or absence
  falls back to the manual flow; mapping semantics untouched.
- New `SendVsGift` config block (`Ocr`, `OcrLanguage`, `SendSheetName`,
  `ZeroBytePattern`) in `VerifyConfig.psd1`, reachable from the JSON overlay.

### Notes
- Authored in a Linux cloud env: parse/unit tests are cloud-runnable, but the
  Excel COM export and the WinRT OCR call need a Windows + Excel 2019 smoke
  test (`Tests\Run-Tests.ps1`, then `SendVsGift.ps1 -Ocr` on a copy).
- 0-byte pattern and row-number parsing are first-guess heuristics; tune with
  representative SEND screenshots (see docs/SendVsGift.md TODOs).


## 2026-06-09 - Work-folder config precedence + workbook prefix

### Changed
- **Project-level workbook prefix.** `Workbook.ExcelPrefix` now configures the
  fixed prefix before `_<Excel_NAME>` for J4 evidence files. New mappings no
  longer generate an `Excel_Prefix` column; existing mapping rows that already
  carry `Excel_Prefix` still override the project prefix for compatibility or
  rare per-workbook exceptions.
- **Cleaner `InitConfig`.** `InitConfig` now writes a separate
  `verify_config.README.txt` field guide next to `verify_config.json`, keeping
  the JSON valid and compact while still explaining what each field affects.
  Runtime overlay loading strips metadata keys such as `_README` / `_comment`.
- **Config precedence tightened.** `Window.NoResize`, `Align.J4BaseDir`,
  `CheckSheet.Path`, and `Workbook.ExcelPrefix` now follow the intended order:
  CLI args > work-folder JSON > defaults/session fallback.

## 2026-06-09 - Per-work-folder JSON config overlay

### Added
- **Per-work-folder config overlay (`verify_config.json`).** Each work folder
  may now carry a JSON file that is deep-merged over `VerifyConfig.psd1` at
  startup, so every case can fully customize its settings without touching the
  shared `.psd1`. Precedence is **CLI args > work-folder JSON > .psd1 defaults**.
  Because almost every phase already gets its values from the merged `$Config`
  (via `Invoke-ToolPhase`), the overlay reaches them all: owner, window size +
  crop, mark boxes (`Mark.Boxes`), mail subject/body (`Mail`), reviewer, check
  sheet, Df region, GFIX-log highlight, Replace labels, Align J4 dir,
  DeliverFiles targets, timing, and more.
  - File name is configurable via `Paths.OverlayName` (default
    `verify_config.json`); it lives in the WorkDir.
  - Japanese in the overlay (mail templates) is plain UTF-8 - no BOM and no
    `[char]` gymnastics, cleaner than the BOM'd `.psd1`.
  - The startup banner shows `Config overlay : ...` when one is loaded; a
    bad/unparseable overlay only warns, it never blocks startup.
- **`InitConfig` phase** (aliases `Config` / `MakeConfig` / `EditConfig`).
  Writes a starter `verify_config.json` into the WorkDir, pre-filled from the
  current effective config so the operator edits real values, not a blank
  template. `-Force` regenerates and keeps a `.bak`. Structural keys
  (`Scripts` / `PhaseOrder` / `Aliases`) are left out, but any `.psd1` key can
  be added by hand.
- **`ConfigOverlay.ps1`** - new pure, dot-sourced lib (no `param()`, ASCII, no
  BOM) with the deep-merge + JSON<->hashtable + generator helpers. Unit-tested
  by `Tests\Test-ConfigOverlay.ps1` (covers the PS 5.1 empty-array-as-"" and
  `\uXXXX`-escape quirks so Mark boxes survive a write/read round-trip).
- **Centralized `ExpectedTime` settings** in `VerifyConfig.psd1` (`TimeColumn` /
  `IdColumn` / `LookbackHours` / `TimeFormat`). `Resolve-ExpectedTime.ps1` now
  takes a `-TimeFormat` param instead of hard-coding the format. The time
  VALUES stay per-row in the mapping CSV (per-correl, not global) - that is the
  one deliberately non-JSON 'expected time' piece.
- **`Clone.SourceDir`** key so the Clone source folder can be set per work
  folder too (CLI > overlay > session).

### Notes
- Run `Tests\Run-Tests.ps1` on Windows to parse-check every `.ps1` and run
  the new overlay unit tests before trusting this on a live case (the cloud
  build env has no PowerShell).

## 2026-06-02 - Incremental mapping add + Excel_Prefix auto-capture

### Added
- **Incremental mapping add (`-Add`).** `Generate-HostOpenMapping.ps1 -Add`
  merges freshly-selected rows INTO an existing `mapping_<Owner>.csv` instead
  of overwriting it. Existing rows — and ALL their progress (snaps, isReplaced,
  isMarked, isReviewed, Excel_Prefix, delivery flags, comments) — are kept
  verbatim; only `Correl_ID_M` values not already present are appended. Use it
  to grow the map day by day:
  `-Add -JobNames CJODJDEU,CJODJDB5` / `-Add -CorrelIdsM JIDSC09M` /
  `-Add -ExcelNames LJRVWD64` / `-Add -WbsStartRow 2300 -WbsEndRow 2400`.
  Reachable from the menu (`add` toggle) and the `Mapping` phase wiring.
- **`-ExcelNames` selector** for Generate/VerifyTool — accepts Excel_NAME(s)
  and reverse-maps each to its JOB_NAME (index-5 `W`→`J`) to look the row up
  in GFIX. Menu key `ex`.
- **`Get-PrefixFromFilename`** in `WorkbookResolver.ps1` — inverse of
  `Get-ExcelFullStem`; recovers the J4 prefix that precedes `_<Excel_NAME>`.

### Fixed
- **JenkinsSnap keeps window ops on Edge (folded in from codex's fix).** After
  `Read-Host`, some terminals keep the console as the foreground window, so the
  old code resized/screenshotted the **CLI** instead of Edge. JenkinsSnap now
  resolves the real `msedge` MainWindowHandle (`Activate-JenkinsEdgeWindow`),
  drops the `Switch-ToEdge` Alt+Tab dance, and screenshots via the activated
  `$edgeHwnd` rather than `GetForegroundWindow()`. Returns a zero handle (and
  fails the row) instead of operating on the wrong window. New `.ps1` files
  normalized to no-BOM per encoding policy.

### Changed
- **Clone now captures `Excel_Prefix`.** When a workbook is cloned from
  `-SourceDir` (real filename `<prefix>_<Excel_NAME>.xlsx`), Clone extracts the
  prefix and writes it back into the mapping (per `Excel_NAME`, atomic write).
  This is the missing "input point" for `Excel_Prefix` — downstream phases
  (CheckSheet / DeliverMail / DeliverFiles) now get the exact J4 filename
  without any manual entry. Existing rows/progress are untouched.

## 2026-06-01 - Delivery: review check sheet fill + review-request mail

The final hand-off step. Two new phases close the workflow after review.

### Added
- **DeliverMail phase.** One Outlook **draft** per evidence Excel (grouped by
  `Excel_NAME`), built via Outlook COM `CreateItem` + `Display` — never
  auto-sent. The operator eyeballs each draft, clicks Send by hand, then presses Enter
  in the shell to set the new `isDelivered` mapping flag (`1` = sent). `s` skips,
  `q` quits, and `-m "comment"` records a note in the new `DeliverComment` column
  (per `Excel_NAME`, like `ReviewComment`). Subject =
  `【GIFT廃止対応】<Phase>レビュー依頼(<Excel_NAME>)`; body + reviewer + UNC paths
  are all config-driven (`Mail` / `Reviewer` in VerifyConfig.psd1). Outlook is
  released but never Quit (it may be the operator's live session).
- **CheckSheet phase.** Appends one row per Excel to the shared review check
  sheet (sheet `Check Sheet_J4`): A No. (continued, only if blank), B 記入日
  (today, format copied from the row above), C `JAVA`, E `J4内部ﾚﾋﾞｭｰ`,
  F full evidence filename, G owner, H reviewer. Because it is a public
  document the edit is **double-checked**: a TEMP copy is filled and opened for
  visual review; on Enter the original is re-stat'd and, only if it is unchanged
  since the preview began, the identical edits are committed — otherwise the
  write is **held** so the operator can re-check. Already-listed Excels are
  skipped unless `-Force`. Path comes from `CheckSheet.Path`; if missing the
  phase prompts (and remembers it in `verify_session.json`).

### Changed
- **MappingStore** now defaults two new columns: `isDelivered` (`0`) and
  `DeliverComment` (`''`). `isDelivered` is a `PhaseOrder` field, so it is
  auto-added to existing mappings on startup and shown in Status.

## 2026-06-01 - Review workflow: header-fill fix, MarkGfix merge, review comments, mode sheet

Host->Open focus. Five related improvements:

### Fixed
- **Replace no longer drops the N1:U1 header fill.** `Reset-SheetBelowRow`
  (ExcelHelpers.ps1) used `Range.Clear()` on `A<start>:T<last>`, which wipes the
  *entire* merged cell when a colored header banner merged above the start row
  dips into the clear range. It now snapshots the fill+value of any such
  above-anchored merge on the boundary row, clears, then restores (re-merging
  defensively). Shared by all three Replace modes, so the fix covers
  ReplaceGift/Gfix/Df uniformly.

### Changed
- **GFIX-log highlight folded into MarkGfix.** The yellow "Command:" highlight is
  now applied in the same pass that draws GFIX red rectangles (one workbook open,
  tracked by `isMarked` bit 2). The standalone `isGfixLogMarked` column and the
  `MarkGfixLog` phase entry are removed. Core logic moved to the shared
  `Invoke-GfixLogHighlight` in ExcelHelpers.ps1; `MarkGfixLog.ps1` stays as a
  by-name re-highlight utility (no mapping column).
- **Review opens the matching sheet.** ReviewGift/Gfix/Df now bring
  GIFT/GFIX jushin kekka (or the DF compare sheet) to the front on open.

### Added
- **Review comments.** At the per-workbook Review prompt, append `-m "comment"`
  (works with Enter / `s` / `q`) to record a note in the new `ReviewComment`
  column (per Excel_NAME group). Prior notes are shown when the workbook opens.
  New read-only **Comments** phase lists every recorded note.

## 2026-05-31 - Cleanup pass: paste residue, SnapConfig BOM, encoding policy, JenkinsSnap DryRun

Follow-up to the review of the shared-lib refactor. The big blockers
(GfixLogDownload mapping-truncation + failure recovery, DfSnap region capture,
plan-driven Replace) were already fixed in the prior PR; this pass closes the
gaps that survived.

### Fixed
- **Pack-LlmContext paste residue** removed from 6 files whose tails carried a
  truncated `` ` `` / ``` ``n ``` / `--- File: X ---` separator that breaks the
  PowerShell parser: `SnapConfig.psd1`, `Run-Snap.ps1`, `MqSnap.ps1`,
  `HmSnap.ps1`, `Crop-Snap.ps1`, `ExcelSnap.ps1`.
- **`SnapConfig.psd1`** holds raw Japanese labels but had NO BOM, so
  `Import-PowerShellDataFile` would mojibake them -> added the UTF-8 BOM
  (per the .psd1 rule in CLAUDE.md).
- **`Fix-Encoding.ps1`** rewritten: it used to add a BOM to *every* file,
  which violated the ".ps1 = no BOM" policy. It now enforces the documented
  policy (.ps1 -> strip BOM, warn on non-ASCII; .psd1 -> BOM only when it holds
  raw text; .json/.jsonl -> no BOM) and uses robust extension filtering instead
  of the fragile `-Include` (no `-Recurse`).
- **`JenkinsSnap.ps1 -DryRun`** no longer opens Edge or prompts for navigation;
  it now reports the per-row capture plan and skips all UI.

### Added
- **`Check-Encoding.ps1`** now also fails on Pack-LlmContext paste residue
  (`--- File:` separators / stray ``` ``n ``` markers) in any business script,
  so a truncated paste is caught in CI instead of at runtime.

## 2026-05-29 - Shared MappingStore + plan-driven Replace + recovery/monitoring

Large refactor toward stability, recoverability, encoding safety, and a
review-standard evidence layout. New pure (COM-free) libraries are unit-tested;
the rest validated by static analysis (no PowerShell/Excel in the build env).

### Added - shared libraries (dot-source, ASCII source, no BOM)
- `MappingStore.ps1` - single source of truth for mapping_<Owner>.csv:
  `Import-Mapping`, `Export-MappingAtomic` (temp file + Move with retry +
  backoff; never silent on a locked CSV), `Ensure-MappingColumns`,
  `ConvertTo-TargetIdList` (array / comma / trim), `Test-TargetRow`,
  `Get-PendingRows` (snap + bitmask), `Set-MappingBit`.
- `GfixLog.ps1` - pure GFIX receive-log matcher. `SS_CODE = Substring(4,1)`;
  fragment `/appl/<TO>/<TO>Ver1/gfix/recv/<id> <SS>`; 0 match = fail; many =
  newest by timestamp + warning; returns the whole file's lines.
- `EvidencePlan.ps1` - pure correl-major plan builders (`Build-Gift/Gfix/Df
  EvidencePlan`) encoding the review order; Jenkins / NoGfix are trailing
  sections; NoGfix pictures optional; `Select-ValidCorrelIds` drops #VALUE!/blank.
- `EvidenceExecutor.ps1` - walks a plan and performs the Excel inserts;
  reports MissingRequired / MissingOptional / Warnings.
- `ProgressLog.ps1` - append-only `status\progress.jsonl` (UTF-8 no BOM).
- `ProjectLabels.ps1` - Japanese sheet/label names built from `[char]` so
  consumers stay ASCII / codepage-agnostic.
- `ScreenRegion.ps1` - pure screen-region clamp math.
- `AlignCompare.ps1` - pure sheet compare + migration-type classification.
- `Tests\` - `Run-Tests.ps1` (parse-checks every .ps1 + runs units) and units
  for MappingStore / GfixLog / EvidencePlan / ScreenRegion / AlignCompare.
- `Check-Encoding.ps1` - enforces the no-BOM (.ps1) / BOM-required-Japanese
  (.psd1) policy and prints constructed Japanese labels.
- `Watch-MappingProgress.ps1` - read-only monitor; copies the mapping and tails
  progress.jsonl, so it never locks mapping_<Owner>.csv.
- `Align.ps1` - Align/Precheck phase: compare work evidence vs the J4 baseline
  workbook by Excel_NAME; DryRun report by default, `-Apply` syncs values
  (formats TODO). Migration-type branching (Host->Open = 3 receive sheets;
  Open->Open / Open->Host add the GIFT/GFIX send-result sheets).

### Changed
- `Generate-HostOpenMapping.ps1` - removed pasted garbage at EOF (would break
  the file); owner-match arrows built via `[char]` (raw arrows silently broke
  matching under no-BOM PS 5.1); added `isMarked` / `isGfixLogMarked` columns;
  on regenerate (`-Force`) old completion status is merged by Correl_ID_M so
  finished work is not wiped; added owner / GFIX-row match counts.
- `JenkinsSnap.ps1` - routes through MappingStore (atomic per-row write instead
  of full-CSV re-read/re-write); emits progress events. Stable Edge/URL/
  screenshot logic and operator prompts kept.
- `DfSnap.ps1` - `region` capture default (df.exe window handle is flaky); waits
  for MainWindowHandle; window mode validates the rect and falls back to region
  (not fullscreen); per-direction crop for the asymmetric shadow.
- `ReplaceEvidence.ps1` - rewritten plan-driven (correl-major), replacing the
  folder-major loop. Gift/Gfix/Df builders + executor; GFIX log via the matcher;
  `isReplaced |= bit` only when all REQUIRED pieces inserted; NoGfix optional
  (`-AllowMissingOptionalNoGfix`); per-correl misses -> progress.jsonl.
- `GfixLogDownload.ps1` - per-correl transaction; on a missing log it does NOT
  blind-navigate: interactive pauses for manual download/retry/skip,
  `-NonInteractive` stops the run. Log naming
  `<id>_<timestamp>_<orig>.log`; GFIX_log set only when a log is really found.
- `VerifyConfig.psd1` / `VerifyTool.ps1` - Df region/crop config; new `Align`
  and `WatchProgress` phases, scripts, aliases; Df region args passed through.

### Notes / open items
- Snap output paths are phase-only (`snap\<type>\<Correl_ID_S>.png`); no
  biz_code/to_code subfolders (TO_code still groups Jenkins navigation only).
- Align full branching needs two domain inputs: the FROM_sys/TO_sys literals
  meaning "Host" (`-HostSystemTypes`) and confirmation of per-type sheet sets.
  Until set, type is Unknown and Align uses the Host->Open scope with a warning.
- Replace partial state is tracked by row bits + progress.jsonl (no new columns).

## 2026-05-19 - ReviewEvidence live test + Apply-LlmPatch v3

### Added / Changed
- Added and wired `ReviewEvidence.ps1` manual review flow.
  - New review phases: `ReviewGift`, `ReviewGfix`, `ReviewDf`, and `ReviewEvidence`.
  - `isReviewed` now follows bitmask semantics: `1=GIFT`, `2=GFIX`, `4=DF`, `7=all`.
  - `ReviewEvidence.ps1` opens evidence workbooks by `Excel_NAME`, waits for manual review, then saves/closes and updates mapping.
- Updated `VerifyConfig.psd1` with review phase entries, aliases, `SaveWaitMs`, and review bit values.
- Updated `VerifyTool.ps1` so review phases route to `ReviewEvidence.ps1` with `ReviewBit`.
- Fixed `ReviewEvidence.ps1` `$pid` bug by avoiding PowerShell's built-in read-only `$PID` variable.
- Explicitly opened workbooks as read-write via `Workbooks.Open($file, 0, $false)` and added read-only detection.
- Moved cursor relocation to after manual review instead of immediately after opening.
  - After manual review, the script selects `A3` by default, or `A1` for sheets whose name contains the arrow marker.
  - It also scrolls the active window to the top-left area after selecting the target cell.
- Clarified review prompt wording: `update mapping` is used instead of `mark`, to avoid confusion with the red-rectangle Mark phase.

### Tooling
- Replaced `Apply-LlmPatch.ps1` with v3 behavior.
  - Resolves relative patch paths against the script/repo directory.
  - Trims one boundary newline inside `<search>` / `<replace>`.
  - Validates multiple patches against the in-memory updated file state.
  - Writes each changed file once, preventing later patches from overwriting earlier patches on the same file.
  - Preserves BOM and original line endings.
- Confirmed that patch text copied with Windows PowerShell must use `Get-Content -Raw -Encoding UTF8 | Set-Clipboard` to avoid Japanese mojibake.

### Live test notes
- `ReviewGift -TargetIds QJRVWD50` successfully opened the workbook and updated `isReviewed` bit `1`.
- `ReviewGift -TargetIds KJRVWD64` successfully opened the workbook, waited for manual review, saved/closed, and updated mapping.
- Current remaining issue: after `Ctrl+S` + `Esc`, Excel may still report `$wb.Saved = false`, causing an extra confirmation prompt. Next change should remove the second confirmation and use a longer wait before close.

### Pending / Next
- Change save routine to:
  1. send `Ctrl+S`;
  2. wait about 300 ms;
  3. send `Esc` to dismiss the GenBa macro prompt;
  4. wait about 5 seconds for network-share save to settle;
  5. if `$wb.Saved` is still false, log a warning only;
  6. close without second save to avoid a macro loop;
  7. update mapping and continue to the next workbook.
- Keep `Close($false)` for now. Do not switch to `Close($true)` unless the macro behavior is retested, because close-time save may trigger the same macro/prompt again.
- After the save-close flow stabilizes, run a multi-workbook review pass without `-TargetIds`.

## 2026-05-18 (Session 3) — AI Co-workflow Tooling & Encoding Fixes

### Added / Changed
- **AI Sync Infrastructure**: Added `Pack-LlmContext.ps1`, `Apply-LlmPatch.ps1`, and `Export-DailyPatch.ps1` to facilitate secure, clipboard-driven LLM interactions bypassing Genba network restrictions.
- **Encoding Fixes**: Enforced `-Encoding UTF8` across all `Get-Content` and `Set-Content` calls in the LLM toolchain to prevent Shift-JIS text corruption (文字化け).
- **Docs**: Planned deprecation of `HANDOFF.md`. Updated `CLAUDE.md` to track local build tools.

## 2026-05-18 (later2) — v2.2: Mark phase, auto column repair, shape probe

### Added

- **`Mark.ps1`** — Phase `MarkGift` / `MarkGfix` / `MarkDf`. Draws red rectangles around designated areas of each picture in the evidence workbook. Idempotent: shapes whose name starts with `verifyMark_` are cleared before drawing, so re-runs are safe.
  - Reads each picture's `AlternativeText` metadata (stamped by `ReplaceEvidence.ps1`) to know what the picture represents (`v1|<folder>|<correl>`).
  - For each picture, looks up `VerifyConfig.psd1 -> Mark.Boxes -> <folder>` to find the list of `(OffsetX, OffsetY, Width, Height)` rectangles to draw, in points, relative to the picture's top-left.
  - `isMarked` bitmask field (1=Gift, 2=Gfix, 4=Df) tracks completion. Bit only set when at least one mark was drawn and nothing failed.
  - All marks ZOrder = `msoBringToFront` so they sit on top of the pictures.
  - Line color = red BGR `0x0000FF`, line weight default `1.5` (override per-box or via `Mark.LineWeight`).

- **`Probe-Shapes.ps1`** — Calibration tool. Lists every Shape in a workbook with its name, type, `(Left, Top, Width, Height)`, and `AltText`. Color-codes output:
  - **green** = Picture with `v1|...` metadata (Mark anchors on these).
  - **yellow** = manual AutoShape (your reference rectangle — measure these).
  - Prints the calibration recipe at the end:
    ```
    OffsetX = AutoShape.Left - Picture.Left
    OffsetY = AutoShape.Top  - Picture.Top
    Width   = AutoShape.Width
    Height  = AutoShape.Height
    ```
  Usage: `.\VerifyTool.ps1 -Phase ProbeShapes -ProbeFile evidence\KJRVWD64.xlsx`

- **`ExcelHelpers.ps1`** additions:
  - `Set-ShapeMetadata` / `Get-ShapeMetadata` — store and read `"v1|<key>|<value>"` payload on a Shape's `AlternativeText`. Used to identify pictures across runs.
  - `Add-RedRectangle` — hollow red border rectangle at absolute `(Left, Top)`, configurable `Width`/`Height`/`LineWeight`/`Name`. Sets `msoBringToFront`.
  - `Remove-MarkShapes` — deletes every Shape on a sheet whose Name starts with a given prefix. Used by Mark for idempotent re-runs.

- **`ReplaceEvidence.ps1`** changed:
  - Every inserted Picture is now stamped with `Set-ShapeMetadata` immediately after insertion. ExcelSnap gets key `'excel'` and the `JOB_NAME` as value. Per-correl snaps get the source folder name and `Correl_ID_S` as value. NoGfix tail snaps stamped too. This is what makes Mark work.

- **`Ensure-PhaseColumns`** function in `VerifyTool.ps1`. Reads `PhaseOrder`, finds every non-empty `Field`, ensures the mapping CSV has that column (defaults missing cells to `'0'`). **Auto-called on every startup** so adding a new phase/field never causes `(value missing)` issues. Existing data is never modified.
  - Manual entry point: `.\VerifyTool.ps1 -Phase RepairMapping`.
  - Solves: "I shouldn't lose progress just because I changed the mapping module" — old mapping CSVs upgrade in place.

- **`VerifyConfig.psd1`** additions:
  - New `Mark` section with `NamePrefix`, `LineWeight`, and `Boxes` table per source folder. Default offsets are placeholders (all `OffsetX=0, OffsetY=0`); calibrate via Probe.
  - New `Scripts` entries: `Mark`, `Probe`.
  - New `PhaseOrder` entries: `MarkGift` (bit=1), `MarkGfix` (bit=2), `MarkDf` (bit=4), `RepairMapping`, `ProbeShapes`.
  - New aliases: `Mark` / `Mgift` / `Mgfix` / `Mdf` / `RepairMapping` / `Repair` / `EnsureCols` / `Probe`.

### How to calibrate Mark (first-time setup)

1. Run `ReplaceGift` once on a single Excel: `.\VerifyTool.ps1 -Phase ReplaceGift -TargetIds KJRVWD64`.
2. Open `evidence\KJRVWD64.xlsx` manually.
3. Switch to the `GIFT受信結果` sheet.
4. Draw a red rectangle by hand around the area you want Mark to circle on one of the pictures (the area depends on which picture's source folder — e.g. for `GIFT_HM` picture, circle the `処理状態` cell).
5. Save the workbook (leave it closed when you run probe).
6. `.\VerifyTool.ps1 -Phase ProbeShapes -ProbeFile <full path to that xlsx>` — note the Picture position and the AutoShape position.
7. Compute `OffsetX = AutoShape.Left - Picture.Left`, `OffsetY = AutoShape.Top - Picture.Top`, `Width = AutoShape.Width`, `Height = AutoShape.Height`.
8. Edit `VerifyConfig.psd1 -> Mark -> Boxes -> 'GIFT_HM'` (etc.) with the measured values.
9. Repeat per folder you care about (`GIFT_MQ`, `GIFT_Jenkins`, etc.).
10. Run `.\VerifyTool.ps1 -Phase MarkGift` — it will draw the same rectangle at the right place on every picture across every evidence workbook.

For folders you don't want marked (like `GIFT_noGfixfile` and `excel`), leave the list empty `@()`.

### Known limitations

- All pictures from the same source folder get the same rectangle. If the row position varies inside the picture (e.g. HM occasionally has the target row on row 2 instead of row 1), the rectangle will be off. OCR support is the planned escape hatch but not yet built — see `OcrLocate.ps1` in pending.
- `Mark` requires `ReplaceEvidence` to have run first (otherwise pictures have no metadata). If you re-run `ReplaceGift` after `MarkGift`, all marks are wiped by `Reset-SheetBelowRow`; just re-run `MarkGift` after.
- Multiple AutoShape candidates in the same Probe output (e.g. you drew 2 reference rectangles) are all listed — pick whichever is yours.

---

## 2026-05-18 (later) — v2.1: Validate phase + Claude Code context

### Added

- **`Validate.ps1`** — Phase `Validate` (aliases: `Check`, `Diagnose`). Read-only diagnostic. Scans `WorkDir` without touching Excel and reports:
  - Mapping file presence + required column check + `isReplaced` bitmask distribution (e.g. `none=4, Gift=2, all=1`).
  - Directory structure (`evidence`, all `snap/*` subfolders, `DATA`, `log`) with PNG/XLSX counts.
  - Template files (`template.xlsx`, `template_<bizcode>.xlsx`) present in WorkDir.
  - **Per Excel_NAME readiness matrix** — for each Excel_NAME, a Y/N per phase (Clone / Gift / Gfix / Df) plus a compact `missing` column showing what's blocking it (`evidence`, `excel`, `gHM`, `gMQ`, `gJk`, `GHM`, `GJk`, `DF`).
  - Aggregate readiness totals per phase (e.g. `ReplaceGift : 5/8 ready`).
  - Next suggested action with actual CLI commands to run.
  - `-Compact` suppresses the per-Excel matrix.
  - `-TargetIds` narrows the scan.

- **`CLAUDE.md`** — context file for Claude Code at home. Documents project purpose, file map, key conventions (dot-source rules, switch-flag pattern, encoding, bitmask), Excel COM rules, current state, planned phases, Misaki's preferences, and the cross-environment workflow pattern.

- **Clone next-step hints** — `Clone.ps1` now prints clear follow-up commands at the end. If anything was missed, it tells you which fallback locations were tried. If anything was cloned, it points to `Validate` and `ReplaceGift` as the next moves.

- **`VerifyConfig.psd1`** — `Scripts.Validate = 'Validate.ps1'`, `PhaseOrder` entry, aliases (`Validate`, `Check`, `Diagnose`).

### Why Validate matters

When entering a new work session, Misaki was previously guessing which phase to run next. Status only shows mapping CSV column states — it doesn't know whether the actual snap PNGs exist on disk. Validate fills the gap by cross-checking mapping rows against filesystem state in one pass, so the answer to "what should I run next?" is one command away.

---

## 2026-05-18 — v2: Clone + Replace + bitmask

### Added

- **`ExcelHelpers.ps1`** — dot-source library for Excel COM operations.
  - `New-ExcelApp` / `Close-ExcelApp` — lifecycle, ScreenUpdating off, alerts off.
  - `Open-Workbook` / `Close-Workbook` / `Get-SheetByName` / `Unhide-AllSheets`.
  - `Reset-SheetBelowRow` — deletes shapes whose top ≥ row's top, then clears values + formats + highlights in the range `A<startRow>:T<lastUsed>`. Uses `End(xlUp)` from the bottom of column A to find last used row (fixes the `xlDown` bug in the old script).
  - `Get-RowAtOrBelow` / `Get-NextAnchorRow` — anchor-row math using `shape.Top + shape.Height` against `Cells(r,1).Top`. Approximates start scan row from `shape.Top / 15` for speed.
  - `Insert-PictureSendToBack` — inserts picture at native size with z-order = `msoSendToBack` (1), so later Mark rectangles will stay on top.
  - `Write-PlainText` — plain label without bold / color / highlight.
  - `Write-LogLines` — paste multi-line log content into stacked cells.
  - `Get-BitValue` / `Set-BitValue` — read / `-bor` write on integer columns.
  - `Ensure-Column` — adds a missing column to every row before `Export-Csv` so it persists.

- **`Clone.ps1`** — Phase `Clone` (aliases: `MkExcel`, `RenameExcel`).
  - Groups mapping by `Excel_NAME`.
  - Per group, tries source paths in priority order:
    1. `<SourceDir>\<bizcode>\<Excel_NAME>.xlsx` for each bizcode candidate.
    2. `<WorkDir>\template_<bizcode>.xlsx`.
    3. `<WorkDir>\template.xlsx` (universal fallback).
  - Bizcode candidates come from `-BizCodes` if given, otherwise from row's `TO_code` then `FROM_code` (deduped).
  - Copies to `<WorkDir>\evidence\<Excel_NAME>.xlsx`.
  - Skip if dest exists unless `-Force`.
  - Prompts for `SourceDir` interactively if neither CLI flag nor session has it.

- **`ReplaceEvidence.ps1`** — Phases `ReplaceGift`, `ReplaceGfix`, `ReplaceDf`.
  - Single script, `-Mode Gift|Gfix|Df` switches behavior.
  - Per `Excel_NAME` group: open workbook → find sheet by mode → `Reset-SheetBelowRow 3` → insert ExcelSnap at B3 (Gift/Gfix only) → stacked per-correl snaps (`GIFT_HM`/`GIFT_MQ`/`GIFT_Jenkins` or `GFIX_HM`/`GFIX_Jenkins` or `DF`) → tail per mode → save.
  - Tail:
    - **Gift** — label `GFIX Jenkins フォルダ受信ファイルなし` once, then `GIFT_noGfixfile\<correl>.png` snaps stacked. NoGfix snaps may legitimately be absent; absence is logged as info, not a failure.
    - **Gfix** — per-correl label `GFIX受信log` + placeholder text. Stub function `Get-GfixLogLines` returns `<<TODO: GFIX 受信 log for <correl>>>` for now; replace with real grep against `work\log\` after `GfixLodDownload` lands (cf. old `Replace-GFIX.ps1` — `Find-RecvLogFile` / `Find-SendLogFile` / `Extract-SystemOutBlock`).
    - **Df** — nothing extra.
  - **All-OK contract** — `isReplaced |= bit` only if every required image existed and was inserted without error. Missing required images mark the run as failed for that group and the bit stays clear.

- **`isReplaced` bitmask field** in `mapping_<owner>.csv`.
  - `bit 0 (1)` = Gift done, `bit 1 (2)` = Gfix done, `bit 2 (4)` = Df done. Total 7 = all done.
  - One column instead of three flag columns, avoids schema bloat.
  - `Ensure-Column` adds the column to every row on first run so `Export-Csv` writes it.

- **`Get-FieldStats` bitmask support** in `VerifyTool.ps1`. New optional `BitValue` parameter. When `> 0`, "done" means `(value -band BitValue) -eq BitValue` instead of `eq '1'`.

- **`PhaseOrder` `BitValue` entries** in `VerifyConfig.psd1`. `Show-Status` and `Get-RecommendPhase` both read it. Status display shows `bit=N` next to the field name.

- **`CloneSourceDir` session persistence**. `VerifyTool.ps1` now has `-CloneSourceDir <path>` and `-BizCodes A,B` parameters; `CloneSourceDir` is saved into `verify_session.json` so subsequent runs reuse it without re-typing.

- **`Ask-RunOptions`** in `VerifyTool.ps1` gained two more interactive options: `d` to set `CloneSourceDir`, `b` to set `BizCodes`.

- **Aliases** in `VerifyConfig.psd1`:
  - `Clone` / `MkExcel` / `RenameExcel` → `Clone`
  - `Replace` / `ReplaceEvidence` → `ReplaceGift` (default; explicit per-mode names below)
  - `ReplaceGift` / `Rgift` → `ReplaceGift`
  - `ReplaceGfix` / `Rgfix` → `ReplaceGfix`
  - `ReplaceDf` / `Rdf` → `ReplaceDf`

- **`Replace` section** in `VerifyConfig.psd1`:
  - `StartRow = 3`, `ColAnchor = 2`, `BlankRowsBetween = 1`, `ClearEndColumn = 20`.
  - `GiftNoGfixLabel`, `GfixLogLabel`, `GfixLogTodoText`. Each can be edited without touching code. Empty values fall back to the in-code `[char]0xNNNN` defaults.

### Changed

- `Get-FieldStats` signature: added `[int]$BitValue = 0`. Default behavior (no `BitValue`) is unchanged — still `eq '1'`.
- `Show-Status` reads `BitValue` from each phase entry and prints `bit=N` next to the field name when present.
- `Get-RecommendPhase` likewise honors `BitValue` when picking the next pending phase.
- Old planned-only handler for `ReplaceEvidence` removed; `ReplaceEvidence` alias now points to `ReplaceGift` so old muscle memory still works.
- `Show-VerifyHelp` gained Clone / Replace examples and the bitmask legend.

### Conventions kept

- Switch flags resolved to `[bool]$X.IsPresent` before any dot-source, to avoid the `$Force` overwrite bug pattern.
- Tool scripts with `param()` are never dot-sourced; they are called via `& $p @args`. `ExcelHelpers.ps1` has no `param()` so dot-sourcing it from `ReplaceEvidence.ps1` is safe.
- Japanese text in `.ps1` files uses `[char]0xNNNN` for sheet names. Labels live in `VerifyConfig.psd1` as literal Japanese strings (UTF-8 BOM PSD1).
- English-only console output to avoid encoding issues in Windows shells.

### Pending / next iteration

- `Mark.ps1` — red rectangles, highlights overlaid on inserted pictures. Will dot-source `ExcelHelpers.ps1`.
- `TimeRange.ps1`.
- `OcrLocate.ps1`.
- `GfixLodDownload` real implementation (drives the `Get-GfixLogLines` stub in `ReplaceEvidence.ps1`).
- `DfSnap` real implementation.
- After `GfixLodDownload` lands: replace `Get-GfixLogLines` stub with grep against `work\log\` for recv/send log lines per `Correl_ID_S`. Reference old `Replace-GFIX.ps1` helpers (`Find-RecvLogFile`, `Find-SendLogFile`, `Extract-SystemOutBlock`).

## How to use this changelog

When iterating between browser (work) and IDE (home):

1. After making changes on either side, add an entry to this file under a new date heading describing what changed and why.
2. Sync the whole `VerifyTool` directory across.
3. The other side reads this file first to know what's new.

Suggested entry skeleton:

```markdown
## YYYY-MM-DD — short title

### Added / Changed / Fixed / Pending
- ...
```
