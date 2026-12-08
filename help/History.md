---
title: "urlCheck History"
author: "Jamal Mazrui"
---

# urlCheck History

## 8 December 2026, late morning -- Sources typed as they are

- **Source paths reads the same way in every Homer launch app.** Separate several sources with semicolons, or put one to a line, and type each as it is: a path with spaces needs no quotes, though quotes still work. A list separated by spaces, as older versions saved it, still works when every word is a source. A folder means its files, @ and a file names a list of sources, one to a line, and Browse local source writes its picks separated by semicolons. A domain is read as https://, and tried as https://www. and then http:// when it does not answer. wbu.org, which an older version saved, now becomes wbu.ngo, the World Blind Union's domain, with a note, instead of failing. A folder means the web pages in it, and a pattern its matches.

## 8 December 2026 -- Every default with one switch, and the version said at launch

- **Setup takes /defaults.** Run urlCheck_setup.exe /defaults and it does what pressing Enter on every screen would: it installs, runs each finish-page box that is ticked by default, launches urlCheck and logs the Results box. Add /verysilent to see no screens at all, or /nolaunch to install without starting urlCheck.
- **urlCheck says whether it is the latest version.** A few seconds after it opens, it says "F11 to elevate" when a newer release is on the web, and "Latest version" when it is the newest. Offline, it says nothing. The build now needs HomerDev 1.420.0, which has both.

## 22 November 2026 -- Every box decided before the last page

- **The installer checks what is installed before its last page,** in alphabetical order, while the progress bar still shows, so each box already says Install, Update or Reinstall when the page appears.
- **This needs HomerDev 1.273.0.**

## 18 November 2026 -- Updates are called updates

- **The installer calls an update an update.** It looked for the version already installed under its AppId with a doubled brace, which Inno writes with one, so it never found it and said "Installed" on the welcome page and in the Results box for every update. It now asks the kit's homerPriorVersion, which finds it.
- **This needs HomerDev 1.261.0.**

## 18 November 2026 -- Built with a kit that compiles

- **The output-directory question works with an older Homer.dll.** urlCheck 1.12 was built while the kit's C# did not compile, so it carries a Homer.dll without the kit's new question; it now asks the same question itself when Homer.dll lacks it.
- **This needs HomerDev 1.259.0.** Kit 1.258.0's Say.cs lost a quotation mark, so no C# app could build with it.

## 18 November 2026 -- One set of dialog keys, names and words across Homer

- **Shift+F1 and Control+Slash work in every message, as in every Homer dialog.** urlCheck's messages were Windows message boxes, which answer neither: the sign-in pause in front of Edge, the question that offers to make an output directory, and the problems found in the sources. Each is now an Lbc dialog, through the kit's LbcMessage, so What This Does and Where Am I work there too, Yes is Alt+Y and No is Alt+N, and Control+Enter and Escape answer as everywhere.
- **The Hotkeys page uses the suite's names and layout,** as DbDo, EdSharp and FileDir do: By Command Name, By Key, In Tab Order, Text Box Keys and Why These Keys. F11 is Elevate Version, Shift+F1 is What This Does, and Control+Slash, Where Am I, is listed for the first time.
- **A checkbox is marked, not ticked or checked,** in the installer, the guides, the tutorials and every message, as across Homer.
- **The standard controls and switches say the kit's words.** Browse local source, Choose output directory, Use configuration and View output directory take the kit's sentence, and -f, -u, -v, -d and -h have the same sentence in every app's help, -h included, which was argparse's own. These were aligned on 12 November, but the change never reached the repository.
- **This needs HomerDev 1.258.0.**

## 30 October 2026 -- more fixes from an audit by another AI

- **A conformance report that could not be written is in the Results.** The ACR was written after the Results box had closed, so a failure showed only in the log. It is now written first, a failure is said in the Results, and the exit code is 1. The page reports are kept.

## 30 October 2026 -- fixes from an audit by another AI

- **Your reviewed ACR is never lost to a failed save.** The workbook and document are saved beside the old ones first and then take their place, and the earlier ones are kept as ACR.previous.xlsx and ACR.previous.docx, so Result and Remarks you wrote can be recovered.

## 24 October 2026

- **The build uses the newest Homer kit it finds,** logging each one: your HomerDev variable, C:\HomerDev and the folders above. The variable named an older installed kit, which stopped BatCon's build.
- **The help names the log folder again,** %LOCALAPPDATA%\urlCheck\logs, as its acceptance check expects; the line went with the old --log switch.
- **The build honours the HomerDev environment variable,** and accepts a kit only where HomerDev.cs is too.

## 23 October 2026 -- the Homer launch dialog

- **The dialog is the one every Homer launch app shows,** built by the Homer kit's LaunchDialog (kit 1.89.0). It is in rows called bands, read left to right: Source paths and Browse local source; Authenticate credentials, Invisible browser and Main profile; Output directory and Choose output directory; Force replacements, Use configuration and View output directory; Default settings and Help; then OK and Cancel alone at the bottom right, as Microsoft's dialog guidance places them.
- **Insert+Tab names the Source paths box again, and the Output directory box is found again.** The kit put a band's label after the band, so the box had no name and Browse seemed to come first.
- **Control+Enter is OK and Escape is Cancel from any control, and F11 checks for a newer version from anywhere.** Help says so, and says where the logs are kept.
- **Logging is automatic.** The Log session checkbox and -l are gone; every line is in %LOCALAPPDATA%\urlCheck\logs\urlCheck-yyyyMMdd-HHmmss.log. The Guide button is gone too.
- **Every run ends with the Results box,** whose one OK button has the focus, so Enter, Space or Escape closes it; the output directory then opens if View output directory is checked, and urlCheck closes.
- **Switches match the dialog:** a long switch is a control's label and a short one its Alt letter, written with /, - or --, in any case. New: -d, --default-settings; --output-directory, --force-replacements, --invisible-browser, --authenticate-credentials; -v is now View output directory, so the version is --version alone. The older names still work.
- **urlCheck shows its work, in the kit's progress window,** LaunchProgress: "urlCheck, <status>" in its title, a Status box with the focus, the percentage done and time left ("2 of 5 done, 40%, about 3 min left"), Cancel (Escape) to stop after the current page, and speech only while urlCheck is the window in front. It had no progress window before.
- **Force replacements works as in every launch app:** unchecked, a source whose result is already there is skipped and kept, and the Results box says how many and how to replace them; checked, the work is done again and the old result kept until the new one is complete. Its tip is now the kit's standard one.
- **The build needs HomerDev 1.89.0 or later.**

## 14 October 2026 -- no folder claimed without evidence

- **A folder named for a page's title is claimed only when urlCheck's own results show it scanned that address.** A folder with no address record was adopted for any address: an audit put unrelated notes in such a folder, and urlCheck claimed it for a new address, skipped the scan, and trusted the claim from then on. Now such a folder is left as it is and the next free name used, unless its own results.json names the address (from a second audit by another AI).
- **Setting old reports aside is recorded before the first file moves,** and a move that fails puts back what had moved. Tested on the real code: an unrelated folder left unclaimed, a migrated one adopted on evidence, and a failure on the second of two moves leaving both reports in place.

## 14 October 2026 -- the draft report claims no conformance it has not seen

- **A criterion is never marked Supports by automated checks alone.** The draft conformance report marked a criterion Supports when every automated check on it passed, or when the page held nothing the rules apply to. But automated checks find failures; they cannot prove a criterion is met -- a keyboard trap or a missing step in a task passes every automated rule. Such a criterion is now Not Evaluated, with a second line saying what the checks found, and Supports is left to a reviewer, in the Result column. ACR.docx says so at the head of its summary, counts how many criteria passed every automated check and still need a person's review, and lists under Criteria Requiring Attention only those where the checks found a failure or could not finish, so real failures are not buried. Both glossaries and the guide say the same. Tested by generating a real ACR.docx for a page with one failure and every other check passing: it marks no criterion Supports and lists the one failure for attention (from an audit by another AI).
## 14 October 2026 -- the guide describes the program as it now is

- **The guide's account of page folders was out of date, and is corrected.** It said a page's folder was found by its title and that --force emptied it; since the change of 14 October, a page is known by its address, a second page with the same title gets "Title (2)", and a forced scan sets the earlier reports aside until it succeeds. The guide now says so, and lists urlCheck-source.txt among each folder's files. Long sentences in the Output and conformance-report sections were also split, so the guide reads at grade 8.7, down from 10.1, with every term kept.

## 14 October 2026 -- contents lists, and plainer guides

- **Every help page has a contents list.** The build ran Pandoc without --toc, so a long guide had no list of its sections. Pages are now built with one, and a page that lacks one is built again once to gain it.

## 14 October 2026 -- the announcement in plainer words

- **Announce.md now reads at grade 7.6, down from 9.4,** inside the ninth-grade target for documents shared publicly. Long sentences were split and dense phrases put plainly; every fact, key and link is kept, and first-person passages keep their author's own words. The section about the companion tools reads the same in each announcement that carries it, with the tools' hotkeys in alphabetical order.

## 14 October 2026 -- the newest Pandoc for the help pages

- **The help pages are made by the newest Pandoc, not the first on the PATH.** The build took the first pandoc on the PATH, which was Pandoc 2.19 in C:\bin, while Pandoc 3.12.1 was installed in Program Files. It now asks the kit's newest.ps1, as the kit's app template has done since kit 1.56.0, and the log names every copy found and its version.

## 14 October 2026 -- each page known by its address

- **Two pages with one title no longer share a folder.** The folder was named for the page's title alone, so a second page with the same title was skipped, or with --force replaced the first one's reports, and a page whose title changed got a second folder. Each folder now holds urlCheck-source.txt, naming the address it is for: a page's folder is the one whose record names its address, whatever it is called, and otherwise the first of "Title", "Title (2)" and so on that is free. Folders keep readable names. A folder from before this, with no record, is adopted by the first page that uses it and recorded at once (from an audit by another AI).
- **A forced scan that fails keeps the last good reports.** --force deleted the earlier reports before the new scan began; they are now moved aside, put back if the scan does not finish, and removed only once it does. Files you added to the folder are never touched.

## 14 October 2026 -- started as you

- **Setup starts urlCheck as you,** not with the installer's administrator rights (from an audit by another AI).

## 11 October 2026 -- from an audit and a report

- **The dialog offers sources to start with**, as urlFido's does: the major organizations of and for blind people, acb.org, afb.org, nfb.org and wbu.ngo, fill an empty Source field, and Default settings restores them rather than emptying it. The command line is unchanged.
- **A path you type is understood.** Any existing file given as the source was read as a list of urls, so a local web page had each line of its HTML treated as a url; and a path to nothing, or to a folder, was tried as a web address. A file with a web page's extension (.htm, .html and the like) is now one page to scan; a .txt or other file is still a list; a page and urls can be mixed; and a path that does not exist, or names a folder, gets a plain message saying what was typed.
- **Launch after setup works on a first install.** The installer's Launch box writes a marker file into %LOCALAPPDATA%\\<App>\\logs, but on a first install that folder did not exist yet -- it was made later, when setup kept its log -- so the marker could not be written, and the program did not start after setup. The marker line now makes the folder first. Found by an audit of bookFido by another AI, and fixed in every Homer installer.

## 9 October 2026 -- spoken tutorials

**Ten spoken walks, in the Homer pattern of ten.** Walk 0 is an overview and table of contents; 1, the user interface, each control shown as the screen reader speaks it; 2, installing; 3 to 8, tasks around concrete wants -- checking one page, the workbook and its screenshots, a list of pages, pages behind a sign in, a draft conformance report, and the command line; and 9, the conclusion, with a glossary in two voices and every way to get help. Each task walk is predicted at three minutes or more by the kit's measured model, and every key and feature it teaches was checked against this guide. The build speaks them; the installer ships them and their audio; the repository carries both.

## 8 October 2026 -- an audit by another AI

ChatGPT audited urlCheck and reported 34 findings. Checked against the code, these held and are fixed:

- **The ACR reads every scanned page again.** results.json was written with a byte order mark, and the ACR builder's JSON reader refused it -- "Unexpected UTF-8 BOM" -- so every page was skipped. JSON is now written without the mark, as its standard requires, and files already written with one are read too.
- **No pages found never empties an ACR.** A blank template replaced an existing ACR and all its page sheets; now the existing one is kept, and the log says why. A blank template is still made when there is no ACR yet.
- **--force deletes only what urlCheck wrote.** Every file in a page's folder was deleted, your own notes included; now only urlCheck's outputs go, and anything else is kept and logged.
- **Other programs' temporary folders are left alone.** Every _MEI folder was removed, though every program built with PyInstaller uses that name, and a running one could lose files. Each run now marks its own folder, and only urlCheck's folders whose run has ended are removed.
- **Page text never becomes a spreadsheet formula.** A page titled =1+1 became a live formula in the report; text from the web is now stored as text, and only the ACR's own links to WCAG's quick reference stay formulas.
- **Not measured is not zero.** A page whose saved source was missing showed a failure rate of 0.0%, a perfect score; it now shows as not measured, and counts in neither total of the aggregate.
- **Kit tools** updated from HomerDev 1.63.3: push stops on a stale whitelist and reports a failed commit as one.

Left for later, as larger changes: an identity for each scan beyond its page title, so two pages titled Home never share a folder; a completion record, so an interrupted scan is not taken for a finished one; keeping automated results apart from criterion-level conformance and from uncovered pages; and a total scan deadline. The failure rate stays a percent of page source as before, its long-standing definition, which the report explains beside it.

## Version 1.12.3 (September 2026)

- **Built from the kit's exec\\Python.** The Homer modules urlCheck uses are imported by their own names -- `import inix, lbcnet, log, paths` -- from the kit's exec\\Python folder, where they moved from the homer package.
- **Setup.** The Results box at the end of setup is titled "urlCheck Setup Results", and the finish page uses the Homer wording: the verb first, no "recommended", and "Launch urlCheck (desktop hotkey ...)".
- **Built with HomerDev 1.43.19.** The build refreshes the kit's tools under their current names, and the ones that call each other now find each other; `scripts\tidy`, `scripts\check` and `scripts\release` carry the day's fixes, among them a release that publishes a draft and confirms it is GitHub's latest.
- The acceptance check that the installer ships the guide looked for a line the installer never had -- it ships every document in help with one "help\*.htm" line -- and wrote its backslash singly, which findstr reads as an escape. It looks for that line now, with the backslash doubled.
- **The dialog is built with the Homer Lbc classes**, like every Homer dialog: it is the same C# `LbcDialog` urlFido, bookFido, extCheck and 2htm use, loaded from the kit's `Homer.dll`. The fields, checkboxes and their access keys are unchanged. New with Lbc: Control+Enter is OK from any control, Shift+F1 says a field's tip, F7 lists the controls, the text fields have the Lbc editing keys, and Help lists every field with its tip and ends with the version check. A **Guide** button (Alt+G) opens the full guide and returns to the dialog.
- Long results after a run are shown in an Lbc dialog with one read-only text field, starting at the top.
- Needs HomerDev 1.43.6, which builds `Homer.dll`.

## Version 1.12.2 (September 2026)

- **The desktop hotkey is now Alt+Control+Shift+U.** `urlFido`, the companion tool used more often, keeps Alt+Control+U. With both installed, the two desktop shortcuts had one hotkey between them, and Windows gave it to whichever was made last.
- Needs HomerDev 1.43.2.

## Version 1.12.1 (September 2026)

- **The installer follows the Homer pattern whole.** It includes the kit's component table, notes which finish-page boxes were ticked when Finish is pressed, shows the Results box, and only then starts `urlCheck`, with its dialog and saved settings as the desktop shortcut starts it. urlCheck installs no components of its own, so the finish page still offers Launch (checked) and Open the user guide (unchecked).
- **The build fixes the capitals git remembers.** Windows' git keeps a file's old capitals after the disk changes them, so `README.md` and `license.htm` are renamed with `git mv` wherever git still tracks the old spelling.
- Needs HomerDev 1.43.1.

## Version 1.12.0 (September 2026)

### What's new

- **Built on the Homer Development Kit.** `urlCheck` now uses the kit's shared Python modules (`homer.elevate`, `homer.inix`, `homer.log`, `homer.paths`) and follows the Homer layout: the program in `exec`, the documents in `help`, one log per run in `logs`.
- **F11 checks for a newer version.** In the dialog, F11 asks GitHub for the latest release. Yes is the default when a newer version exists and No when this one is current; Yes downloads `urlCheck_setup.exe` and starts it.
- **A session log, always.** Every run writes `%LOCALAPPDATA%\urlCheck\logs\urlCheck-yyyyMMdd-HHmmss.log` with the environment, every setting, every page and any traceback; the 30 newest are kept. `-l` (Log session) still also writes `urlCheck.log` in the output folder. Errors that end a run are recorded with their traceback even when nothing else caught them, and the console names the log.
- **Settings file.** Use configuration now reads and writes `%LOCALAPPDATA%\urlCheck\configs\urlCheck.inix`, a `[Settings]` section with readable names such as `ViewOutput=Yes`, keeping any comment a person adds. An old `urlCheck.ini` is read when no `.inix` exists and removed when the new file is first saved.
- **Field names spoken once.** The Source urls and Output folder fields no longer set an accessible name that repeats their labels. Each label now comes just before its field in tab order, which is how WinForms names the field, so a screen reader says the name once. (Version 1.10.0 had added the repeated names; they are replaced, not just removed.)
- **Documents.** The ReadMe is a quick start; the full guide is `help\urlCheck.md` and `.htm`, and Help opens it. New `Developer`, `Hotkeys` and this `History`; `Announce` describes the current release. The command-line options and the ACR formulas are lists rather than tables.
- **Version from one place.** The version lives in `version.txt`, which the build steps and writes into the program; no version number is typed into the source or the installer script.

### Installer

- The program installs to `exec`, and the documents other than ReadMe and License to `help`. Files left at the top by earlier installers are removed.
- The finish page offers Launch (checked) and Open the user guide (unchecked). A results box says what was installed and where the logs are, and `urlCheck` starts only after that box is closed.
- A reinstall no longer asks for the folder; it goes where the last one went.
- The installer keeps its own log with the program's, and the uninstaller removes the logs and saved settings.

### For developers

- `buildUrlCheck.cmd` is the kit's Python build template: kit version check, `version.txt` seeded and stepped, `.venv`, PyInstaller output to `exec` and scratch to `work`, the kit's tools refreshed into `scripts`, documents converted, the Homer encoding applied, and every `help` file checked against the installer. It logs every command and exit code to `logs`.
- `RepoFiles.txt` and `LocalFiles.txt` decide what git carries. Built programs, the PyInstaller `build` folder and the setup program are no longer in the repository.
- `CamelType_Python.md` moved to the kit, as `C:\HomerDev\help\CamelType_Python.md`.

## Version 1.11.0

### What's new

- **Accessibility Conformance Report (`ACR.xlsx` and `ACR.docx`).** At the end of every run, urlCheck writes a draft Accessibility Conformance Report to the parent output folder, in two complementary formats: a structured workbook with one row per WCAG 2.2 success criterion (all 86 across Levels A, AA, and AAA — the obsolete 4.1.1 Parsing is omitted), and a narrative DOCX summarizing the overall picture. Both files map axe-core results to standard VPAT 2.5 terminology (Supports, Partially Supports, Does Not Support, Not Applicable, Not Evaluated). Criterion cells link to the W3C WCAG 2.2 Quick Reference. The workbook also has per-page diagnostic sheets and a Glossary sheet with key terms and external resources.
- **Conformance cell with page navigation.** The Conformance column on Sheet 1 is multi-line. Line 1 is the verdict; subsequent lines list page sheet names where the criterion was not supported (under "Not supported:") and where it could not be evaluated (under "Not evaluated:"). Only line 1 is visible by default. The user expands the row to see the page lists, then clicks a sheet tab to dig into per-page diagnostics.
- **Remarks column with axe-context labeling.** The user-editable Remarks column (formerly "Notes" — renamed to align with VPAT 2.5 "Remarks and Explanations" convention) auto-populates its first line with `Axe: fail N, pass N, incomplete N, inapplicable N` so the user has axe-context counts at a glance, while the column itself supports the user's own ACR-context remarks below.
- **Calc precedence and rollup logic.** Per-page Calc applies in this order: any-fail-with-any-pass → "partial"; any-fail-with-no-pass → "fail"; any-incomplete with no fail or pass → "manual"; any-pass with no fail or incomplete → "pass"; only-inapplicable → "na"; no axe coverage → "unknown". Across pages, the rollup uses worst-result-wins: any page failing a criterion plus any page passing it produces "Partially Supports". Counts are by node instance (one DOM element flagged), not distinct rule, summed across all included pages.
- **ACR-conformance mapping per ITI guidance.** Calc values map to VPAT 2.5 ACR terms: pass and na both become "Supports" (the criterion is satisfied vacuously when no relevant content exists, per WCAG 2.0 Understanding Conformance and ITI VPAT guidance); partial → "Partially Supports"; fail → "Does Not Support"; manual and unknown → "Not Evaluated". Note: VPAT 2.5 reserves "Not Evaluated" for AAA criteria, but urlCheck uses it more broadly because the output is a draft ACR — the user is expected to perform manual checks (listed in the Manual column) and refine the Result column before publishing.
- **Source-of-truth flag.** With `--force`, the ACR workbook is built strictly from the URLs scanned in the current session. Without `--force`, the workbook is built from every subfolder under the parent output folder that contains a `results.json` file — your accumulated scan history. The user curates the report by deleting subfolders to exclude their pages.
- **User-edit preservation.** The user-editable Result and Remarks columns on the rollup sheet survive regeneration: edits typed in one run are read back and re-applied (matched by criterion id) when the workbook is regenerated on subsequent runs.
- **Manual-test instructions for all 86 criteria.** Each WCAG 2.2 success criterion has a 4–5-step manual-test guide bundled into urlCheck, written in second-person imperative voice. Tests for Level A and AA criteria are based on Jamal Mazrui's published `WCAG_Manual_Tests.csv`; tests for Level AAA criteria were authored fresh for this release using W3C's Understanding WCAG 2.2 documents and the author's *WCAG in a Book* as the canonical content sources.
- **Spreadsheet formatting harmonized.** Both `report.xlsx` and the new `ACR.xlsx` use a consistent style: data-driven column widths capped at 50 characters with `wrap_text` enabled on overflow columns; vertical-align top; bold first row with white-on-blue fill; frozen header row; and `Title<NN>`-style named cells on each data region's column-header so screen readers announce both the column header and the row label during navigation. The Glossary sheet's multi-section layout names each section's "Term" header cell separately.
- **Log file appends by default.** The `urlCheck.log` is now opened in append mode by default, so accumulated diagnostic history across runs is preserved. Combine with `--force` (or check **Force replacements**) to replace the prior log instead. Sessions are visually separated by a blank line in append mode. The log file is written into the same folder where ACR.xlsx is written, so the user can find both side by side.
- **Logger consolidation and pre-open buffering.** Diagnostic messages emitted before the output folder is finalized are now captured in an in-memory buffer and flushed to the log file as soon as `logger.open()` is called with the resolved path. There is now a single `logger.open()` call site late in `main()`, so the log file always lands in the same folder as `ACR.xlsx` regardless of whether the output folder came from the command line, a saved configuration, or the GUI dialog. This fixes a regression where `urlCheck.log` did not appear when GUI mode was used in combination with `-l` or with a saved logging preference.
- **Accessibility failure rate.** Each per-page report (`report.htm`, `report.xlsx`) and the narrative `ACR.docx` now include a single-number summary of how well the page is doing on automated accessibility checks: `100000 × impact-weighted instance count / page bytes`, where impact weights are minor 1, moderate 2, serious 3, critical 4. The constant `100000` is tuned so the result reads naturally as a percent: typical pages land below 100%, with most well under that, while a heavily problematic page can exceed 100%. The aggregate rate for a page set is computed as sum-of-numerators over sum-of-denominators (size-weighted). Lower is better. The metric is intended to be tracked over time as the page owner remediates issues.
- **ACR.docx metadata header.** The narrative DOCX now displays the run start time, the testing engine version (axe-core), the number of pages analyzed, and the aggregate accessibility failure rate, in addition to the existing program-version line.
- **Per-violation element screenshots.** For every rule violation found by axe, urlCheck attempts to capture an element-level screenshot using axe's CSS selector. Successful captures are saved to a `violations/` subfolder as `image-001.png`, `image-002.png`, etc. The Results sheet of `report.xlsx` has a new **Image** column whose cells are clickable hyperlinks to the relative paths; clicking a cell opens the PNG in the OS default image viewer. The hyperlinks are relative, so the page subfolder can be moved, zipped, or shared freely. Where axe's selector cannot be resolved (shadow DOM, hidden elements, multiple matches, etc.), urlCheck silently skips that node — the corresponding row's Image cell is empty, and the user can still find the element using the CSS selector in the Path column.

## Version 1.10.0

### What's new

- **Edge browser handling.** urlCheck drives the system-installed Microsoft Edge through Playwright's `channel="msedge"` mechanism. The build script no longer runs `playwright install msedge`, which was actively harmful: on a Windows machine where Edge is already installed (the universal case), Playwright errors with "msedge is already installed on the system" and would fail the build. Edge ships in-box with Windows 10 and 11.
- **Friendly Edge error.** If the rare situation occurs where Playwright cannot find Edge (Edge removed by the user, unusual configuration), urlCheck now surfaces a friendly message pointing at https://www.microsoft.com/edge instead of a Python traceback.
- **64-bit build guard.** `buildUrlCheck.cmd` verifies the selected Python interpreter is 64-bit before invoking PyInstaller. A 32-bit Python is rejected with a clear error so the produced `urlCheck.exe` is consistently 64-bit.
- **Skip-or-overwrite output behavior, consistent with extCheck and 2htm.** When a per-page output folder with the same sanitized page title already exists, urlCheck now skips that url by default rather than auto-suffixing a new folder. With `--force` (or the Force replacements checkbox in the dialog), the existing folder is emptied and a fresh scan is written into it. The skip decision is made right after the page title is read, before the expensive accessibility scan, so re-running urlCheck on a long url list is cheap when most pages have already been scanned. Note: this is a behavior change from prior versions, which used auto-suffixed folder names like `My Page-001`.
- **Force replacements checkbox in the GUI dialog.** Matches the corresponding checkbox in extCheck and 2htm.
- **Picker initial folder.** The Browse source and Choose output buttons now open at the folder derived from the text-field value when that value points to an existing path (whether the user just typed it or it was loaded from a saved configuration), and at the user's Documents folder otherwise. The folder picker honors the initial path via a BFFCALLBACK that posts BFFM_SETSELECTION on BFFM_INITIALIZED — the previous version was unable to honor an initial path with the classic SHBrowseForFolder style.
- **Friendlier source-field parsing.** When you supply a single URL list file whose path contains spaces, you no longer need to put quotes around it. urlCheck tests the entire trimmed source field as a path first; only when it is not an existing file does it fall back to space-tokenization (treating the tokens as urls or domains). Quotes are only required when supplying multiple specs and at least one contains a space.
- **Source field accessibility.** The Source urls and Output folder text boxes now have explicit `AccessibleName` properties so JAWS and NVDA reliably announce each field by its label when focus moves to it, regardless of label-textbox visual layout.
- **Cleaner result messages.** The result dialog in GUI mode and the matching console output in CLI mode now show only what the user needs: per-url status and the structured summary. Diagnostic writes no longer carry an `[ERROR]` prefix; the level data is recorded in the log file when `-l` is given. The no-source-given path simply prints `No urls to scan.` rather than a program-name-and-usage description.
- **Output-folder create prompt.** If you press OK with an output folder that does not yet exist, urlCheck asks "Create [path]?" with default Yes. Choosing No keeps the dialog open with focus on the output field.
- **Source label and lowercase "url".** The dialog field label is now **Source urls** (was Source files), and "url" is rendered lowercase throughout the help text, error messages, and documentation. The exception is camelCase identifiers like `urlCheck` and `getNormalizedUrl` where the casing is structural.
- **Invisible mode label.** The Invisible checkbox in the dialog is labeled "Invisible mode" (mnemonic on the I).
- **Authenticate credentials.** New `-a` / `--authenticate` parameter (and matching **&Authenticate credentials** dialog checkbox). When active, urlCheck pauses after each newly-encountered **registrable domain** loads -- the first time it sees a given site in this run -- and prompts the user to authenticate (sign in, accept cookies, dismiss popups, complete 2FA) and press Enter (CLI) or click OK (GUI) to resume. Subdomains collapse to the registrable domain (so `m.facebook.com`, `www.facebook.com`, and `accounts.facebook.com` all share one prompt under `facebook.com`); a small set of public 2-level suffixes is recognized so `bbc.co.uk` is not collapsed to `co.uk`. `file://` and `about:` urls never prompt. The CLI prompt is `"Authenticate credentials, if needed, to show the page. To resume automation, press Enter:"`; the GUI uses a top-most owned MessageBox so the dialog appears on top of the Edge browser window. After confirmation, urlCheck waits for the page to settle (load event + networkidle + 4-second extra delay specific to `-a` runs) before running the accessibility scan, since post-auth SPA UIs (Facebook feed, WhatsApp main panel, Slack workspace) render their main content asynchronously after networkidle fires; urlCheck also swaps to the most-recently-active page in the browser context so OAuth/SSO popup and redirect flows are handled correctly. By default, urlCheck launches Edge with a fresh **temporary** profile (your real Edge profile is not exposed to the scanned site) and disconnects Playwright's automation channel from Edge during the user-interaction pause -- via Playwright's documented `chromium.connect_over_cdp` API, attaching to msedge.exe launched as a subprocess with `--remote-debugging-port=0 --user-data-dir=<temp>`. The disconnect/reconnect pattern improves the chance of success against sites that detect active automation (WhatsApp Web is a notable example). To use your real Edge profile instead, see the new **Main profile** option below. If both `--authenticate` and `--invisible` are set (CLI) or both checkboxes are checked (GUI), urlCheck overrides `--invisible` at run time and launches with a visible browser (an auth prompt needs a visible window); the override is logged. Suppresses Playwright's `--enable-automation` switch (so the 'controlled by automated test software' infobar does not appear), enables Chromium's sandbox (so the 'unsupported flag: --no-sandbox' warning does not appear), and overrides `navigator.webdriver` to undefined via a context init script. The setting is persisted by `Use configuration` and shown in the log header.
- **Main profile.** New `-m` / `--main-profile` parameter (and matching **&Main profile** dialog checkbox). When set, urlCheck launches Edge with your real (default) Edge user profile at `%LOCALAPPDATA%\Microsoft\Edge\User Data` so saved logins, cookies, and session state are available to the scanned page -- if you are already signed into a site in your normal Edge, you remain signed in inside urlCheck's Edge session. Without `-m`, urlCheck uses a fresh ephemeral temporary profile so the scan is anonymous and your real profile is not exposed to the scanned site. Independent of `-a`: `-m` alone uses the real profile with no auth prompts (useful for scanning sites you are already signed into, fully unattended); `-m -a` uses the real profile WITH auth prompts (useful when partial sign-in needs interactive completion); `-a` alone uses a temporary profile WITH auth prompts and the disconnect pattern (the strongest anti-detection mode). Whenever `-m` is set, urlCheck checks for a running `msedge.exe` process and refuses to proceed: the CLI exits with a friendly message asking the user to close all Edge windows; the GUI shows a dialog explaining why it cannot proceed and returns focus to where it was so the user can close Edge and submit the dialog again without restarting urlCheck. Edge cannot share a profile across two processes. With `-m -a`, the disconnect/reconnect pattern is NOT used (Chrome 136+ refuses `--remote-debugging-port` against the default user-data-dir for security); the auth prompt fires while Playwright remains attached. The setting is persisted by `Use configuration` and shown in the log header.
- **Structured results summary.** The per-url run is now summarized in three sections — `Scanned N url(s):`, `Failed to scan N url(s):`, and `Skipped N url(s). Check "Force replacements" to overwrite.` — each shown only when its count is non-zero, with singular "url" / plural "urls" inflection. Failed entries include a short reason after the url when one is available (`https://example.com: Timeout`); the full traceback goes to the log when `-l` is on.
- **CLI vs GUI output styles.** In CLI mode the URLs print inline as the loop runs — natural progress feedback for the console user. In GUI mode the loop is silent on stdout (urlCheck has no per-page status form), and the structured summary is the final dialog. The structured summary is printed in both modes, but the per-url lists are suppressed in CLI mode (they would just repeat what already scrolled by).
- **No implicit error files.** Earlier versions wrote an `error.txt` and a fallback `untitled-page` folder when a scan crashed unexpectedly. urlCheck now creates files only when the user explicitly asks for them. Errors are surfaced to the console (always) and to `urlCheck.log` when `-l` is on. If you run without `-l` and want full tracebacks for any errors, the run summary reminds you to add `-l` next time.
- **Log header.** When `-l` (Log session) is enabled, the log file now begins with a clean header before the timestamped processing notifications: program name and version, a friendly run timestamp (`Run on May 1, 2026 at 2:30 PM`), and a `Parameters:` block listing each setting with both explicit and defaulted values resolved (Source urls, Output folder, Force replacements, Invisible mode, View output, Use configuration, Log session, GUI mode, Working folder, Command line). The header is followed by the normal timestamped log entries.
- **Camel Type coding standard.** All variable names follow the project's Camel Type style. The `o` prefix is reserved for COM objects only; non-COM objects use the lowercase class name as their prefix. Examples: `oPath` → `path`, `oResponse` → `response`, `oDlg` → `dialog`, `oError` → `ex`. urlCheck does not use COM, so it has no remaining `o`-prefixed variables.
- **Cross-program naming.** Identifier names for shared concepts now match across the three companion tools (urlCheck, extCheck, 2htm). The program-name and version constants are `sProgramName` and `sProgramVersion`; the config and log filename constants are `sConfigDirName`, `sConfigFileName`, `sLogFileName`; the source and output-folder variables are `sSource` and `sOutputDir`; the GUI layout constants are all `iLayout*` (left, right, top, gap, rowGap, labelWidth, buttonWidth, buttonHeight, textHeight, formWidth). The `logger` class now has the same surface in all three programs: `open`, `close`, `info`, `warn`, `error`, `debug`.

### Technical notes

- The icon is embedded in `urlCheck.exe` at build time via PyInstaller's `--icon` flag (multi-resolution: 16, 24, 32, 48, 64, 128, 256). Shortcuts inherit the icon.
- Two ctypes Structure class definitions (`ProcessEntry32` and `BrowseInfoW`) were renamed from their old `o`-prefixed forms to follow Python's PascalCase class-naming convention.
- The build script (`buildUrlCheck.cmd`) writes `urlCheck.exe` to the current working folder rather than a `dist\` subfolder, and it no longer copies `urlCheck.cmd` or `urlCheck.ico` aside (those files already live in the working folder next to `urlCheck.iss`). PyInstaller's intermediate work files are stashed in a `build\` subfolder out of the way; the auto-generated `urlCheck.spec` is removed after a successful build. The script uses no forward `call :label`; it ships with CRLF line endings as defense-in-depth.

### Installer (`urlCheck_setup.exe`)

- 64-bit only.
- Prompts for the installation folder on every run (default: `C:\Program Files\urlCheck`). The folder page is now explicitly enabled (`DisableDirPage=no` in the .iss); previously it was at the Inno Setup default of `auto`, which silently skipped the page on reinstalls of the same `AppId`. The previous folder is pre-filled, so on a reinstall the user just presses Next to keep the same path.
- Includes a brief MIT-license summary on the welcome page.
- Installs only HTML versions of the documentation (`ReadMe.htm`, `Announce.htm`, `License.htm`); the Markdown counterparts and source/build/installer scripts live in the GitHub repository.
- The "Launch urlCheck now" checkbox on the final page reminds the user that the desktop hotkey is Alt+Ctrl+U.
