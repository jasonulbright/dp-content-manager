# Changelog

## [Unreleased]

### Fixed

- Never remove or change the capture lock of another owner.
- Stop a guide capture that loses its lock, and keep other files.
- Clean up without an error when the capture lock file is removed.
- Keep app run output out of the guard tests.
- Remove test stubs correctly in Windows PowerShell 5.1.
- Load the WPF types that the theme helper test needs.

## [2026.12.24.0036] - 2026-12-24

## 5 fixes for CSV export and the restart from a folder with a space

### Changed

- Put a quote before a CSV cell that starts like a formula.
- Replace the CSV file in one step, so an interrupted export keeps the old file.

### Fixed

- Restart the tool correctly when its folder name has a space.
- Keep a lone minus or plus sign in a CSV cell without a quote.
- Show only the write error when a CSV export path has an illegal character.

## [2026.12.19.0035] - 2026-12-19

## Status filter entries and dialog names use Title Case

### Changed

- Write status filter entries, save dialog file types and bulk dialog names in Title Case.
- Update the guide images.
- Update the shared library.

## [2026.12.13.0034] - 2026-12-13

## Selecting an application without content clears the status grid

### Fixed

- Show an empty status grid for a selected application without content.

### Changed

- Retake the guide images with the current application.

## [2026.12.12.0033] - 2026-12-12

## 1 change: an updated shared library

### Changed

- Update the shared library copy. It can give the text of an error code.

## [2026.12.12.0032] - 2026-12-12

## 6 tooltips reworded in DP Content Manager

### Changed

- Reword 6 tooltips so every tool says the same thing in the same words.
- Say "dialog" in the tips of dialog buttons.
- Add tooltips to controls that had none.

## [2026.12.07.0031] - 2026-12-07

## 0 internal references left in the lexicon copy

### Changed

- Remove internal references from the lexicon copy.
- Load the shared library under a portable PowerShell 7.

## [2026.12.07.0030] - 2026-12-07

## Drops 6 more secret names when site data is copied

### Changed

- Drop six more secret names from the shared site file copy.

## [2026.12.05.0029] - 2026-12-05

## 9 fixes: the connection works with a site saved twice

### Fixed

- Connect when the ConfigMgr console saved one site twice.
- Keep a drive for the other form of the server name only when confirmed.
- Name the site server in the connection log line.
- Refuse a connection to another site than the one asked for.
- Reconnect when the site drive names another server than the provider.
- Write the shared site file from one process at a time.
- Report a save that could not update the shared site file.
- Retry old site data after a conflict, and keep files already copied.
- Write a warning to the log when settings are not saved completely.

## [2026.12.01.0028] - 2026-12-01

## 5 changes: bulk content operations off the window thread

### Changed

- Run redistribute, remove and validate in the background.
- Stop bulk operations at Cancel before the next operation.
- Show in the Result column what ran and what did not.
- Make no site connection on the window thread after Refresh.

### Fixed

- End the background session thread so the process no longer crashes on exit.

## [2026.11.22.0027] - 2026-11-22

## 2 stores per site: site settings and reports

### Changed

- Keep reports and site settings per site under the data folder.

## [2026.11.22.0026] - 2026-11-22

## 1 column fixed: Last Status shows the date

### Fixed

- Show the date in the Last Status column of the per-DP grid.
- Leave stray tooltips out of guide capture images.
- Name the guide capture lab folder neutrally.

### Fixed

- Show the date of the last status in the Last Status column of the content grid. The column was empty for every row.

## [2026.11.20.0025] - 2026-11-20

## 5 changes: ConfigMgr wording, console-missing message

### Changed

- Use ConfigMgr terms in window text, messages and guide.
- Tell users to select a button in the status line, preview dialog and log.
- Show a clearer message when the Configuration Manager console is not installed.

### Added

- Add tooltips to buttons and fields.

### Fixed

- Stop only the processes the guide capture tool started.

## [2026.11.18.0024] - 2026-11-18

## 12 changes: content reads with retry and notes, Cancel, 1080p layout

### Changed

- Retake all 27 guide images and the README image at the maximized 1080p work area.
- Compact the layout for a 1080p work area: 36 px sidebar, 26 px controls, 24 px rows.
- Open maximized on first start and share free height between grid and detail pane.
- Make the guide capture maximize the window, sample contrast and layout, and list its images.
- Drop the stale inactive title bar note from the test plan.

### Added

- Add density, vacant area and guide image tests for the 1080p layout.
- Add a Cancel button to the progress overlay of the load: it stops the running read without blocking the window, drops the background runspace and leaves the data of the last load as it was.

### Fixed

- Draw grid column headers in the case of their text (Title Case), not in capitals. A window test reads the drawn header text of every view in both themes.
- Add a guard that every button of the vendored SuiteCommon dialogs takes ThemedButtonStyle, and vendor the dialogs that do.
- Vendor SuiteCommon with the atomic settings save: the settings file is written to a temp file and replaced in one step, so a failed write cannot leave it truncated.
- Capture tool lock follows D-16: the lock text is owner|pid|start, a lock is stale only after 30 minutes with no running owner process, a live owner lock is never removed, a removed lock is reported, and the holder refreshes it.
- Read every content type with an error that is not silent: a transient fault is retried, a type that fails for good gives one note and the other types still load (the Applications, driver package and package reads use the fast form of the cmdlet); the content list no longer grows by array copy.

## [2026.11.15.0023] - 2026-11-15

## 3 disabled controls now dim

### Changed

- Treat disabled controls as exempt from 4.5:1 text contrast and require them to look dimmed.
- Dim the disabled filter boxes, status filter and detail box by half opacity.

## [2026.11.15.0022] - 2026-11-15

## 27 guide images retaken with blue pressed buttons and the light blue inactive title bar

### Fixed

- Keep pressed accent buttons blue and neutral buttons gray in both themes.
- Show the inactive light title bar in light blue with dark caption text.
- Close the windows a window test leaves open, also after a failed check.
- Make the guide capture take the lab lock and keep C:\guide in place.

### Added

- Add Sync-ReadmeImages.ps1 and a guard test for the README images.
- Add window tests for dialog body colors, title bar text and button states of a dialog.
- Add a headless guard for the button templates and for window cleanup in tests.

### Changed

- Map the README image to the capture and retake all guide images.
- Sync SuiteCommon for the shared button templates, title bar colors and window helpers.

## [2026.11.14.0021] - 2026-11-14

## 27 guide images retaken with 1 px dialog button borders

### Added

- Add window tests for button states and window chrome in both themes.
- Add a Title Case check for XAML titles, headers, button texts and dialog titles.

### Fixed

- Show the pressed toolbar buttons with 4.5:1 text contrast in the dark theme.
- Give the accent button of the Options and bulk dialogs a thin gray border.

### Changed

- Sync the vendored SuiteCommon for the shared window test helpers.
- Sync SuiteCommon for the 1 px dialog button borders and retake all 27 guide images.

## [2026.11.14.0020] - 2026-11-14

## 1 px gray border on every button in both themes

### Changed

- Retake the guide images with the 1 px gray button borders.

### Fixed

- Show button borders at 1 px in gray, not in the text color.
- Add guards for button styles, muted text brushes and the dialog theme call.
- Make PowerShell sources and the files they read plain ASCII, with an encoding guard.

## [2026.11.14.0019] - 2026-11-14

## 4.5:1 contrast for the inactive title bar in both themes

### Changed

- Show inactive title bar text in white at 4.5:1 contrast or more in both themes.
- Use shared border and disabled-text styles for text boxes, combo boxes and grid headers.
- Show test windows at 80,80 when SUITE_VISIBLE_WINDOWS is 1, for visible runs.

## [2026.11.13.0018] - 2026-11-13

## 1 footer style for the status text and the site text

### Added

- Show the site code and the SMS Provider in the footer as one text, for example `Site MCM`, a middle dot, and `cm01.contoso.com`. The footer shows `Site not set` while a value is empty. Select the text to open Options.
- Add a guard test for the footer: one status element, no font setting on it, the footer calls, and no editable site field outside Options.

### Changed

- Replace the bold 14 pt site code and SMS Provider titles and the 12 pt site code in the footer with the one footer style of SuiteCommon. The status text no longer sets its own font size.
- Refresh the vendored SuiteCommon library to release 2026.11.13.0082.
- Retake the user guide images and the README screenshot.

### Fixed

- Show page headers, status and About text in the normal weight, not bold.
- Add a guard test that fails when text other than a field title is bold.

## [2026.11.12.0017] - 2026-11-12

## 7 window and guide fixes that make the buttons and fields consistent

### Fixed

- Show white text on blue buttons in light mode.
- Show a short message, not raw exception text, when an action fails.
- Raise the dark-mode button border contrast to 3:1.

### Changed

- Use one shared themed style for every button.
- Show the field titles of site code and provider in bold 14 pt, with normal values.

### Added

- Add guard tests for the button style, the contrast pairs and the exception text.
- Retake the guide images.

## [2026.11.07.0016] - 2026-11-07

## 1 window-test guard that decides on one opt-in

### Changed

- Run window tests only when the SUITE_ALLOW_WINDOW_TESTS opt-in is set.
- Remove the computer check from the window-test guard.

## [2026.11.07.0015] - 2026-11-07

## 1 shared library refresh and window tests that cannot steal focus

### Added

- Add a guard for the window tests. They open a window only when SUITE_ALLOW_WINDOW_TESTS is 1. Otherwise they report Skipped with the reason. The CI workflow sets the variable.
- Add WindowGuard.Tests.ps1, which tests the guard and checks that every test file that can open a window carries it.
- Print one line in Invoke-Checks.ps1 when the window tests are skipped.

### Changed

- Refresh the vendored SuiteCommon library to release 2026.11.07.0075.

## [2026.11.07.0014] - 2026-11-07

## 3 fixes and a user guide

### Fixed

- Fix the crash of Validate, Remove from DP and Redistribute Failed on content that has no DP status rows. The empty list became $null, the dialog refused it and the window closed. The log now says that no matching operations exist.
- Fix the type filter of the Content view. Five choices (SUDP, BootImage, OSImage, DriverPackage and TaskSequence) did not match the type names of the rows, so they showed nothing. The list now holds the type names that the rows have.
- Show the description of the DPs view in the page header at the start. The header kept the hint to configure the site and click Refresh after the connection.

### Added

- Add the user guide (docs/index.md) with images of the running window.
- Add tools/guide-capture, one command that regenerates every image of the guide on a lab computer.

## [2026.11.06.0013] - 2026-11-06

## 6 fixes in the distribution actions and status views

### Fixed

- Fix Validate: the validate action called Invoke-CMContentValidation with a parameter that the cmdlet does not have, so every validation failed. It now uses -PackageId.
- Report a failed action in the operation dialog. A DP that the action could not reach showed OK. The dialog now shows FAIL and the error text.
- Redistribute only the DP that you pick. The query matched part of a name, so DP1 also refreshed DP10 and DP11. The name now matches the server name exactly, or as the short name of a fully qualified name.
- Show the DP name in the DPs view. The grid read a property that the DP query did not return, so the name column was empty and no rollup joined to it.
- Refresh a site with no distributed content without an error. The rollup functions rejected an empty status list.
- Escape a quote and a backslash in the package ID of the redistribute query.

### Added

- Support -WhatIf and -Confirm in Invoke-RedistributeContent, Remove-ContentFromDP and Invoke-ContentValidation.

## [2026.10.12.0012] - 2026-10-12

## 1 PowerShell 7 fix

### Fixed

- Keep the PowerShell 7 module roots when the tool runs under PowerShell 7.

## [2026.10.11.0011] - 2026-10-11

## 1 window fix

### Fixed

- Double-click the title bar to maximize or restore the window.

## [2026.10.11.0010] - 2026-10-11

## 1 suite update notice

### Added

- Show a notice when a newer suite release is available; the launcher installs it.

All notable changes to DP Content Manager are documented in this file.

## [2026.10.07.0009] - 2026-10-07

### Changed

- Sync the shared SuiteCommon module to 2026.10.07.0049.

## [2026.09.21.0008] - 2026-09-21

### Fixed

- Use the site code and provider from the suite launcher when the tool has none saved.

### Changed

- Update the README screenshot.

## [2026.09.21.0007] - 2026-09-21

### Changed

- Use the product name Configuration Manager in the application and the documentation.
- Use date versions.
- Update the shared SuiteCommon module to 2026.09.21.0031.

## [1.2.3] - 2026-09-04

### Fixed

- **Version labels read the script header.** The sidebar version and the
  About panel carried literal version strings that no release updated;
  both now read the entry script's `Version` header at startup, so the
  window always names the version that is actually installed.

## [1.2.2] - 2026-09-04

### Changed

- **Vendored `SuiteCommon` 0.4.3.** The module repairs the process
  PSModulePath at import: a Windows PowerShell process launched from
  PowerShell 7 inherits the 7.x module directories, and the background
  runspace opened later autoloaded a Microsoft.PowerShell.Utility without
  Get-FileHash or ConvertFrom-Json, so background operations failed with
  an unrelated "term not recognized". A background runspace whose module
  import fails is disposed and the original error thrown instead of being
  returned as an opened but unusable worker.

## [1.2.1] - 2026-08-16

### Changed

- **Vendored `SuiteCommon` 0.3.2.** Window restore applies the saved
  geometry before maximizing, so un-maximizing returns to the saved size
  instead of the XAML defaults; background runspace bootstrap failures
  are named in the log instead of surfacing later as an unrelated
  "term not recognized".

## [1.2.0] - 2026-08-16

### Changed

- **Window chrome, theming, dialogs, and background-work now come from
  the vendored `SuiteCommon` module** (0.3.0): the title-bar drag block,
  sidebar/title-bar theming, dialog theming, and window-state
  persistence load from `Lib\SuiteCommon\`, and the background runspace
  lifecycle delegates to the shared helpers. Behavior gains from the
  shared layer: hook state no longer leaks when a window closes, a
  maximized close persists the pre-maximize geometry instead of
  full-screen extents, an off-screen saved position is clamped into the
  nearest monitor instead of discarding the saved size, and teardown no
  longer blocks the UI thread while a background pipeline is stuck
  inside a provider call.

## [1.1.0] - 2026-08-14

### Changed

- **Shared plumbing moved to the vendored `SuiteCommon` module.** Logging
  (`Initialize-Logging`, `Write-Log`) and CM site connection
  (`Connect-CMSite`, `Disconnect-CMSite`, `Test-CMConnection`) now load
  from `Lib\SuiteCommon\`, shared across the tool suite and synced from
  the suite-core repository instead of hand-edited per repo. Behavior is
  unchanged - same log format, same connection flow (globally scoped
  CMSite PSDrive, `Get-CMSite` verification) - and the connection now
  survives a stale drive whose provider connection died: `Connect-CMSite`
  tears it down and rebuilds it instead of failing.
- **Redistribution reads the connection via `Get-CMConnectionInfo`**
  instead of module-private state, keeping the bulk WMI redistribute path
  working across the module split.

## [1.0.0] - 2026-05-02

DP Content Manager is a MahApps.Metro WPF GUI for auditing, redistributing,
validating, and removing MECM distribution point content at scale. Extract
the zip and run `start-dpcontentmgr.ps1`.

### Features

- **DPs view** -- per-DP rollup grid: status glyph, DP name, site, total
  content, installed, in progress, failed, % OK, Pull DP flag. Detail
  panel shows storage analysis (TotalSizeGB) for the selected DP.
- **Content view** -- per-content-object rollup: glyph, name, type
  (Application / Package / SUDP / BootImage / OSImage / DriverPackage /
  TaskSequence), PackageID, size (auto-scaled KB / MB / GB), DPs targeted,
  installed, failed, % OK. Selection drives a per-DP status grid below
  showing exactly where the content is healthy / failed / in-progress.
  Action bar: Redistribute Failed, Remove from DP, Validate.
- **Status Issues view** -- the triage list: every (DP, Content) row
  currently in a non-OK state, with status filters (Failed / In progress /
  All). Multi-select rows + Redistribute Selected or Remove Failures for
  bulk remediation.
- **Bulk operation safety** -- every destructive bulk action (Redistribute,
  Remove from DP, Validate) opens a preview dialog showing the full
  (DP, Content) impact list BEFORE running. The "Run N operations" button
  executes per-row with live OK / FAIL status and per-row error detail.
  No accidental "remove all failed across 200 DPs" without seeing the
  list first.
- **Modal dialogs** -- Bulk Op Confirm (preview-before-commit),
  Options (Connection, About). All MetroWindow inline-XAML, theme-
  honoring, drag-fallback installed.
- **Core module** `DPContentMgrCommon.psm1` with 28 exported functions
  covering logging, CM connection, 7-content-type retrieval, WMI bulk
  status aggregation (`Get-BulkDistributionStatus`), per-content and
  per-DP summary aggregation, redistribute / validate / remove / orphan
  detection / storage analysis, and CSV / HTML export.
- **WPF brand alignment** -- MahApps.Metro shell with sidebar navigation,
  glyph status (no red / green for state), animated ProgressRing during
  refresh, log drawer, status bar, dark and light themes with runtime
  toggle, window-state persistence with legacy WinForms schema bridge.

### Stack

- PowerShell 5.1 + .NET Framework 4.7.2+
- WPF + MahApps.Metro 2.4.10 (vendored under `Lib/`)
- ConfigurationManager PowerShell module + raw CIM for the bulk status
  summarizer (CM console required on the host machine)
