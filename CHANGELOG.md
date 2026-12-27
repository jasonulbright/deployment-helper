# Changelog

## [Unreleased]

### Fixed

- Never remove or change the capture lock of another owner.
- Stop a guide capture that loses its lock, and keep other files.
- Clean up without an error when the capture lock file is removed.
- Keep app run output out of the guard tests.

## [2026.12.24.0042] - 2026-12-24

## 13 security and hardening fixes in history files, run locks and exports

### Changed

- Refuse history, plan, run, template and import files larger than 10 MB.
- Load the newest 10 MB of a larger audit log.
- Write templates and seed plans through a temporary file and a replace.
- Retry the audit log append when a second instance writes at the same time.
- Record the process and the UTC time in a run lock.
- Remove a run lock from an ended session on this computer after 12 hours.
- Replace the CSV file in one step, so an interrupted export keeps the old file.

### Fixed

- Restart the tool correctly when its folder name has a space.
- Encode every value of the history HTML report.
- Put an apostrophe before formula text in the history CSV export.
- Refuse ring offsets above 3650 days.
- Keep a lone minus or plus sign in a CSV cell without a quote.
- Show only the write error when a CSV export path has an illegal character.

## [2026.12.19.0041] - 2026-12-19

## The third template button in Options shows in full

### Changed

- Write check boxes, list entries, check names, field labels and file filters in Title Case.
- Write the notes in round brackets of labels in Title Case.
- Write the column headers of the deployment history report in Title Case.
- Update the guide images.
- Update the shared library.

### Fixed

- Show the third template button in the Options dialog in full.
- Widen the template list column.

## [2026.12.13.0040] - 2026-12-13

## Deploy confirmations name the object and the collection

### Fixed

- Show name, version, collection and member count before a deployment.
- Show collection names and member counts in ring previews.

### Changed

- Retake the guide images with the current application.

## [2026.12.12.0039] - 2026-12-12

## Error text beside the error code of a failed device

### Added

- Show the text of the error code of a failed device, in a new Error Text column and in the CSV export.

### Changed

- Update the shared library copy. It can give the text of an error code.

## [2026.12.12.0038] - 2026-12-12

## 42 tooltips reworded or added in Deployment Helper

### Changed

- Reword 15 tooltips so they use the same words as the other tools.
- Add tooltips to 27 controls that had none.
- Say "dialog" in the tips of the dialog buttons.

## [2026.12.10.0037] - 2026-12-10

## 15 application error states named in the failed device list

### Added

- List the failed devices of an application deployment, and export them to CSV.

### Fixed

- Name the application error states (5000 to 5014) of a failed device, not the software update states.

### Changed

- Update the shared library copy to 2026.12.08.0134.

## [2026.12.07.0036] - 2026-12-07

## 0 internal references left in the lexicon copy

### Changed

- Remove internal references from the lexicon copy.
- Load the shared library under a portable PowerShell 7.

## [2026.12.07.0035] - 2026-12-07

## Drops 6 more secret names when site data is copied

### Changed

- Drop six more secret names from the shared site file copy.

## [2026.12.05.0034] - 2026-12-05

## 9 fixes: the connection works with a site saved twice

### Fixed

- Connect when the ConfigMgr console saved one site twice.
- Keep a drive for the other form of the server name only when confirmed.
- Name the site server in the connection log line.
- Reconnect when SUITE_CM_PROVIDER names another server and no provider is given.
- Refuse a connection to another site than the one asked for.
- Reconnect when the site drive names another server than the provider.
- Write the shared site file from one process at a time.
- Report a save that could not update the shared site file.
- Retry old site data after a conflict, and keep files already copied.

## [2026.12.01.0033] - 2026-12-01

## 24 changes: site work off the window thread, tooltips and fixes

### Changed

- Run every site action in the background behind a progress dialog with Cancel.
- Finish a started site change on Cancel, then report what was and was not created.
- Refuse to close the window while a site action runs.

### Added

- Add tooltips to the Options pages, template editor, log menu and dialog controls.

### Fixed

- Record that content was sent when Cancel stops a ring run before its create.
- Refuse to create a Required ring when its deadline has already passed.
- Re-check the run file before creating ring 1, so another session's promotion survives.
- Show a ring as Creating when the run file cannot record its cancel or failure.
- Stop a rollout stage when progress cannot be recorded, and name the items not run.
- Reset the deployment validation when the site code or the SMS Provider changes.
- Refuse site work when the site code or the SMS Provider is not set.
- Ignore the result of a connect that was cancelled.
- Say every group was sent after Cancel in the last group only if none failed.
- Report a rollout dry run that stopped by an error as a failure.
- Explain in the deadline offset tooltip that 0 leaves the deadline unchanged.
- Reject a handoff that is too deep to check.
- Reject a handoff that is an array.
- Read and write one file for a relative handoff path.
- Report an error that a site action writes without stopping, with the finished steps.
- Enter the site drive again when an earlier action left another drive current.
- Drop a read-only site action at once when Cancel is selected while connecting.
- Dispose an abandoned background pipeline after it stops.
- Stop the queued items of a read-only action at Cancel.
- End the background session thread so the process no longer crashes on exit.

## [2026.11.23.0032] - 2026-11-23

## 4 changes: the plan from Update Planner, and the source and age of both imports

### Added

- Offer the plan that Update Planner sends for the site, and import it with one button.
- Show the updates of a plan in a read-only list.
- Show the tool, site, file and age of the plan and of the Check Results.
- Mark old data as stale. Set the limit in hours or days in Options.

## [2026.11.22.0031] - 2026-11-22

## 1 change: data is kept for each site

### Changed

- Keep the audit log, ring plans, run files and site settings per site.
- Store no default path in the settings. An empty path means the site folder.

## [2026.11.21.0030] - 2026-11-21

## 1 new view: update 43 applications in two steps

### Added

- Add the Update Rollout view: collections of devices below the new version, and Required deployments of the new version.
- Compare versions as numbers in the collection query, so that 9 is below 10.
- Preview the member count of every query, and run a dry run, before anything is created.
- Deploy to a test target first (Step 1), then create the production collections (Step 2) from a saved run.
- Import a list, a CSV file, the applications of the site or the Check ConfigMgr results.

## [2026.11.20.0029] - 2026-11-20

## 5 changes: one-query collection browser, ConfigMgr wording

### Changed

- Use ConfigMgr terms in window text, log messages and guide.
- Define ring as the planning term in the README and guide.
- Add tooltips to buttons and fields.

### Fixed

- List collections in the collection browser with one query.
- Stop only the processes the guide capture tool started.

## [2026.11.18.0028] - 2026-11-18

## 12 changes: background validation, honest lookup errors, 1080p layout

### Changed

- Add tests for the start script: shell logic, script contract, start-up without the console, and window layout.
- Compact density for a 1080p work area: 36 px sidebar, 26 px controls, 24 px rows.
- Share the free height between the view and the log pane, so no view leaves vacant space.
- Open maximized on first start; capture the maximized window, the work area of a 1080p screen.
- Guide capture reports a verdict and lists guide images that no capture run produced.

### Fixed

- Draw grid column headers in the case of their text (Title Case), not in capitals. A window test reads the drawn header text of the ring view in both themes.
- Add a guard that every button of the vendored SuiteCommon dialogs takes ThemedButtonStyle, and vendor the dialogs that do.
- Vendor SuiteCommon with the atomic settings save: the settings file is written to a temp file and replaced in one step, so a failed write cannot leave it truncated.
- Capture tool lock follows D-16: the lock text is owner|pid|start, a lock is stale only after 30 minutes with no running owner process, a live owner lock is never removed, a removed lock is reported, and the holder refreshes it.
- Report a failed lookup of an application, package, task sequence, software update group or collection as an error, not as "not found": the status line names the failure, and a transient fault is retried first.
- Run the five validation checks of an application, package, task sequence or software update group in the background (Invoke-DeploymentValidation), so the window no longer waits for the site; the window shows the glyphs, log lines and status text from the events that come back.

### Added

- Add a test of the capture lock order, and add the test plan.

## [2026.11.15.0027] - 2026-11-15

## 7 disabled controls now dim

### Fixed

- Dim text boxes and combo boxes when disabled, with gray text.

### Added

- Treat disabled controls as exempt from 4.5:1 text contrast and require them to look dimmed.

## [2026.11.15.0026] - 2026-11-15

## 42 window tests and 33 retaken images

### Fixed

- Keep primary and secondary buttons blue or gray when hovered or pressed, never black.
- Show the inactive light title bar in blue with dark caption text.

### Added

- Close stray test windows, and check dialog bodies, inputs and title bars against the theme.
- Map the README images to the capture, copy them with Sync-ReadmeImages.ps1 and guard them.

## [2026.11.15.0025] - 2026-11-15

## 25 retaken guide images and 20 window tests

### Added

- Add window tests for button states and dialog chrome, with a shared harness.
- Check the window titles, headers and Options panel names for Title Case.

### Changed

- Retake 25 guide and README images with 1 px bordered dialog buttons.

## [2026.11.14.0024] - 2026-11-14

## 3 fixes for button borders, guards and plain ASCII sources

### Fixed

- Show button borders at 1 px in gray, with no heavy black border.
- Add guards for button styles, muted text brushes and the dialog theme call.
- Make PowerShell sources and the files they read plain ASCII, with an encoding guard.

## [2026.11.14.0023] - 2026-11-14

## 2 fixes for contrast and shared styles

### Fixed

- Show the inactive title bar with white text at 4.5:1 contrast in both themes.
- Show text boxes, combo boxes and grid headers with the shared styles in both themes.

## [2026.11.13.0022] - 2026-11-13

## 1 footer that shows the site and the SMS Provider

### Fixed

- Restore the weight of the page headers, the section headers, the log header and the About title to SemiBold. The light theme change had made them bold. Only field titles and the app title are bold.

### Added

- Add FontWeight.Guard.Tests.ps1 and FontWeightGuardHelpers.ps1. They fail when a bold weight is set on a label that is not a field title or an app title, in XAML, in the XAML of the scripts and in code that sets a weight at run time.
- Show the site code and the SMS Provider in the footer, at the right end: `Site MCM`, a middle dot, and `cm01.contoso.com`. The footer shows `Site not set` before you set them. The text is read-only. Select it to open Options. The footer refreshes after the window loads, after the Options dialog closes and after a connect.
- Add Footer.Guard.Tests.ps1. It checks the footer status element, the shared footer font, the footer calls and the rule that the site code and the SMS Provider are editable only in the Options dialog. It has bad-sample tests.
- Add a bad-sample test to FontWeight.Guard.Tests.ps1: a bold label before a panel that holds an input is not a field title.

### Changed

- Refresh the vendored SuiteCommon library to release 2026.11.13.0082. The footer font comes from SuiteCommon in both themes. The status text has no font setting of its own.
- Tighten the field title rule of FontWeightGuardHelpers.ps1. A label counts as a field title only when an input follows or precedes it directly, or shares its grid row. The labels Purpose, Time Basis and Plan Start are named in the settings of the guard.
- Update the README text, the user guide text and the images. The README images main-dark.png and rings-dark.png come from the capture tool, in the current UI with the footer. Retake the images of the user guide.

## [2026.11.12.0021] - 2026-11-12

## 1 shared button style in the window and every dialog

### Fixed

- Show white text on every blue background in the light theme: the sidebar buttons, the primary buttons, the selected rows of the grids, and the selected and highlighted items of the lists and combo boxes, in the window and in every dialog.
- Show the Site Code and SMS Provider titles of the Options dialog in bold at 14 pt, in both themes. The value boxes keep the body style.
- Show field titles in bold at 14 pt, and field values in the normal style, in both themes. Section headers and page titles are bold too. Use Title Case for titles, buttons and headers: Log Output, Validation, Expansion Preview, Open Runs, and the titles of the dialogs.
- Use one short sentence for each tooltip, in Configuration Manager words.
- Keep raw exception text out of the window. A message that the tool throws itself still shows. Any other error shows a fixed sentence. The raw text goes to the log file and to the audit record.
- Use the title bar brushes of SuiteCommon, not a color of the start script.
- Set one themed button style in the window and in every dialog. Hover, pressed and disabled change colors, never the opacity. The sidebar buttons take their colors from SuiteCommon. Cancel, Browse and the other secondary buttons use one gray style. The primary buttons use the accent blue with white text. The inline buttons use the secondary style at the height of a form row.
- Raise the contrast of the button border in the dark theme to 3:1. Keep the text readable in the hover and pressed states of every button.
- Set the size of the buttons of the Options dialog from the style. The dialog is wider, so that the three template buttons fit.
- Show the badge of the DP group picker in the text color of the row, so that it stays readable on a selected row.

### Added

- Add Theme.Guard.Tests.ps1 and ThemeGuardHelpers.ps1. They check the white text on blue, the equal fonts in both themes, the bold titles, the shared button style, the banned words, the Title Case of the buttons, the one-sentence tooltips and the raw exception text.
- Add Get-UserErrorText to the module, with tests.
- Retake the images of the user guide. Add one light theme image, of the Browse Applications dialog with a selected row. The light Ring Deployment image now shows a selected row.
- Add the -OutDir parameter to the capture tool. The tool now uses its own lab folder and its own task name, waits for the capture lock, and never deletes C:\guide.

### Changed

- Refresh the vendored SuiteCommon library to release 2026.11.11.0080 from the suite main.
- Invoke-Checks.ps1 filters every path relative to the repository root, so a worktree under .claude does not change the result.

## [2026.11.11.0020] - 2026-11-11

## 243 tests run in CI on 2 PowerShell versions

### Added

- Add the GitHub Actions workflow `checks.yml`. It runs PSScriptAnalyzer and the Pester 5.7.1 tests under Windows PowerShell 5.1 and PowerShell 7 on each pull request and each push to `main`.
- Add `Invoke-Checks.ps1`, the command that the `Checks` workflow runs.
- Add a Testing section to the README.

### Fixed

- Link the ring plan page from the documentation index. The documentation test found it missing.
- Mark three intentional empty catch blocks in the start script, and remove one unused variable.

## [2026.11.07.0019] - 2026-11-07

## 1 user guide ships with the release

### Added

- Add the user guide (docs/index.md) with images of the running window.
- Add tools/guide-capture, one command that regenerates every image of the guide on a lab computer.

## [2026.10.25.0018] - 2026-10-25

## 1 fix

### Fixed

- Fix the collection picker returning a selection when closed with X.

## [2026.10.12.0017] - 2026-10-12

## 2 PowerShell 7 fixes

### Fixed

- Read ring run, plan and log dates as text under PowerShell 7.
- Match the log write check to the running host so PowerShell 7 is not blocked by a reader.

## [2026.10.12.0016] - 2026-10-12

## 1 PowerShell 7 fix

### Fixed

- Keep the PowerShell 7 module roots when the tool runs under PowerShell 7.

## [2026.10.11.0015] - 2026-10-11

## 1 window fix

### Fixed

- Double-click the title bar to maximize or restore the window.

## [2026.10.11.0014] - 2026-10-11

## 1 suite update notice

### Added

- Show a notice when a newer suite release is available; the launcher installs it.

## [2026.10.07.0013] - 2026-10-07

### Changed

- Sync the shared SuiteCommon module to 2026.10.07.0049.

## [2026.09.29.0012] - 2026-09-29

## Browse lists show 11 of 11 lab applications instead of 1 row

### Fixed

- Show every object in the browse lists instead of one row of list data.
- Show plain, full column names in the browse dialogs.
- Fit the Ring Deployment view in 1320 x 860 without a scroll bar.
- Leave a gap between the scroll bar and the buttons beside it.
- Draw an outline around both ring grids.
- Keep the Note and Promote columns visible in the open-runs grid.
- Align the Packages network and rerun rows with the other field labels.
- Fit the template toolbar buttons above the template list.

### Changed

- Call the product Configuration Manager in every label and tooltip.
- Hide the deadline field for Available deployments instead of disabling it.
- Use the same checkbox names for every deployment type and in templates.
- Name the collection ID column the same in both ring grids.
- Use one muted text color, one button height, and one margin in every dialog.
- Open at 1320 x 860 by default with shorter ring grids and log drawer.
- Update the README screenshots.
- Update the shared SuiteCommon module to 2026.09.27.0037.

## [2026.09.27.0011] - 2026-09-27

## The ring view shows the preview and open runs together at 1320 x 820

### Fixed

- Show the CI ID in the application browse list instead of an always-empty package ID.
- Remove the always-empty boot image column from the task sequence browse list.
- Widen the ring grid columns so no header is cut off.
- Show full run labels, notes, and checks as tooltips in the ring grids.

### Changed

- Move the ring preview buttons to the preview header line.
- Update the README screenshots and add one of the ring view.

## [2026.09.26.0010] - 2026-09-26

## One confirmation creates the deployments for all 4 rings of a plan

### Added

- Add a Ring deployment view that deploys one object through a ring plan.
- Seed two ring plans, Workstation-Rings and Server-Rings, with no target collections.
- Create every ring at once with future available times and deadlines.
- Hold later rings on request; Promote creates the next ring.
- Disable Promote until the previous ring reaches its success threshold.
- Show targeted, success, error, and in-progress counts for each created ring.
- Mark deleted ring deployments Removed and close finished runs on Reconcile.
- Refuse Promote when another session changed or locked the run file.
- Add a ring run-state folder setting; a UNC path shares runs with a team.
- Add plan name, ring index, ring name, and run ID to ring audit records.
- Recover an interrupted ring create on the next Refresh and reconcile.
- Stop the ring run when an audit record fails after a create.

### Fixed

- Set Required package and task sequence deadlines as a schedule, not an expiry.
- Block every built-in collection by the SMS ID prefix, including SMSDM collections.
- Block a deployment when the target collection has no collection ID.
- Keep ring columns in the CSV export when earlier records do not have them.
- Check deadlines against UTC time when the time basis is UTC.
- Detect an existing software update group deployment in the duplicate check.
- Match names that contain brackets or other wildcard characters literally.
- Block a deployment when the duplicate check cannot run.
- Run the duplicate check again right before each deployment is created.
- Block a deployment when the audit log cannot be written.
- Show the deployment ID when its audit record cannot be written.

### Changed

- Update the shared SuiteCommon module to 2026.09.25.0036.

## [2026.09.25.0009] - 2026-09-25

## Browse opens 5 object types with no search term

### Changed

- Update the shared SuiteCommon module to 2026.09.25.0033.
- List every application, package, task sequence, or update group when Browse opens.
- Filter the browse list as you type; no search term is required.
- Load browse lists in the background with a progress dialog and Cancel.
- Keep browse lists for the session; Refresh, or Shift+Browse for collections, reloads.
- Browse device collections in their console folder tree.

## [2026.09.21.0008] - 2026-09-21

### Fixed

- Use the site code and provider from the suite launcher when the tool has none saved.
- Show the site code and provider in use in the startup log line.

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
  instead of the XAML defaults.

## [1.2.0] - 2026-08-16

### Changed

- **Window chrome, theming, and the message dialog now come from the
  vendored `SuiteCommon` module** (0.3.0): the title-bar drag block,
  action-button theming, window-state persistence, and
  `Show-ThemedMessage` load from `Lib\SuiteCommon\`. Dialog buttons
  standardize at the suite's 32px height (previously 30px here).
  Behavior gains: hook state no longer leaks on window close, a
  maximized close persists the pre-maximize geometry, an off-screen
  saved position clamps into the nearest monitor, the dialog's inactive
  title-bar brushes now copy from the owner's inactive properties, and
  Escape closes OK-only dialogs.

## [1.1.0] - 2026-08-14

### Changed

- **Shared plumbing moved to the vendored `SuiteCommon` module.** Logging
  (`Initialize-Logging`, `Write-Log`) and CM site connection
  (`Connect-CMSite`, `Disconnect-CMSite`, `Test-CMConnection`) now load
  from `Lib\SuiteCommon\`, shared across the tool suite and synced from
  the suite-core repository instead of hand-edited per repo. The
  connection additionally gains behavior this tool's own copy lacked: a
  globally scoped CMSite PSDrive, normalized ConfigurationManager module
  path resolution with known-install-path fallback, provider rebind when
  the configured SMS Provider changes, and rebuild of a stale drive whose
  provider connection died. `Initialize-Logging` gains `-Attach`.

## [1.0.0] - 2026-05-02

Deployment Helper is a single-pane MECM deployment tool for
Applications, Packages, Task Sequences, and Software Update Groups
with pre-execution validation, safety guardrails, and immutable audit
logging. Extract the zip and run `start-deploymenthelper.ps1`.

### Features

- **Sidebar navigation** across the four target types (Apps,
  Packages, Task Sequences, Software Update Groups) plus an Options
  modal. Theme toggle bottom-docked on the sidebar.
- **Search dialogs** for target object and target collection - filtered
  DataGrid results, pick-and-paste into the workflow form.
- **DP Group Picker** modal - pick one or more DP groups for content
  distribution, no need to remember exact group names.
- **Pre-flight validation** - confirms the target exists in MECM, the
  collection is a device collection (not user, not `SMS000*`), no
  duplicate deployment exists, and content has been distributed to at
  least one DP. Validation runs before any `New-CM*Deployment` call.
- **Available + Deadline date pickers** with Local-time / UTC toggle.
- **Notification mode picker** (Display All / Hide notifications and
  restarts / etc.).
- **Distribute content** action - runs `Start-CMContentDistribution`
  against the selected DP groups in one click.
- **Deploy templates** - save the current form state as a named
  template (target type, collection, purpose, dates, notification);
  reload by clicking Apply Template. Templates persist across
  sessions.
- **MahApps Dark.Steel / Light.Blue themes** with live swap.
- **Title-bar drag fallback** - native `WM_NCHITTEST` hook + managed
  `DragMove` for the main window and every modal dialog so the title
  bar drags reliably under any host.
- **Immutable audit log** - every deployment writes a JSON record
  (target, collection, purpose, deployer, timestamp) to a per-day
  log file under `Logs/`.
- **Window state persistence** - size, position, last-active target
  type restored across launches.

### Stack

- PowerShell 5.1 + .NET Framework 4.7.2+
- WPF + MahApps.Metro (vendored DLLs in `Lib/`)
- ConfigurationManager PowerShell module (provided by the MECM
  Console install)
