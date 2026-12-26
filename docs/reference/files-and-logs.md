# Files and logs

This page lists every folder and file that Deployment Helper writes.

## What it does

The tool writes in the folder of the script, in the site data folder `%LOCALAPPDATA%\AppPackagerData\sites\<SITE>\tools\deployment-helper` (for example `sites\AB1\tools\deployment-helper`), and in the audit log path and the ring run-state folder that you set. It writes nothing in the registry.

## When to use it

Use it to find a log, a template, a ring plan or the audit trail, or to clean up.

## Requirements

None.

## Files

| Path | Content | Written when |
|---|---|---|
| `DeploymentHelper.prefs.json` | The settings. | You select **OK** in Options. |
| `DeploymentHelper.windowstate.json` | The size, the place, the theme and the last used type. | You close the window. |
| `Logs\DeploymentHelper-<yyyyMMdd-HHmmss>.log` | The log of one session. | During the session. |
| `Logs\DeploymentHelper-startup-<yyyyMMdd-HHmmss>.txt` | The PowerShell transcript of the start. | At the start. |
| `deployment-audit.jsonl` in the site data folder | The audit trail. One record for each deployment attempt. Append-only. | You confirm a deployment, a ring is created, or an update rollout creates a collection or a deployment. |
| `Templates\*.json` | The deployment templates. Four are written at the first start. | You save a template in Options. |
| `rings\*.json` in the site data folder | The ring plans. Two are written at the first start. | You edit a plan file, or select **Import Plan** (the file `UpdatePlanner-<ID>.json`). |
| `rollouts\Rollout-<run ID>.json` in the site data folder | The run plan of an update rollout with the status of every item. | Step 1 and every item of a step. |
| `rings\runs\*.json` in the site data folder | The run state of held ring runs. `closed\` holds finished runs. | A held ring run changes. |
| The file that you save in the Save As dialog (CSV or HTML) | The history export. The dialog starts in `Reports`, and you can choose another folder. | **Export CSV...** or **Export HTML...** in Options. |

The paths of the audit log and of the run-state folder come from the **Logging** page. With no site chosen, the tool uses the old places beside the script: `Logs\deployment-audit.jsonl`, `Rings`, `Rings\runs` and `Rollouts`. The first start for a site copies those files into the site data folder and keeps the old files.

## Steps

### Clean up

1. Close the tool.
2. Delete the logs and the reports that you do not need.
3. Keep the audit log. The tool treats it as an immutable record.

## Limits

- The tool never deletes a log, a report or an audit record.
- The tool does not read a plan, run, template or import file that is larger than 10 MB.
- From an audit log that is larger than 10 MB, the tool loads only the newest 10 MB. The file does not change.
- The tool writes a template and a seed ring plan through a temporary file and a replace, so an interrupted write keeps the old file. The history export does the same.
- In a CSV export, a text value that a spreadsheet reads as a formula gets a single quote in front of it.
- While the tool changes a held ring run, a lock file beside the run file keeps other sessions out. The lock records the user, the computer, the process and the time. The tool removes a lock only when it was taken on this computer, is older than 12 hours and its process no longer runs.
- A deployment is blocked when the audit log cannot be written.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| `Audit Log Write Failed` | The audit path is not writable. | Set a writable path in **Options > Logging**. |

## Links

- [Settings](settings.md)
- [Ring deployment](../core/rings.md)
