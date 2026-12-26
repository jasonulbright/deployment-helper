# Error messages

This page lists the messages of Deployment Helper with cause and fix. The messages show in the log pane, in the status bar and in dialogs.

## What it does

It maps a message to its cause and to a fix.

## When to use it

Use it when a check, a deployment or a ring run does not work.

## Requirements

None.

## Messages

| Message | Where | Cause | Fix |
|---|---|---|---|
| `Site code and SMS Provider not set. Open Options > Connection.` | Log | The site code or the provider is empty. | Set both in **Options > Connection**. |
| `Failed to connect. Check site code, provider, and ConfigurationManager module.` | Log | The tool could not connect. The module is missing, or `SMS_ADMIN_UI_PATH` does not point to the `bin\i386` folder of the console, or the provider is wrong, or the account has no access. | Check the connection and the console. If the console is installed, set `SMS_ADMIN_UI_PATH` to its `bin\i386` folder and start the tool again. |
| `Validation failed. The log file has the details.` | Log | The check could not run, for example because the console is missing or the SMS Provider is not reachable. | Open the log file in `Logs`, fix the cause and select **Validate** again. |
| `Application and Collection are required.` | Log | A field is empty. | Fill both fields. The messages for the other types name their object. |
| `Content not fully distributed: <n>/<m> distribution point(s) succeeded.` | Log | The content is not on all distribution points. | Distribute the content. |
| `Collection blocked: <reason>` | Log | The collection is built-in or not a device collection. | Select a custom device collection. |
| `Duplicate deployment already exists.` | Log | The object is already deployed to the collection. | Select another collection, or remove the old deployment. |
| `Duplicate check failed; deployment is blocked: <reason>` | Log | The duplicate check could not run. | Review the reason in the log. Check the connection. |
| `Run Validate first.` | Log | **Deploy** ran before **Validate**. | Select **Validate**. |
| `Deployment cancelled by user.` | Log | You selected **Cancel** in `Confirm Deployment`. | None. |
| `Deployment cancelled: schedule warning not confirmed.` | Log | You selected **No** in `Check Deployment Schedule`. | Correct the dates. |
| `Deployment Blocked` | Dialog | The dates or the notification are not valid, or the audit log cannot be written. | View the text of the dialog. |
| `Audit Log Write Failed` | Dialog | The audit log path is not writable. | Set a writable path in **Options > Logging**. |
| `Package has <n> programs. Select one.` and `Select a program from the dropdown.` | Log | A package deployment needs a program. | Select the program in **Program**. |
| `Browse load failed: <reason>` and `Load error: <reason>` | Log, dialog | The list could not load. | Review the reason in the log. Check the connection and the tool log. The log holds the full error text. |
| `Ring plan refused:` | Log | The plan has a rule error. | View the text after the colon. |
| `The file '<name>' is larger than 10 MB and was not read.` | Log, dialog | A plan, run, template or import file is too large. | Make the file smaller, or remove it. |
| `The run file is locked by <owner>. If nobody is working on this run, delete <lock file>.` | Log, dialog | Another session holds the run lock. | Wait. If no session works on the run, delete the lock file. |
| `Select a ring plan.` | Log | No plan is selected. | Select a plan. |
| `Plan:` followed by a text, and the dialog `The plan has errors` | Log, dialog | A version is not a dotted number, a software name is empty, or two items have one collection name. | Fix the rows or the name template. |
| `Blocked:` followed by a collection name | Log | An item of the update rollout failed a check. | View the reason in the **Details** column. |
| `Step 1 Stopped` and `Step 2 Stopped` | Dialog | An item failed. The items before it stay. | View **Details** and the log. |

The image shows **Validate** on a computer without the console. The window stays open and the log says that the validation failed. The log file names the cause.

![Validate with the console missing](../images/console-missing-validate.png)

## Steps

1. Find the message in the table.
2. Do the fix.
3. Run the action again.

## Limits

- The messages are in English.

## Troubleshooting

See [Troubleshooting](../troubleshooting.md).

## Links

- [Troubleshooting](../troubleshooting.md)
- [Permissions](permissions.md)
