# Application deployment

The **Apps** view creates a deployment of an application for a device collection.

## What it does

You pick an application and a device collection, choose the purpose and the schedule, and select **Validate**. Five checks run. When all pass, the **Deploy** button shows. **Deploy** asks for a confirmation and then creates the deployment and writes one record to the audit log.

## When to use it

Use it to deploy an application with checks and a log. The other types use the same form. See [Packages, task sequences and software update groups](other-types.md).

## Requirements

- A connection. See [Getting started](../getting-started.md).
- The right to create application deployments.

## Steps

### Fill the form

1. Type the application name in **Application**, or select **Browse...**. The dialog `Browse Applications` loads the full list in the background. A filter box narrows the list as you type.

![The Browse Applications dialog](../images/dialog-browse-application.png)

In the light theme a selected row has white text on the blue background.

![The Browse Applications dialog in the light theme with a selected row](../images/light-dialog-browse-application.png)

2. Type the collection name in **Collection**, or select **Browse...**. The dialog `Pick Device Collection` shows the collections in their console folders. A folder is not selectable.

![The Pick Device Collection dialog](../images/dialog-browse-collection.png)

3. Select the purpose, **Available** or **Required**. **Required** shows the **Deadline** field.
4. Set **Available** and **Deadline**, the **Notification** and the **Time Basis**, **Local Time** or **UTC**.

![The empty Apps form](../images/apps-empty.png)

![The form filled for an Available deployment](../images/apps-filled.png)

![The form with the purpose Required](../images/apps-required.png)

### Apply a template

1. Open the **Apply Template** list at the top right.

![The template list](../images/apps-template-list.png)

2. Select a template. The tool fills the purpose, the notification, the time basis and the options from the template.

![A template applied](../images/apps-template-applied.png)

### Run the five checks

Select **Validate**. The tool runs these checks in order:

1. The application exists in Configuration Manager.
2. The content is distributed to distribution points.
3. The collection is valid: a device collection, not a user collection.
4. The collection is safe: not a built-in collection whose ID starts with `SMS`.
5. No duplicate deployment of this application to this collection exists.

A check mark means pass and a cross means fail. The status bar shows `Validation complete. Fix failing checks before deploying.` or `All checks passed. Ready to deploy.`

![A validation with one failing check](../images/apps-validated.png)

![A validation where all checks pass](../images/apps-validated-pass.png)

### Distribute Content

If the content check fails, select **Select DP Groups...** and check the groups. Groups that already have the content are checked. Then select **Distribute Content**. A checked group can still be distributing the content, and a check mark does not confirm that the distribution is complete. Wait until the distribution is complete, then select **Validate** again. This guide did not distribute content.

![The Select DP Groups dialog](../images/dialog-dp-groups.png)

### Create the deployment

1. Select **Deploy**. The tool checks the schedule. A deadline before the available time stops the step with the message `Deployment Blocked`. A backdated available time asks `Check Deployment Schedule` with **Yes** and **No**.
2. The dialog `Confirm Deployment` shows the object, the collection with its member count and the purpose. Select **OK** to create the deployment or **Cancel**.

![The Confirm Deployment dialog](../images/dialog-confirm-deployment.png)

3. After **OK**, the tool checks that the audit log can be opened for writing, creates the deployment and then writes the audit record. The tool blocks the deployment before it creates it when the duplicate check cannot run or the audit log check fails. If the audit record cannot be written after the site created the deployment, the tool reports the deployment ID. The deployment stays. The tool does not undo it.

This guide opened the dialog and selected **Cancel**. It did not create a deployment. The result of **OK** was not checked.

## Failed devices

Select **Failed Devices...** to list the application deployments that have devices with a failed status. Select a deployment to list its devices. The list shows the device, the user, the deployment type, the failure, the **Error Code**, the **Error Text** and the start time.

**Error Text** is the text of the error code. It comes from the Configuration Manager console. It is empty for code 0 and for a code that has no known text. Point to a cell to see the full text.

**Export CSV...** saves the devices of the selected deployment, with the error text. The list does not retry or change a deployment.

## Progress dialog and Cancel

Each action that uses the site shows a progress dialog with **Cancel**. The window stays responsive. This applies to connect, **Validate**, **Deploy**, **Distribute Content**, the ring actions, the update rollout and the reads after **Browse...**.

- For an action that only reads, **Cancel** closes the dialog at once.
- For an action that changes the site, the step that runs finishes first. No further step starts. A message then says what was created and what was not created.
- **Open Runs** reads the site and can also update the run files on this computer, when it finds that a deployment was deleted. **Cancel** therefore lets the run that is in work finish, and the dialog does not close at once.
- If you select **Cancel** after the create call started, the deployment can exist. The tool reports its ID when the call returned one. Delete the deployment in the console if you do not want it.
- If the create call fails or returns no ID after it started, the deployment can still exist. Check the collection in the Configuration Manager console before you try again.
- You cannot close the window while an action runs.

## Options and settings of this page

| Control | Effect |
|---|---|
| **Apply Template** | Fills the form from a template. |
| **Browse...** | Opens a list of the objects or collections of the site. |
| **Available**, **Required** | Set the purpose. |
| **Available**, **Deadline** | Set the dates. |
| **Notification** | The user experience of the deployment. |
| **Local Time**, **UTC** | The time basis of the dates. |
| **Select DP Groups...**, **Distribute Content** | Choose distribution point groups and distribute the content. |
| **Override Maintenance Window**, **Allow Restart Outside Maintenance Window**, **Allow Download on Metered Network** | Options of a Required deployment. |
| **Validate** | Runs the five checks. |
| **Deploy** | Confirms and creates the deployment. It shows after all checks pass. |

## Limits

- The tool blocks a combination of **Available** with a notification that hides everything, because the deployment would do nothing.
- Lists are kept for the session. Select **Refresh** in the dialog, or Shift+**Browse...** for collections, to read them again.
- The check `Content Distributed to DPs` fails for an application whose content is on no distribution point.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| The **Deploy** button is missing. | Not all checks passed, or no validation ran. | Select **Validate** and fix the failing checks. |
| The log shows `Run Validate first.` | **Deploy** ran without a validation. | Select **Validate**. |
| The log shows `Content not fully distributed: 0/0 distribution point(s) succeeded.` | The content is on no distribution point. | Select the distribution point groups and select **Distribute Content**. |
| `Deployment Blocked` | The schedule or the notification is not valid. | View the text of the dialog and change the form. |

## Links

- [Ring deployment](rings.md)
- [Options dialog](options.md)
- [Error messages](../reference/error-messages.md)
