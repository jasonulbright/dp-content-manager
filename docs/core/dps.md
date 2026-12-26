# DPs

The DPs view shows one row for each distribution point.

## What it does

Each row shows a status glyph, the distribution point name, the site, the total content, the number installed, in progress and failed, the percent OK and whether the distribution point is a pull-distribution point. The pane below the grid shows the content roll-up of the selected distribution point and an estimate of its content size. The estimate is the sum of the source sizes of the content that has a status row on the distribution point, failed rows included. It is not the disk capacity or the free space of the distribution point.

## When to use it

Use it to see which distribution points have problems and how much content each one holds.

## Requirements

- A connection and a refresh. See [Getting started](../getting-started.md).

## Steps

### View the roll-up

1. Select **DPs** in the sidebar and select **Refresh**.
2. Review the grid. A check mark means that the distribution point is healthy.

![The DPs view](../images/dps.png)

3. Select a row. The pane shows the roll-up and the size of the content on the distribution point.

![The detail of a distribution point](../images/dp-detail.png)

### Filter the view

1. Type text in the filter box. The grid matches the distribution point name.
2. Select a status in the list: **All**, **Healthy Only**, **Has Failures** or **Has In-Progress**.

![The filter text CM01](../images/dps-filter-text.png)

![The status filter list](../images/dps-filter-list.png)

### Export the view

1. Select **Export CSV** or **Export HTML**.
2. In the Save As dialog, keep the name or type a new name. The folder is the `reports` folder of the site, for example `%LOCALAPPDATA%\AppPackagerData\sites\AB1\tools\dp-content-manager\reports`. With no site chosen, it is `Reports` beside the script. The name is `DPCM-DPs-<date>-<time>`.
3. Select **Save**. The log shows `Exported CSV:` and the path.

In a CSV file, a text value that a spreadsheet reads as a formula gets a single quote in front of it. A number, such as `-5`, stays as it is. The tool writes the file as UTF-8 and replaces an old file in one step, so an interrupted export keeps the old file. This applies to every CSV file that the tool writes.

![The window after an export](../images/dps-exported.png)

## Options and settings of this page

| Control | Effect |
|---|---|
| **Refresh** | Reads all data from the site. |
| Filter box and status list | Filter the grid. |
| **Export CSV**, **Export HTML** | Write the shown rows. |

## Limits

- The view reads the site when you refresh. It does not update by itself.
- The export has the rows that the filter shows.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| The grid is empty. | No refresh has run. | Select **Refresh**. |
| `Export CSV: nothing to export.` | The grid has no rows. | Select **Refresh** or clear the filter. |

## Links

- [Content](content.md)
- [Status Issues](status-issues.md)
