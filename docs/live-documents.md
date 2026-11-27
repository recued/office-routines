# Word and PowerPoint in OfficeRoutines

Use the OfficeRoutines pane to record text edits, fill a template from
data, or update a PowerPoint deck. Start with a saved local DOCX or PPTX
and connect its pane to the companion. Word requires WordApi 1.5.
PowerPoint requires PowerPointApi 1.4.
[Mac setup](macos-release.md#set-up-a-controlled-pilot) · [Windows pilot](portable-install.md#windows-office-test-panes)

## Prepare named text fields

### Word

Select text within one paragraph in the document body. Open
**Recipes → Record named text → Name selected text as a field**, enter a
unique name, and select **Name selection**. The pane selects the new
field for recording. Save the document to use the field in a template
job. You can also use editable, unbound plain-text controls with unique
tags.

### PowerPoint

Use the **Selection Pane** to give each text box or shape a name that's
unique in the presentation. Use top-level shapes with a single paragraph.
Keep the formatting uniform within each field and include sample text in
saved templates.

## Record and replay named text

1. Open **Recipes → Record named text**. Select the fields you plan to
   edit and start recording.
2. Edit the document and select **Stop and review**. Check the new values,
   name the recipe, and add an optional description of when to use it.
3. In **Saved recipes**, select the recipe and preview the values for
   your target.

| Target | How to apply |
| --- | --- |
| An open document | Choose **This document** and run the recipe. Save the verified edit in Office. |
| Saved DOCX or PPTX files | Choose compatible files with the same named fields. Close them in Office and select a new results folder. OfficeRoutines reopens and checks each copy before publishing the set. |

Recording captures the final single-line text in the fields you selected.
Each Office pane lists recipes for its own app. The CLI and MCP
`officeroutines_apply_recipe` tool can use the same recipe library.

```sh
ofrt job apply --preview standard-letter ./Draft.docx
ofrt job apply --output ./checked-letters standard-letter ./Draft.docx
ofrt job apply --excel /path/to/connection.json --document /path/to/Open.pptx update-title
```

## Fill a Word template or populate a deck

Create one copy of your template per source record.

1. Save the template in Office and open **Jobs** in the pane.
2. Choose a CSV file or a worksheet or table in a saved XLSX. Select a
   column with unique filenames and map the named fields to source columns.
3. Preview the file count and the first file's changes. Select **Create
   verified copies** and choose a new results folder.
4. Save the job to use the same mapping with another batch. Open it with
   the template in Office, or run it through the CLI or MCP with Office
   closed.

The copies carry through the parts of the template outside your mappings.

```sh
ofrt job run --output ./letters ./letter-template.job.json
```

## Build one PowerPoint deck from data

1. In PowerPoint, save a deck with one slide designed to repeat. Give each
   text shape you plan to fill a unique name on that slide.
2. Open **Jobs → Build one deck from data**. Choose the CSV or saved Excel
   data, select the slide, and map its text fields to columns.
3. Preview the slide count and the first record's changes. Select
   **Create verified deck** and choose a new PPTX path.
4. Save the job to use the same slide and mappings with another batch.

The generated slides take the template slide's place in source-row order.
The deck retains the slides before and after it. A repeat slide can include
text shapes, pictures, and speaker notes. Keep embedded charts and other
editable objects on the fixed slides.

```sh
ofrt job run --output ./quarterly-review.pptx ./branch-review.job.json
```

## Refresh a PowerPoint chart

1. Open **Jobs → Refresh a chart** on a saved deck. Choose a named chart
   and series.
2. Map a category column and a value column. Use one source row per
   category and nonnegative whole numbers for values.
3. Preview the values and create a verified deck copy.

A linked series needs a numeric row or column in the chart's embedded
XLSX workbook. OfficeRoutines checks the displayed values and the
matching workbook cells.

```sh
ofrt job run --output ./updated-deck ./chart-refresh.job.json
```
