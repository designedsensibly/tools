# Data Merge: Excel → DOCX

A browser based tool that uses spreadsheet rows to generate Word documents from a `.docx` template. It can create one document per record, optionally combine the results, and package the output in a ZIP file.

## Use

1. Open `main.html` in a modern browser.
2. Choose an Excel (`.xlsx`, `.xls`, `.xlsm`) or CSV file.
3. Choose a DOCX template. The template can use Nunjucks style fields such as `{{ first_name }}` and repeating sections such as `{% for item in items %}...{% endfor %}`.
4. If the spreadsheet has multiple sheets or the template has repeating sections, review the available sheet, matching, and naming options.
5. Choose whether to combine generated documents. Combined output can use page breaks or a specified number of newlines; records can also be sorted by a column.
6. Select **Go**. The browser downloads a ZIP containing generated documents, an optional `joined.docx`, and `results.json` with processing results.

The page also offers sample template downloads. A DOCX template can be used to create a spreadsheet header template; loaded spreadsheet data can be used to generate a basic DOCX sample. For image placeholders, set an image's Alt Text in Word to the name of a data column containing an image URL. The crop option controls whether images are cropped to the placeholder shape or stretched to fit.

## Manual data entry

When the loaded template supports manual entry, **Enter Manually** opens an editor. Add or delete rows, edit cells, drag rows to reorder them, and select a column heading for bulk fill or a default value for future rows. Manual rows are used as the data source when you run the merge.

## URL configuration

Options can be supplied in the page query string or hash fragment. The app can also read arguments from a `.txt` URL used as the sole query or hash argument. URL values should be percent encoded as needed.

| Parameter | Purpose |
| --- | --- |
| `docx` | URL of a DOCX template to load |
| `xlsx` or `csv` | URL of spreadsheet data to load |
| `sheet` | Primary sheet name |
| `common` | Common column used to match rows across sheets for repeating sections |
| `repeating=0|1` | Enable or disable matching across sheets |
| `name` | Column to use for generated document names |
| `sort` | Column used to sort records |
| `combine=0|1` | Disable or enable the combined document (enabled by default) |
| `joinmode=pagebreak\|newlines` | Separator for the combined document |
| `joincount=N` | Number of newlines when `joinmode=newlines` |
| `crop=0|1` | Stretch images when `0`; crop to preserve aspect ratio when `1` (default) |
| `hide=...` | Hide UI sections using flags: `j` join, `x` Excel, `d` DOCX, `i` image options, `v` repeating controls, `c` column settings, `m` manual entry |
| `samples=...` | Control sample downloads; `0` disables them, and `x` / `d` allow spreadsheet / DOCX samples (default allows both) |
| `title`, `xtitle`, `dtitle` | Set the page, spreadsheet panel, or DOCX panel title |
| `xhelp`, `dhelp` | Show help text under the spreadsheet or DOCX selector |
| `gotext` | Change the run button label |
| `debug=1` | Show progress and diagnostic log text |

Example:

```text
main.html?docx=https%3A%2F%2Fexample.com%2Ftemplate.docx&xlsx=https%3A%2F%2Fexample.com%2Fdata.xlsx&combine=1&joinmode=pagebreak
```

## Dependencies

`main.html` loads SheetJS, JSZip, Nunjucks, and qrcode-generator from public CDNs. A network connection is needed to load these libraries and to fetch files provided by URL. Locally selected files are processed in the browser.
