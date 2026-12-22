# Excel to DOCX Data Merge

Open `main.html` in a modern browser to generate one Word document per row of a spreadsheet. A DOCX template supplies the layout and fields. Additional worksheets can supply repeating lists for each record. The app can also replace pictures with images from URLs or generate QR codes.

The page loads SheetJS, JSZip, Nunjucks and qrcode-generator from CDNs, so an internet connection is normally required. Remote files and images must be accessible to the browser and permit cross-origin requests (CORS). For local development, you can serve this directory with `python3 -m http.server` and open `http://localhost:8000/main.html`.

On load, the app looks for `readme.html` beside the HTML file or in the app
directory, then tries `README.md` if it is unavailable. A **?** link appears
at the top right when either file is found and opens it in a new tab. If neither
is available, the link stays hidden. Use `hide=r` to skip the lookup.

To generate the HTML version, open [convert-readme-to-html.html](./convert-readme-to-html.html),
select `README.md`, and click **Save readme.html**. Place the downloaded file
beside the app. The converter runs locally and supports common Markdown
including headings, lists, tables, links and fenced code blocks.

## Using the interface

1. Under **DOCX Template**, choose a `.docx` file containing the fields described below.
2. Under **Excel Source**, choose an `.xlsx`, `.xls`, `.xlsm` or `.csv` file. The URL parameters can load these files automatically.
3. For a workbook with multiple sheets, choose the **Main Sheet**. Leave **Find Repeating Sections** checked and select the **Common Column** shared by the main and detail sheets. Uncheck it to use only the selected sheet.
4. In **Column Settings**, optionally select a **Name Column** for the individual DOCX filenames. The default uses numbered names.
5. If relevant, choose **Crop images to preserve aspect ratio**. Checked images fill the placeholder by cropping as needed. Unchecked images stretch to fit.
6. Under **Join DOCX Content**, optionally include a combined document. Choose a page break or a number of newlines between documents, and optionally select a **Sort by** column. Sorting controls the processing order, including the combined document.
7. Select **Download DOCX Files** (or the label set by `gotext`). The downloaded ZIP contains individual files in `docx/`, `joined.docx` if requested and successfully created, and `results.json` with processing results. **Cancel** stops further processing; the app can still export completed documents.

### Samples and manual entry

- After loading a DOCX, use the Excel Source dropdown **▾ → Download XLSX Template** to get a workbook with headers inferred from the template. Fill in the rows and load it as your source. Sample options can be controlled with the `sample` URL parameter.
- With data loaded, use the DOCX Template dropdown **▾ → Download Sample** to download a generated DOCX, or **Use Sample Template** to use it in the app. Samples reflect the selected data and grouping settings.
- For templates with detected fields and no detected repeating sections, the Excel Source dropdown **▾ → Enter Manually** lets you enter data directly. Add or delete rows, drag rows to reorder them, and select a column heading to fill all cells, fill blanks or set a default for new rows. Select **Save** to return to the main controls. **Clear Data** clears manual entries and fixed column defaults after confirmation.

For templates without repeating sections, the Excel Source dropdown also offers **Download CSV Template**. Use the × beside either file picker to clear its selection. Selecting a spreadsheet disables manual entry until the selection is cleared. If manual data exists, choosing a file first asks for confirmation. Canceling the file picker preserves the data. Help buttons marked ? show explanations on hover or click. Click elsewhere to dismiss pinned help.

## Creating a DOCX template

Create a normal Word document and save it as `.docx`. Put Nunjucks expressions in the text where values should appear. Use column names exactly as they appear in the sheet header row.

| Template text | Meaning |
| --- | --- |
| `{{ Customer }}` | Insert the value of the `Customer` column. |
| `{{ customer.name }}` | Read a nested value from a dotted column such as `customer.name`. |
| `{{ get(__row__, "Order Number") }}` | Read a main-sheet column with spaces or other characters unsuitable for a simple variable. |
| `{{ Amount \| default("N/A") }}` | Apply a Nunjucks filter to a value. |
| `{% if Paid == "Yes" %}Paid{% else %}Due{% endif %}` | Conditionally include text. |

The app renders Nunjucks in the document body and numbered headers and footers. Undefined fields generally render blank. Keep each tag together and use consistent formatting inside it. The app attempts to repair tags split across Word text runs in ordinary paragraphs, but complex formatting can still cause errors. Automatic field detection recognizes simple variable paths and the `get` forms shown here; more complex expressions may need manually supplied workbook headers.

### Repeating sections

Use a `for` block over the detail sheet name and reference the current item inside it:

```jinja
{% for item in Items %}
{{ item.Description }} — {{ item.Quantity }}
{% endfor %}
```

Here `Items` is a worksheet name, and `Description` and `Quantity` are its column headers. A dotted sheet name can represent a nested path, such as `Order.Items`. Nested loops can also iterate a list on the current item when the data structure provides one. The workbook grouping described below attaches matching detail rows to each main record.

Place the block around the content to repeat. For a Word table, a practical layout is to put the opening tag in a row above the data row and the closing tag in a row below it, with the item fields in the data row. Remove unwanted spacing or borders from the tag rows and check the rendered result. Nunjucks operates on the underlying Word XML, so complex layouts should be tested with a small workbook first.

To access a column with spaces in a loop, use `{{ get(item, "Item Description") }}`. For a sheet name that cannot be expressed as a variable path, use `{% for item in (get(__row__, "Line Items") or []) %}` and close it with `{% endfor %}`. The `get` helper reads a key from an object and returns an empty string when it is absent.

### Replace a picture

1. Insert a placeholder picture in Word and size it to the desired output box.
2. Open its **Alt Text** settings and set the description to the column name, for example `PhotoURL` or `{{ PhotoURL }}`.
3. Put an accessible `https://` or `http://` image URL, or a `data:image/...` URL, in that column. The app replaces the picture for each record. If no usable source is found, the placeholder remains.

The app also checks the picture name for a matching source. A literal image URL in the description or name can be used for every record. For reliable sample generation, use a simple field name in the description. Unnamed placeholders can be assigned generated names such as `image_1` during analysis, but explicitly naming them makes the mapping clearer.

### Generate a QR code

Insert and size a placeholder picture, then set its alt-text description to a QR instruction. For example,

```text
fg=000000 bg=FFFFFF {{ TrackingURL }}
```

The app generates a PNG QR code from the `TrackingURL` column. Use `round` after the colors for rounded modules, or provide literal text after the colors for a fixed code.

```text
fg=123456 bg=FFFFFF round {{ TrackingURL }}
fg=000000 bg=FFFFFF https://example.com
```

Colors accept six hexadecimal digits for RGB or eight for RGBA, with an optional `#` prefix. Keep the order `fg=...`, `bg=...`, optional `round`, then the field expression or literal data. A missing or blank field leaves the placeholder unchanged. Use strong contrast and test scanning at the final printed size.

## Building a workbook with repeating data

Use the first row of each sheet for unique column headers. Put one record per row on the main sheet and one detail per row on each repeating sheet. Include the same key column on every sheet that should match. Use a stable, nonblank key and keep its formatting consistent across sheets, especially for IDs with leading zeroes. Formatting those cells as text is a useful precaution.

For the template below,

```jinja
Order {{ OrderID }} for {{ Customer }}
{% for item in Items %}
{{ item.Description }} × {{ item.Quantity }}
{% endfor %}
```

Create these sheets.

**Main**

| OrderID | Customer |
| --- | --- |
| A100 | Ada |
| A101 | Lin |

**Items**

| OrderID | Description | Quantity |
| --- | --- | --- |
| A100 | Notebook | 2 |
| A100 | Pen | 3 |
| A101 | Folder | 1 |

Select `Main` as the sheet, `OrderID` as the common column, and optionally `OrderID` as the name column. The first document gets two items and the second gets one. Detail rows without a matching main key are ignored. Duplicate main keys are processed with the same matching details. Use unique filenames to avoid overwriting entries in the ZIP.

Each additional sheet name becomes a list on the main record. Match the sheet name to the loop path, respecting spelling and case. Excel limits sheet names to 31 characters and disallows certain characters. A CSV has only one sheet and cannot hold separate repeating sheets. The generated XLSX sample includes a suggested common ID column and a sheet for each detected repeating path.

## URL parameters

### Configuration helper

Open [config-helper.html](./config-helper.html) in a browser. Its inputs start
with the defaults from `main.html`. Change any setting to see the encoded
configuration hash update immediately. Settings at their defaults are omitted.
Use **Copy text** to copy the hash for appending to `main.html`, or **Download
TXT** to save it as `settings.txt`. **Reset defaults** restores the initial
values. Each setting has a **Default** button. Sample Options and Hide Controls
also offer **Select All** and **Deselect All**, with one **Default** button for
each group. The helper runs locally and needs no installation.

The helper follows the main app's Excel Source, Column Settings, DOCX Template
and Join DOCX Content panels. Text, appearance, visibility and sample settings
are below those panels. Enter either a spreadsheet or CSV URL in **Spreadsheet
URL**. The helper writes it using `xlsx`; the main app also accepts `csv` as an
alias when `xlsx` is absent.

To use a downloaded file, host it alongside the app and open
`main.html#settings.txt`. The browser must be able to fetch the file. File URLs
opened directly from disk may be restricted by the browser, so use a local web
server if needed. The helper uses the canonical names `sat` and `sample` for
their aliases. The danger saturation checkbox adds the `d` suffix to `sat`.

Pass settings after `?`, after `#`, or in both. Parameters are parsed as URL-encoded key/value pairs separated by `&`. Keys are case-insensitive. Hash parameters are applied after query parameters, so the hash wins for duplicate keys. A hash may also start with `#?`. Encode values containing `&`, `#`, spaces or other special characters with `encodeURIComponent` or `URLSearchParams`.

```text
main.html?title=Order%20Merge&sheet=Main&common=OrderID&name=OrderID
main.html#theme=dark&debug=1
main.html?xlsx=orders.xlsx&docx=order.docx#sheet=Main&common=OrderID
```

### Named presets

Use `preset` in the query or hash to load a named text file from the
`presets/` directory beside the app.

```text
https://example.com/merger/main.html#preset=samplepreset
https://example.com/merger?preset=samplepreset
```

Both URLs load `https://example.com/merger/presets/samplepreset.txt`.
For an HTML filename, the app removes the filename first. A directory URL
with or without a trailing slash is treated as the app directory.

The preset file uses the same format as an arguments file. For example,
`presets/samplepreset.txt` could contain

```text
#title=Order%20Merge&xlsx=orders.xlsx&docx=order.docx&sheet=Main
```

Settings supplied directly in the URL override matching preset keys. Query
and hash precedence still applies, with the hash winning for duplicate keys.
Presets are loaded one level deep. Relative file URLs inside a preset resolve
relative to the app page. The browser must be able to fetch the preset file.

### Files and data

| Parameter | Values and behavior |
| --- | --- |
| `xlsx` | URL to a spreadsheet. Supports the same formats as the file picker, including CSV. |
| `csv` | URL to a CSV or spreadsheet. `xlsx` takes precedence if both are present. |
| `docx` | URL to a DOCX template. |
| `sheet` | Main worksheet name. |
| `common` | Common column header used to match detail rows. |
| `name` | Main-sheet column used for individual DOCX filenames. |
| `sort` | Main-sheet column used to sort records. |
| `repeating` | Enable or disable matching across sheets. `0`, `false` and `off` disable it. Default is enabled. |

File URLs may be absolute or relative to the page. Use publicly reachable URLs or a server configured to allow the browser to fetch them. Do not put secrets in the page URL. Loading files does not start the merge automatically.

### Output and interface

| Parameter | Values and behavior |
| --- | --- |
| `combine` | Include the combined DOCX. `0`, `false` or `off` disables it. Default is enabled. |
| `joinmode` | `pagebreak` (default) or `newlines`. |
| `joincount` | Integer number of newlines for `joinmode=newlines`. Default is 2. |
| `crop` | Crop images to preserve aspect ratio. `0`, `false` or `off` stretches images instead. Default is enabled. |
| `title` | Page heading and browser title. |
| `xtitle`, `dtitle` | Excel Source and DOCX Template panel titles. |
| `gotext` | Label for the Download DOCX Files button. |
| `xhelp`, `dhelp` | Help text shown under the respective file picker. |
| `theme` | `light` / `l` or `dark` / `d`. Other values use the browser's preferred color scheme. |
| `hue`, `danger` | Numeric CSS hue values for the main and danger colors. Defaults are 30 and 0 respectively. |
| `sat` (or `saturation`) | Scales the saturation of the interface colors by a number from 0 to 100. The current default is 70. Danger colors stay unchanged unless the number ends in `d` (case insensitive). For example, `#sat=25` turns a 20% saturation into 5%, and `?sat=50d` also halves danger saturation. `sat` takes precedence if both names are supplied. |
| `debug` | Show progress text and log. Presence enables it except for `0` or `false`. |
| `sample` (or `samples`) | Controls sample buttons. `0` disables all samples. Otherwise, use any combination of `x` for XLSX, `c` for CSV and `d` for DOCX. Each letter independently enables its option. The default is `xcd`. If both parameter names are supplied, `sample` takes precedence. Permitted Excel sample options remain visible and are disabled until a DOCX is analyzed. CSV is also disabled for templates with repeating sections because it cannot contain multiple sheets. |
| `hide` | Concatenate flags to hide controls, as described below. |

The `hide` flags are `j` for the Join panel, `x` for the Excel panel when `xlsx` or `csv` is supplied, `d` for the DOCX panel when `docx` is supplied, `i` for image crop controls, `c` for Column Settings, `m` for manual entry and clearing manual data, and `r` to skip README discovery and hide its link. With `c`, the column panel can still appear when a repeating template needs a common column and none was specified in the URL. Hiding a control does not change its setting. Hidden options are removed from view, and a dropdown is hidden when it has no visible options.

### Arguments file

As an alternative, make the sole query or hash argument a URL ending in `.txt`, for example `main.html#settings.txt` or `main.html?https://example.com/settings.txt`. The app fetches the file and parses its contents as query/hash arguments. The file may contain a leading `?` or `#`; without one, the content is treated as hash arguments. Line breaks and tabs are removed before parsing. Separate settings with `&`, not newlines.

```text
title=Order%20Merge&xlsx=orders.xlsx&docx=order.docx&sheet=Main&common=OrderID&name=OrderID
```

URLs inside the arguments file are resolved relative to the page, not the arguments file. The arguments file must allow browser fetching and CORS when hosted on another origin.
