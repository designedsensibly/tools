# Data Merge: Excel → DOCX

Create one Word document per spreadsheet record, or combine the
generated documents into a single Word file. The tool also supports
repeating sections sourced from multiple workbook sheets, image
replacement from URLs, and generated QR-code images.

## Contents

-   [What the program does](#what-the-program-does)
-   [Before you begin](#before-you-begin)
-   [Quick start](#quick-start)
-   [Preparing your spreadsheet](#preparing-your-spreadsheet)
-   [Preparing your Word template](#preparing-your-word-template)
-   [Using repeating sections and multiple
    sheets](#using-repeating-sections-and-multiple-sheets)
-   [Replacing images with spreadsheet
    URLs](#replacing-images-with-spreadsheet-urls)
-   [Generating QR codes](#generating-qr-codes)
-   [Program controls](#program-controls)
-   [Understanding the output](#understanding-the-output)
-   [URL presets and embedding the
    tool](#url-presets-and-embedding-the-tool)
-   [Troubleshooting](#troubleshooting)
-   [Technical notes](#technical-notes)

## What the program does

This is a browser-based mail-merge/data-merge utility. It takes:

1.  An Excel workbook (`.xlsx`, `.xls`, or `.xlsm`) or a CSV file.
2.  A Word document (`.docx`) containing merge placeholders and,
    optionally, repeating sections or image placeholders.

It fills the Word template with spreadsheet values. By default, it
creates a separate DOCX for each row in the selected primary sheet and
then combines successful documents into one DOCX. The program packages
its results into a ZIP download.

The merge runs in the browser. It does not require a server-side
document-generation service, although the page loads its JavaScript
libraries from public CDNs and image URLs must be reachable by the
browser.

## Before you begin

-   Use a modern browser with JavaScript enabled.
-   Keep the spreadsheet and Word template available on your computer.
-   Save the Word template as a `.docx` file. Legacy `.doc` files are
    not accepted.
-   Make sure the spreadsheet's first row contains column headers. The
    program uses those header names as template field names.
-   If you use images hosted online, make sure their URLs are publicly
    reachable and permit cross-origin browser requests (CORS). A URL
    that opens in a browser tab may still block programmatic fetching.
-   If you use multiple sheets for repeating sections, include a shared
    matching column in the primary sheet and each related sheet.

The page loads SheetJS, JSZip, Nunjucks, and qrcode-generator from CDNs.
An internet connection is therefore normally required to load the
application and its libraries. Once the page and libraries are loaded,
local spreadsheet and DOCX files are processed in the browser.

## Quick start

1.  Open the Data Merge page.
2.  Under **Excel Source**, choose your `.xlsx`, `.xls`, `.xlsm`, or
    `.csv` file.
3.  Under **DOCX Template**, choose your `.docx` Word template.
4.  If the workbook contains multiple sheets, choose the **Sheet** that
    contains the main records.
5.  Review the **Column Settings**:
    -   Choose a **Name Column** if you want each output file named from
        a spreadsheet value.
    -   If your template has repeating sections and the workbook has
        multiple sheets, enable **Find Repeating Sections** and choose
        the **Common Column** used to connect the sheets.
6.  Choose whether to combine the generated DOCX files. If combining,
    choose page breaks or a specified number of empty paragraphs between
    documents.
7.  Choose the image-cropping behavior if your template contains
    URL-based image placeholders.
8.  Click **Go**.
9.  Allow the process to finish and save the downloaded ZIP file.
10. Open the ZIP and review the individual documents, the combined
    document (if enabled), and `results.json`.

The **Go** button is enabled only after both a spreadsheet and a DOCX
template have been loaded and a primary sheet is available.

## Preparing your spreadsheet

### Supported file types

-   `.xlsx`
-   `.xls`
-   `.xlsm`
-   `.csv`

Each worksheet in an Excel workbook is read as a collection of records.
The first row is treated as the header row. Blank cells are read as
empty values. CSV files are treated as a single-sheet data source.

### Header names are merge-field names

The column headers must correspond to the names used in the Word
template.

For example, a spreadsheet like this:

  first_name   last_name   email                membership_level
  ------------ ----------- -------------------- ------------------
  Maya         Chen        maya@example.com     Gold
  Jordan       Lee         jordan@example.com   Standard

can be used with these placeholders in Word:

<pre><code>
&#123;&#123; first_name &#125;&#125;
&#123;&#123; last_name &#125;&#125;
&#123;&#123; email &#125;&#125;
&#123;&#123; membership_level &#125;&#125;
</code></pre>

Column names are case-sensitive in normal template expressions. Keep
headers simple and consistent, and avoid changing a header after
building the template.

### Nested fields with dotted headers

A header containing dots is interpreted as a nested data path. For
example:

  member.name   member.email
  ------------- ------------------
  Maya Chen     maya@example.com

can be referenced as:

<pre><code>
&#123;&#123; member.name &#125;&#125;
&#123;&#123; member.email &#125;&#125;
</code></pre>

The program also restructures dotted headers into nested objects when it
prepares each record. Do not use the same field path for conflicting
purposes.

### Empty or missing values

An undefined or null value normally renders as an empty string. A
missing field therefore does not necessarily stop document generation,
but it can leave a blank in the output. Check your headers and spelling
if an expected value is missing.

### Download a spreadsheet template from the loaded DOCX

After loading a DOCX template, the program can analyze its merge fields
and offer a matching spreadsheet template:

-   **Download XLSX Template** creates a workbook with a `Main` sheet
    and, when applicable, additional sheets for detected repeating
    sections.
-   In configurations where CSV sample generation is permitted and
    repeating sections do not require multiple sheets, the button may
    instead offer **Download Sample CSV**.

The generated sample is a header template, not a populated dataset. Add
your records beneath the headers, save the file, and load it as the
Excel Source.

For repeating sections, the generated workbook includes a shared
ID-style column in the main and repeating-section sheets. Use the same
value in that column to associate child rows with their parent record.
The program chooses an unused name such as `id`, `_id`, `key`, `_key`,
`row_id`, or a numbered `id_N` variant.

## Preparing your Word template

### Add ordinary merge fields

In Microsoft Word, type a placeholder wherever a spreadsheet value
should appear. Use double curly braces around the column name:

<pre><code>
Dear &#123;&#123; first_name &#125;&#125; &#123;&#123; last_name &#125;&#125;,

Your email address is &#123;&#123; email &#125;&#125;.
Your membership level is &#123;&#123; membership_level &#125;&#125;.
</code></pre>

When the program processes a record, it replaces each placeholder with
the matching value from that record.

The template engine is Nunjucks, which uses syntax similar to Jinja. In
addition to simple variables, you can use supported Nunjucks
expressions, conditionals, loops, and filters. For example:

<pre><code>
&#123;% if membership_level == "Gold" %&#125;
Thank you for being a Gold member.
&#123;% else %&#125;
Thank you for being a member.
&#123;% endif %&#125;
</code></pre>

Use the field names exactly as they appear in the spreadsheet. For
nested data, use dotted paths such as <code>&#123;&#123; member.name &#125;&#125;</code>.

**Tip:** Keep each template tag together in Word. The program includes a
repair step for many tags that Word has split across text runs in the
same paragraph, but tags are safest when entered as one continuous piece
of text. Avoid placing a template tag inside a paragraph that also
contains a drawing/image if you can.

### Template scope

The program renders the main document, Word headers, and Word footers.
Place merge fields in those locations if you want them populated. It
does not provide a general-purpose spreadsheet editor or a visual
template designer; edit the DOCX in Word or another DOCX editor.

### Sample DOCX controls

Depending on the page configuration, the template panel may show:

-   **Download Sample** --- downloads a basic sample DOCX.
-   **Use Sample Template** --- uses the generated sample template in
    the current session.

These controls are useful for testing the merge flow. A sample template
is not a substitute for your finished Word layout.

## Using repeating sections and multiple sheets

Repeating sections let one output document contain a variable number of
related items, such as line items, household members, event
registrations, or transactions.

### 1. Create a main sheet and a related sheet

For example, use a `Main` sheet for one row per order:

  order_id   customer_name
  ---------- ---------------
  1001       Maya Chen
  1002       Jordan Lee

Then use an `Items` sheet for the order's line items:

  order_id   item_name   quantity
  ---------- ----------- ----------
  1001       Notebook    2
  1001       Pen         4
  1002       Folder      1

The common field (`order_id` in this example) must exist in both sheets
and contain matching values. The primary sheet contains the parent
records; the related sheet contains the rows to repeat inside each
parent's document.

### 2. Add a loop to the Word template

Use a Nunjucks `for` loop. The loop variable is your choice; the
collection name should correspond to the related worksheet name:

<pre><code>
Order: &#123;&#123; order_id &#125;&#125;
Customer: &#123;&#123; customer_name &#125;&#125;

&#123;% for item in Items %&#125;
- &#123;&#123; item.item_name &#125;&#125; (Quantity: &#123;&#123; item.quantity &#125;&#125;)
&#123;% endfor %&#125;
</code></pre>

The program detects the loop and uses the fields referenced inside it to
identify the columns needed for that repeating section. Worksheet names
are matched to the loop collection path. Use simple, consistent names;
if a worksheet name contains spaces or punctuation, test the generated
sample workbook and template carefully.

### 3. Configure the repeating-section controls

After loading the workbook:

1.  Select the primary sheet (for example, `Main`).
2.  Leave **Find Repeating Sections** checked.
3.  Choose the **Common Column** (for example, `order_id`).
4.  Confirm that the related sheet uses the same common-column header
    and matching values.

When repeating-section matching is enabled, the program groups rows from
the primary sheet with related rows from the other sheets using the
common-column value. Each matching related row is made available to the
corresponding loop in the template.

If **Find Repeating Sections** is unchecked, or no common column is
selected, only the selected primary sheet is used. The program will not
attach records from other sheets to the primary records.

### 4. Nested repeating collections

The data-grouping logic supports dotted worksheet paths for nested
collection structures. For example, a sheet named `Items.Options` is
attached as a nested collection under `Items`. Nested loops can be
authored using the corresponding nested path in the template. The
sample-template analysis is designed primarily to identify top-level
repeating sections; test complex nested arrangements with a small
workbook before running a large merge.

### Matching behavior to remember

-   A primary row is the basis for one generated document.
-   Related rows are attached when their common-column value matches a
    primary row's value.
-   A related row whose key does not match any primary record is not
    used.
-   The same matching related rows can be associated with each primary
    row sharing that key.
-   If no common column is selected, the application uses only the
    primary sheet.

## Replacing images with spreadsheet URLs

You can replace an existing image in the Word template with an image
fetched from a URL or supplied as a data URL in the spreadsheet.

### Prepare the placeholder in Word

1.  Insert an image into the DOCX where the replacement should appear.
    This image acts as a placeholder and establishes the location and
    dimensions.

2.  Open the image's **Alt Text** settings in Word.

3.  Set the image's description (Alt Text) to the exact spreadsheet
    column name, such as:

    <pre><code>
    photo_url
    </code></pre>

4.  Add a `photo_url` column to the spreadsheet and place an image URL
    in each record.

The program checks the drawing's Alt Text description and name for a
matching field. It can also identify image placeholders while analyzing
the template and include their fields in the generated spreadsheet
template.

### URL values

The spreadsheet cell should contain either:

-   An `http://` or `https://` image URL; or
-   A `data:image/...` base64 data URL.

The program fetches each image during the merge and caches repeated URLs
for the duration of that run. Supported image types include PNG,
JPEG/JPG, GIF, BMP, and WebP. If the server does not provide a
recognizable image MIME type or file extension, the program falls back
to PNG handling; use a correctly served image URL for best results.

### Image sizing and cropping

The Word placeholder's dimensions and placement are retained. The **Crop
images to preserve aspect ratio** checkbox controls how the replacement
is fitted:

-   **Checked (default):** crops the source image to fill the
    placeholder's shape without distorting the image.
-   **Unchecked:** does not add the crop adjustment, so Word may stretch
    the image to fill the placeholder box.

The crop calculation centers the crop. It does not provide a focal-point
editor, so a face or important object near an edge may be cropped.
Adjust the placeholder shape or source image if necessary.

### Missing or inaccessible images

If a URL cannot be fetched, the program logs an image error and leaves
that placeholder unchanged. Common causes include an invalid URL, an
HTTP error, CORS restrictions, authentication requirements, or a server
that does not return image data.

## Generating QR codes

The program can replace an existing Word image placeholder with a QR
code generated from a spreadsheet field or from fixed text.

### Prepare the placeholder

1.  Insert an image into Word where the QR code should appear.

2.  Open its Alt Text settings.

3.  Put a QR instruction in the image's description or name using this
    format:

    <pre><code>
    fg=RRGGBB bg=RRGGBB &#123;&#123; qr_url &#125;&#125;
    </code></pre>

    Replace `RRGGBB` with six hexadecimal digits for the foreground and
    background colors. Replace `qr_url` with the spreadsheet column to
    encode.

Example:

<pre><code>
fg=000000 bg=FFFFFF &#123;&#123; registration_url &#125;&#125;
</code></pre>

The value in `registration_url` will be encoded in the generated QR
code.

### QR instruction format

<pre><code>
fg=RRGGBB[AA] bg=RRGGBB[AA] [round] &#123;&#123; field_name &#125;&#125;
</code></pre>

-   `fg=` sets the foreground/module color.
-   `bg=` sets the background color.
-   Colors accept six hexadecimal digits (`RRGGBB`) or eight
    (`RRGGBBAA`). The optional final pair in an eight-digit value is the
    alpha/transparency value.
-   `round` is optional. Include it to request rounded outer corners.
-   <code>&#123;&#123; field_name &#125;&#125;</code> identifies the spreadsheet value to encode.
    Dotted field names are supported.
-   The QR field can also be written as literal text instead of a
    placeholder, in which case that literal text is encoded.

Example with transparency and rounded corners:

<pre><code>
fg=172554E6 bg=FFFFFF00 round &#123;&#123; registration_url &#125;&#125;
</code></pre>

In this example, the foreground is a partially transparent dark blue and
the background is transparent.

### QR output behavior and recommendations

-   QR codes are generated as PNG images.
-   The program uses medium QR error correction.
-   The QR code is sized based on the Word placeholder dimensions, with
    a high-resolution target.
-   If the placeholder is not square, the QR image is padded to match
    its aspect ratio so the QR modules remain square.
-   QR codes should have sufficient contrast and physical size to scan
    reliably. Test the final printed or displayed document with a phone
    before distributing it.
-   If the spreadsheet field is empty, the placeholder is left unchanged
    and a message is written to the log.

## Program controls

### Excel Source

  -----------------------------------------------------------------------
  Control                             What it does
  ----------------------------------- -----------------------------------
  **Choose File**                     Loads an Excel workbook or CSV
                                      file.

  **Sheet**                           Selects the primary worksheet when
                                      the workbook has more than one
                                      sheet. The row count is shown
                                      beside each sheet name.

  **Download XLSX Template / Download Appears after a DOCX template is
  Sample CSV**                        loaded, when enabled by the page
                                      configuration. Creates headers
                                      based on the template's detected
                                      fields.
  -----------------------------------------------------------------------

### Column Settings

  -----------------------------------------------------------------------
  Control                             What it does
  ----------------------------------- -----------------------------------
  **Find Repeating Sections**         Enables or disables matching
                                      related rows from other sheets.
                                      This control appears for
                                      multi-sheet workbooks.

  **Common Column**                   Chooses the shared key used to
                                      match rows between the primary and
                                      related sheets.

  **Name Column**                     Uses a value from the primary
                                      record as the filename for that
                                      record's DOCX. If not selected,
                                      index-based names are used.
  -----------------------------------------------------------------------

### DOCX Template

  -----------------------------------------------------------------------
  Control                             What it does
  ----------------------------------- -----------------------------------
  **Choose File**                     Loads the Word `.docx` template.

  **Crop images to preserve aspect    Enables centered image cropping to
  ratio**                             the placeholder's shape. Checked by
                                      default.

  **Download Sample**                 Downloads a basic sample DOCX when
                                      sample downloads are enabled.

  **Use Sample Template**             Switches to the sample template for
                                      the current session when available.
  -----------------------------------------------------------------------

### Join DOCX Files

  -----------------------------------------------------------------------
  Control                             What it does
  ----------------------------------- -----------------------------------
  **Combine into a single document**  When checked (default), combines
                                      all successfully generated DOCX
                                      files into `joined.docx`.

  **By page break**                   Starts each document's content on a
                                      new page in the combined document.
                                      Selected by default.

  **By N newlines**                   Inserts the specified number of
                                      empty Word paragraphs between
                                      documents. The numeric value is
                                      limited in the interface to 0--100.

  **Sort by**                         Sorts the primary records before
                                      generation using a selected
                                      primary-sheet column.
                                      Numeric-looking values are sorted
                                      numerically when both values are
                                      numeric; otherwise values are
                                      compared as text.
  -----------------------------------------------------------------------

Uncheck **Combine into a single document** to omit the combined
document. Individual DOCX files are still generated and included in the
ZIP.

### Go, Cancel, and progress

-   **Go** starts the merge. It becomes available when the required
    files are loaded.
-   While processing, the Go button is replaced by **Cancel**.
-   **Cancel** requests that processing stop. The current document may
    finish before the program stops; it is not an instant interruption
    of an in-progress render.
-   The progress bar shows record progress during individual document
    generation.
-   The detailed progress text and log are normally hidden. They are
    shown when debug mode is enabled through the URL.
-   Errors are recorded in the results log and, where possible, the
    failed record's DOCX template is accompanied by diagnostic
    information in `results.json`.

## Understanding the output

The program downloads a ZIP archive named approximately:

<pre><code>
PrimarySheetName - SpreadsheetName.zip
</code></pre>

The archive contains:

<pre><code>
output.zip
├── docx/
│   ├── record-one.docx
│   ├── record-two.docx
│   └── ...
├── joined.docx        (only when combining is enabled and joining succeeds)
└── results.json
</code></pre>

### Individual DOCX files

Each successful primary record produces one DOCX file in the `docx`
folder. If **Name Column** is selected, the value from that column is
used as the filename. Otherwise, files use sequential names such as
`doc_000001.docx`.

Characters that are invalid in common filenames are replaced, and a
`.docx` extension is added.

### Combined DOCX

If combining is enabled, the program joins the successful individual
documents in their processing order (after any selected sort). It
inserts either a page break or the configured number of empty paragraphs
between documents.

If an individual record fails, successful records can still be included
in the combined file. If the join itself fails, the individual files and
the error details are still packaged.

### results.json

The JSON file records the success or error status for each generated
document and for the combined document. When a document render fails,
diagnostic information may also be included under `docxDebug`. This file
is useful for identifying which records need attention.

## URL presets and embedding the tool

The page accepts configuration values in either the URL query string
(`?key=value`) or the URL hash (`#key=value`). Query-string and hash
parameters are read together. Parameter names are case-insensitive. URL
presets are useful when embedding the tool or creating a preconfigured
link for a particular workflow.

Values containing spaces or special characters must be URL-encoded. For
example, encode spaces as `%20`.

### Loading arguments from a text file

Instead of putting every setting in the link, you can store them in a
`.txt` file and give the page only that file's URL:

<pre><code>
https://example.com/data-merge.html#https://example.com/args.txt
</code></pre>

The file holds the arguments exactly as you would write them after the
page address. For example, `args.txt` could contain:

<pre><code>
#hide=dc&amp;debug&amp;xlsx=https://example.com/data.xlsx
</code></pre>

The page then behaves as if it had been opened with those arguments.

-   The `.txt` URL must be the only argument, after either `#` or `?`.
    If anything else is supplied, such as
    `?debug#https://example.com/args.txt`, the file is not loaded.
-   The URL's path must end in `.txt` (not case-sensitive). It may have
    its own query string, such as `args.txt?v=2`. Everything after that
    `?`, including any `&`, is treated as part of the file's URL.
-   The URL can be absolute or relative to the page (`#args.txt`). A
    percent-encoded absolute URL also works.
-   The leading `#` or `?` inside the file is optional.
-   Line breaks and tabs in the file are removed, so you can split a
    long argument string over several lines. You still need `&amp;` between
    arguments.
-   Encoding rules are the same as in a link. For example, a `&amp;` inside
    a value must be written as `%26`.
-   Relative `docx` and `xlsx` URLs in the file are resolved against the
    page's address, not the text file's.
-   The file cannot point to another arguments file.
-   A file on a different site must permit cross-origin requests
    (CORS). If it cannot be loaded, the page shows an error and uses
    its default settings.

### Loading files automatically

  Parameter   Meaning
  ----------- ------------------------------------------------------
  `docx`      URL of a DOCX template to load automatically.
  `xlsx`      URL of an Excel/CSV data file to load automatically.

The file URLs must be fetchable by the page. Cross-origin URLs may
require appropriate CORS headers. If automatic loading succeeds, the
corresponding file picker panel can optionally be hidden with the `hide`
setting.

Example:

<pre><code>
https://example.com/data-merge.html?docx=https%3A%2F%2Fexample.com%2Ftemplate.docx&amp;xlsx=https%3A%2F%2Fexample.com%2Fdata.xlsx
</code></pre>

### Merge settings

  -----------------------------------------------------------------------
  Parameter               Values                  Meaning
  ----------------------- ----------------------- -----------------------
  `combine`               `0` or `1`              Disable or enable
                                                  combined output.

  `joinmode`              `pagebreak` or          Choose the separator in
                          `newlines`              the combined DOCX.

  `joincount`             integer                 Number of empty
                                                  paragraphs between
                                                  documents when
                                                  `joinmode=newlines`.

  `repeating`             `0` or `1`              Disable or enable
                                                  repeating-section
                                                  matching.

  `sheet`                 sheet name              Select the primary
                                                  worksheet.

  `common`                column name             Set the common matching
                                                  column.

  `name`                  column name             Set the output filename
                                                  column.

  `sort`                  column name             Set the primary-record
                                                  sort column.

  `crop`                  `0` or `1`              Disable or enable image
                                                  cropping.
  -----------------------------------------------------------------------

Example:

<pre><code>
?combine=1&amp;joinmode=pagebreak&amp;repeating=1&amp;sheet=Main&amp;common=order_id&amp;name=customer_name&amp;sort=customer_name&amp;crop=1
</code></pre>

### Interface customization

  Parameter   Meaning
  ----------- ------------------------------------------------------
  `title`     Changes the main heading and browser document title.
  `xtitle`    Changes the Excel panel title.
  `dtitle`    Changes the DOCX panel title.
  `gotext`    Changes the Go button label.
  `xhelp`     Displays custom help text in the Excel panel.
  `dhelp`     Displays custom help text in the DOCX panel.

For example:

<pre><code>
?title=Create%20Letters&amp;xtitle=Recipient%20Data&amp;dtitle=Letter%20Template&amp;gotext=Generate%20Letters
</code></pre>

### Hiding interface sections

Use `hide` with one or more of the following letters:

  -----------------------------------------------------------------------
  Letter                              Hides
  ----------------------------------- -----------------------------------
  `j`                                 Join DOCX panel.

  `x`                                 Excel file panel, but only when an
                                      `xlsx` URL is supplied.

  `d`                                 DOCX file panel, but only when a
                                      `docx` URL is supplied.

  `i`                                 Image-cropping control and its
                                      hint.

  `c`                                 Column Settings panel, subject to
                                      the program's repeating-section
                                      configuration logic.
  -----------------------------------------------------------------------

Example:

<pre><code>
?hide=jxdvi
</code></pre>

The letters can be combined in one value. The `x` and `d` flags do not
hide their file panels unless the corresponding file is being loaded
from a URL.

### Sample controls

The `samples` parameter controls which sample-download features are
available:

  Value     Excel sample   DOCX sample
  ------- -------------- -------------
  `0`                 No            No
  `c`                CSV           Yes
  `x`               XLSX           Yes
  `d`                 No           Yes
  `cd`               CSV           Yes
  `xd`              XLSX           Yes
  `dc`               CSV           Yes
  `dx`              XLSX           Yes

If omitted, the default is equivalent to `xd` (XLSX and DOCX samples
enabled). When a template contains detected repeating sections, CSV
sample generation is automatically switched to XLSX because repeating
data needs multiple sheets.

### Debug mode

Add `debug` to the URL to show the detailed progress text and processing
log:

<pre><code>
?debug=1
</code></pre>

Debug mode is useful for diagnosing missing values, inaccessible images,
template-rendering errors, and join failures. Remove the parameter or
set `debug=0` to return to the normal interface.

### Complete preset example

<pre><code>
https://example.com/data-merge.html?docx=https%3A%2F%2Fexample.com%2Fletter.docx&amp;xlsx=https%3A%2F%2Fexample.com%2Frecipients.xlsx&amp;sheet=Main&amp;name=last_name&amp;combine=1&amp;joinmode=pagebreak&amp;crop=1&amp;hide=xd&amp;title=Letter%20Generator&amp;gotext=Create%20Letters
</code></pre>

This example loads both files, uses the `Main` sheet, names individual
documents from `last_name`, combines successful documents with page
breaks, enables image cropping, hides the file-selection panels, and
customizes the page title and action button.

## Troubleshooting

### The Go button is disabled

-   Confirm that both the spreadsheet and DOCX template have loaded.
-   If the workbook has multiple sheets, make sure a primary sheet is
    selected.
-   If you are using a preset URL, confirm that the file URLs loaded
    successfully. Check debug mode for loading errors.

### Settings from an arguments file are not applied

-   Make sure the `.txt` URL is the only argument in the link.
-   If an error is shown, check that the URL is correct and that its
    server permits cross-origin (CORS) requests.
-   Add `&amp;debug` inside the file to see which data and template files
    are loaded.

### A merge field appears blank

-   Confirm that the spreadsheet header matches the placeholder name.
-   Check spelling, capitalization, and punctuation.
-   Confirm that the selected primary sheet contains the field.
-   For a repeating field, make sure it is inside the correct loop and
    that the related sheet has the expected columns.
-   Check whether the spreadsheet cell itself is empty.

### A repeating section is empty

-   Confirm that **Find Repeating Sections** is checked.
-   Select the correct primary sheet.
-   Choose the correct **Common Column**.
-   Make sure the common-column header exists in both sheets and that
    the values match exactly.
-   Confirm that the loop collection name in the DOCX corresponds to the
    related sheet name.
-   Try downloading the generated XLSX template to see which sheet and
    headers the program detects.

### An image does not change

-   Confirm that the image is an actual image placeholder in the DOCX.
-   Check that its Alt Text description or name contains the correct
    column name.
-   Confirm that the corresponding cell contains a valid `http(s)` image
    URL or `data:image/...` URL.
-   Check whether the image host blocks cross-origin requests or
    requires authentication.
-   Enable debug mode and inspect `[IMG ERR]` messages.

### A QR code does not appear

-   Check the Alt Text syntax carefully. It must begin with `fg=` and
    `bg=` followed by valid six- or eight-digit hexadecimal colors.
-   Make sure the optional `round` keyword, if used, appears before the
    data field.
-   Confirm that the field name matches the spreadsheet header and that
    the cell is not empty.
-   Ensure the QR instruction is in the image's Alt Text description or
    name, not merely in nearby document text.

### The template fails to render

-   Check that every <code>&#123;% for %&#125;</code> has a matching <code>&#123;% endfor %&#125;</code> and every
    <code>&#123;% if %&#125;</code> has a matching <code>&#123;% endif %&#125;</code>.
-   Check for misspelled variable names and malformed Nunjucks tags.
-   Avoid splitting template tags across separate Word paragraphs.
-   Use a small test spreadsheet and enable debug mode to isolate the
    problem.
-   Review `results.json` for the failed record's error and diagnostic
    context.

### The combined document fails but individual files exist

-   Open the individual DOCX files in the ZIP to confirm that rendering
    succeeded.
-   Review the join error in `results.json`.
-   Try page-break mode if newline mode fails, or reduce the number of
    inserted empty paragraphs.
-   Complex Word features, section layouts, headers, footers, and
    relationships can make document joining more complicated than
    generating individual files.

### A download does not start

-   Check whether the browser blocked the download.
-   Allow downloads for the page and try again.
-   Check available disk space and browser download settings.
-   For large workbooks or many image-heavy documents, try a smaller
    batch first.

## Technical notes

-   The application is a single HTML page with client-side JavaScript.
-   Spreadsheet parsing is handled by SheetJS.
-   DOCX files are read and written as ZIP packages using JSZip.
-   Template expressions are rendered with Nunjucks.
-   QR codes are generated in the browser using qrcode-generator and
    rendered to PNG.
-   The application scans and updates the main Word document, headers,
    and footers. It also updates image relationships and content-type
    declarations when replacement images use a different format.
-   Image downloads are cached by URL for the duration of one run; the
    cache is cleared when a new run starts.
-   The program creates a ZIP archive containing successful individual
    DOCX files, an optional joined DOCX, and a JSON results report.

## Privacy and data handling

Spreadsheet rows and the DOCX template are processed in the browser by
this page. The program does not include an application-specific upload
step for those local files. However, if a template references remote
images, the browser requests those image URLs from their hosting
servers. The page also loads its dependencies from third-party CDNs.
Consider these network requests when working with confidential data, and
use trusted hosting and approved environments.

## Suggested first test

Before generating a large batch:

1.  Make a copy of your real DOCX template.
2.  Use two or three spreadsheet rows.
3.  Include one repeating section if applicable.
4.  Include one ordinary image and one QR placeholder if you plan to use
    those features.
5.  Run the merge with debug mode enabled.
6.  Open every output and test the QR code with a phone.
7.  Only then run the full dataset.
