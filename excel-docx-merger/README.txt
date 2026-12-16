================================================================================
DATA MERGE: EXCEL → DOCX
README / USER GUIDE
================================================================================

This tool takes a spreadsheet (Excel or CSV) and a Word template (.docx), and
produces one DOCX per row — optionally combined into a single document. It
supports repeating sections, image replacement, QR code generation, and
hyperlinks.

--------------------------------------------------------------------------------
QUICK START
--------------------------------------------------------------------------------

1. Prepare your spreadsheet (Excel .xlsx, .xls, .xlsm, or .csv).
   - The first row must be a header row. Column names are what you reference
     in the template.
   - One row = one output document (unless you use repeating sections).

2. Prepare your Word template (.docx) with {{ field }} placeholders.
   - See "TEMPLATE SYNTAX" below.

3. Load both files in the tool.
   - Excel Source panel → Choose File.
   - DOCX Template panel → Choose File.
   - If your spreadsheet has multiple sheets, pick the primary sheet and
     (optionally) a common column to join sheets for repeating sections.

4. Click "Go".
   - You get a .zip containing:
     - docx/        — one .docx per row
     - joined.docx  — all rows combined (if "Combine" is checked)
     - results.json — per-row status (true or an error message)

--------------------------------------------------------------------------------
TEMPLATE SYNTAX (NUNJUCKS)
--------------------------------------------------------------------------------

The template uses Nunjucks templating. Anything between {{ }} is replaced
with the value of the named column for the current row.

  {{ name }}            → the value of the "name" column
  {{ contact.email }}   → nested lookup (column named "contact.email", or
                          "contact" object with "email" key)
  {{ price | round(2) }} → filters work (upper, lower, title, round, etc.)

Conditionals and loops use {% %}:

  {% if status == "active" %}Active{% endif %}
  {% for item in items %}{{ item.name }}{% endfor %}

Supported syntax:
  {{ field }}                  simple lookup
  {{ field | filter }}         filters (upper, lower, title, trim, round, ...)
  {% if cond %}...{% endif %}  conditionals
  {% for x in list %}...{% endfor %}  loops (see REPEATING SECTIONS)

IMPORTANT: use STRAIGHT quotes (" and '), not curly quotes (" " or ' ').
Word's autocorrect converts straight quotes to curly quotes as you type.
Nunjucks cannot parse curly quotes. See "WORD PROOFING" below.

--------------------------------------------------------------------------------
FIELD NAMES AND COLUMN MATCHING
--------------------------------------------------------------------------------

- Column names are case-sensitive. {{ Name }} ≠ {{ name }}.
- Use underscores instead of spaces in column names for reliability:
  "first_name" rather than "First Name".
- Dots in column names create nested objects. A column "contact.email"
  and a column "contact" with sub-key "email" both resolve to
  {{ contact.email }} in the template.
- If a column is missing, {{ field }} renders as empty (no error).
  Use {{ field | default("fallback") }} to set a fallback.

--------------------------------------------------------------------------------
REPEATING SECTIONS
--------------------------------------------------------------------------------

If your spreadsheet has multiple sheets, you can use them to fill repeating
sections in the template. This is how you produce one document with a list
of related items (e.g. an invoice with line items).

HOW IT WORKS
------------

1. The PRIMARY sheet has one row per output document. It might have columns
   like id, customer_name, invoice_date.

2. One or more SECONDARY sheets have multiple rows per document, linked
   to the primary sheet by a shared column (usually "id").

   Example:
     Primary sheet "Main":
       id | customer_name | invoice_date
       1  | Alice         | 2025-01-15
       2  | Bob           | 2025-01-16

     Secondary sheet "items":
       id | description | quantity | price
       1  | Widget      | 3        | 9.99
       1  | Gadget      | 1        | 19.99
       2  | Service     | 1        | 49.99

3. In the template, reference the secondary sheet inside a loop:

   Customer: {{ customer_name }}
   Invoice date: {{ invoice_date }}

   {% for item in items %}
     {{ item.description }}   qty {{ item.quantity }}   ${{ item.price }}
   {% endfor %}

   The loop variable ("item") is arbitrary — pick any name. The list name
   ("items") must match the secondary sheet's name exactly.

HOW THE JOIN HAPPENS
--------------------

- In the tool, choose the "Common Column" — the column shared between the
  primary and secondary sheets. Usually "id".
- Rows in secondary sheets are matched to primary rows by the value of
  the common column. All matching rows become the list in the loop.
- The "Find Repeating Sections" checkbox (on by default) enables this.
  Uncheck to use only the primary sheet (loops will render empty).

NESTED LOOPS
------------

You can have nested repeating sections:

  {% for order in orders %}
    Order #{{ order.id }}
    {% for line in order.lines %}
      {{ line.product }} — {{ line.quantity }}
    {% endfor %}
  {% endfor %}

For this, name the secondary sheet "orders.lines" (dot notation). The tool
splits sheet names on dots to build nested objects.

IMPORTANT:
- Secondary sheet names become the loop list names. Avoid spaces or special
  characters in sheet names; use letters, digits, and underscores.
- If a primary row has no matching secondary rows, the loop renders empty
  (not an error).

--------------------------------------------------------------------------------
IMAGES
--------------------------------------------------------------------------------

You can replace a placeholder image in the template with an image from a URL.

HOW IT WORKS
------------

1. In your template, insert any image (a placeholder). It can be any size
   or shape — the output image is scaled to fit the placeholder's box.

2. Right-click the image → View Alt Text (or Format Picture → Alt Text).
   Set the Description to the name of the spreadsheet column that contains
   the image URL.

   Example: if the column is "photo_url", set the Alt Text to:
     photo_url

3. In the spreadsheet, put the image URL in that column:
   photo_url
   https://example.com/alice.jpg
   https://example.com/bob.png

4. When you run the tool, the placeholder is replaced with the fetched image.
   The image keeps the placeholder's size, position, and text wrapping.

FORMATS
-------

Supported: PNG, JPG/JPEG, GIF, BMP, WebP. The format is determined from the
HTTP Content-Type header, or from the file extension if no header is present.

If the fetched image's format differs from the placeholder's original format
(common: placeholder is PNG, fetched is JPG), the tool creates a new media
file with the correct extension and updates the relationship. The
[Content_Types].xml is patched to declare the new extension.

CROP TO PRESERVE ASPECT RATIO
-------------------------------

The "Crop images to preserve aspect ratio" checkbox controls what happens
when the fetched image's aspect ratio differs from the placeholder's box:

- Checked (default): the image is cropped (using Word's <a:srcRect>) so it
  fills the box without distortion. Parts of the image are cut off.
- Unchecked: the image is stretched to fill the box. No cropping, but the
  image may look distorted if the aspect ratios differ.

FORMAT STRETCHING
-----------------

The placeholder's size is taken from the DOCX (<wp:extent cx="..." cy="..."/>).
The image is always scaled to that extent. To change the output size, resize
the placeholder in Word before saving the template.

DATA URLS
---------

Image URLs can be data URLs (base64-encoded inline images):
  data:image/png;base64,iVBORw0KG...
This works the same as an HTTP URL, without the network fetch.

CACHING
-------

During a single run, images are cached by URL. If two rows reference the
same URL, it's fetched once. The cache is cleared at the start of each run.

--------------------------------------------------------------------------------
QR CODES
--------------------------------------------------------------------------------

You can replace a placeholder image with a QR code generated from a URL
(or any text) in the spreadsheet.

HOW IT WORKS
------------

1. Insert a placeholder image in your template (any image).

2. Set its Alt Text to the QR directive:

     fg=RRGGBB bg=RRGGBB round {{ qr_url }}

   - fg=    foreground colour (QR modules), 6 or 8 hex digits
   - bg=    background colour, 6 or 8 hex digits
   - round  optional — rounds the QR corners
   - {{ qr_url }}  the column containing the QR content (URL or text)

   Examples:
     fg=000000 bg=FFFFFF round {{ qr_url }}
     fg=FF0000 bg=FFFF00 {{ qr_url }}
     fg=FFFFFF bg=00000000 {{ qr_url }}    ← white QR on transparent bg
     fg=00000080 bg=FFFFFF {{ qr_url }}    ← half-transparent black QR

3. Put the QR content in the named column:
   qr_url
   https://example.com/alice
   https://example.com/bob?x=1

4. Run the tool. The placeholder is replaced with a PNG QR code.

COLOURS AND TRANSPARENCY
------------------------

- 6 hex digits: RRGGBB (e.g. FF0000 = red). Alpha is 255 (opaque).
- 8 hex digits: RRGGBBAA. The last two digits are alpha (00 = transparent,
  FF = opaque). Example: FF000080 = 50% transparent red.
- Alpha on bg=00000000 (transparent background) produces a QR with no
  background fill — useful when overlaying on a coloured surface.
- The QR is saved as PNG, so transparency is preserved.

ROUND CORNERS
-------------

"round" rounds the outer corners of the QR image (not the individual modules).
Without "round", the QR includes a 1-module quiet zone (border) around the
modules. With "round", there's no quiet zone — the corners of the QR itself
are rounded, which means scanners may have a slightly harder time finding the
finder patterns if there's no surrounding white space. Use with care.

For maximum scannability, omit "round" and ensure the placeholder has some
white margin around it.

SIZE AND RESOLUTION
-------------------

The QR's pixel resolution is computed from the placeholder's size:

  targetSize = min(placeholder_width, placeholder_height) / 3048
  clamped to 300–1600 pixels

3048 EMU = 1 pixel at 300 DPI. So a 1-inch placeholder → target 300 px;
a 4-inch placeholder → target 1200 px.

The actual canvas is module-aligned: the QR module count plus border is
rounded up to an integer scale, so the PNG is often slightly larger than the
target (e.g. 315 px instead of 300) and every module is an exact integer
number of pixels. Word then scales the image down to the placeholder size,
so edges stay crisp at any display DPI.

ASPECT RATIO PADDING
--------------------

QR codes are square. If the placeholder is not square (e.g. 2in × 1in), the
QR is padded to match the placeholder's aspect ratio using the background
colour (or transparent if bg alpha = 0). The QR itself stays square and
centered; the sides are filled.

QR codes are NOT cropped — cropping would cut off modules. The "Crop images"
checkbox does not apply to QR codes.

ERROR CORRECTION
----------------

QR codes use error correction level M (about 15% damage tolerance). This is
the standard level for general use. Level M allows scanning even if a small
part of the QR is damaged or obscured.

EMPTY VALUES
------------

If the QR column is empty for a row, the placeholder is left unchanged and a
log message is written:
  [QR] No value for field "qr_url" — placeholder left unchanged.

--------------------------------------------------------------------------------
HYPERLINKS
--------------------------------------------------------------------------------

You can insert clickable hyperlinks into the document using the link()
directive.

SYNTAX
------

  {{ link(url, text) }}
  {{ link(url) }}
  {{ link(url, text, tooltip) }}

Arguments:
  - url:     a column name (unquoted) or a fixed string (quoted)
  - text:    a column name (unquoted) or a fixed string (quoted).
             Optional; if omitted, the URL itself is displayed.
  - tooltip: optional third argument — a hover tooltip (quoted string)

EXAMPLES
--------

Both arguments from columns:
  {{ link(url, text) }}
    → target = url column, display = text column

Fixed URL, column text:
  {{ link("https://www.example.com", text) }}
    → target = https://www.example.com, display = text column

Column URL, fixed text:
  {{ link(url, "Click here") }}
    → target = url column, display = "Click here"

Fixed both:
  {{ link("https://www.example.com", "Click here") }}

URL as display text:
  {{ link(url) }}
    → target = url column, display = url column

With tooltip:
  {{ link(url, text, "Opens in a new window") }}

Computed text:
  {{ link(url, "View " + name) }}

QUOTES
------

- Quoted strings are literals: link("https://x.com", "Click") uses the
  literal string "Click".
- Unquoted identifiers are column lookups: link(url, text) looks up the
  columns named "url" and "text".
- Quotes always mean literal. A column named "text" is still looked up with
  {{ text }} (no quotes); "text" (quoted) is the string "text".

VALIDATION
----------

- If url is empty, no hyperlink is created — the display text is written
  as plain text instead.
- Empty or missing text falls back to the URL as the display text.

FORMATTING
----------

Hyperlinks render blue and underlined by default (via Word's "Hyperlink"
character style). If the template does not define this style, the tool adds
a minimal one to word/styles.xml.

Surrounding formatting is preserved: if the {{ link(...) }} is bold, the
rendered link is bold + blue + underlined. The surrounding run properties
(bold, italic, font size, etc.) are copied to the hyperlink run.

MAILTO AND TEL
--------------

Non-HTTP URLs work: mailto:, tel:, ftp:, etc. Example:
  {{ link("mailto:alice@example.com", "Email Alice") }}
  {{ link("tel:+15551234567", "Call us") }}

--------------------------------------------------------------------------------
JOINING
--------------------------------------------------------------------------------

The "Combine into a single document" option merges all output DOCX files into
one joined.docx.

JOIN MODES
----------

- By page break: each record starts on a new page.
- By N newlines: each record is separated by N empty paragraphs. N can be 0
  (no separation) to 100.

SORTING
-------

"Sort by" sorts the records before joining (and before numbering in the zip).
Sort uses the value of the chosen column. Numeric values sort numerically;
everything else sorts lexicographically.

HOW JOINING WORKS
-----------------

The first record's DOCX is the base package. Each subsequent record's body is
appended to the base's <w:body>. Images and hyperlinks from later records are
copied into the base package with fresh relationship IDs, and the r:id /
r:embed references in the copied body are rewritten to point at the new IDs.

Caveats:
- The first record's styles, headers, footers, and page setup are used for
  the whole joined document.
- Each record's own headers/footers are not carried over (only the body
  content is joined).
- If the first record's document has a section break / page orientation, the
  joined document uses that for all records.

--------------------------------------------------------------------------------
SAMPLE TEMPLATES
--------------------------------------------------------------------------------

Two sample buttons help you build a template:

"Download XLSX Template"
  Generates a spreadsheet with one column per template field. Fill it in and
  load it as your data source. Headers are auto-detected from the loaded DOCX
  template. Works for {{ field }}, {% for x in items %} (one sheet per loop),
  image placeholders (Alt Text = column name), and QR placeholders (the QR
  field name becomes a column).

"Use Sample Template"
  Generates a minimal DOCX with one paragraph per field, using the first row
  of your loaded spreadsheet. Useful as a starting point.

"Download Sample"
  Downloads the generated sample as a .docx (without using it).

--------------------------------------------------------------------------------
WORD PROOFING (THE "IGNORE" TRICK)
--------------------------------------------------------------------------------

Word's spell-check and grammar-check can break {{ ... }} tags by splitting
them into multiple XML runs. This manifests as errors like:

  Template render failed: parseSignature: expected comma after expression

You can work around this in the template, or let the tool handle it.

IN WORD
-------

1. When Word flags part of a {{ ... }} tag with a red or blue squiggle:
   - Right-click the flagged text → "Ignore Once" or "Ignore All".
   - Word will stop treating that span as prose and, on save, will collapse
     the split runs back into a single run.

2. Re-save the DOCX. The next run will succeed.

This works because "Ignore" tells Word the text is not a spelling/grammar
issue — the re-serialiser merges the run and the tag becomes intact again.

TO AVOID THE PROBLEM ENTIRELY
-----------------------------

- Author template tags in a plain-text editor (Notepad, VS Code) and paste
  them into Word with "Paste as Plain Text" (Ctrl+Shift+V or
  Paste → Keep Text Only).
- Or select the tag text → Review → Language → Set Proofing Language →
  check "Do not check spelling or grammar".
- Or temporarily disable "Check spelling as you type" while authoring.

THE TOOL'S DEFENSES
-------------------

The tool does several things to make splitting harmless:

1. Strips <w:proofErr> markers before rendering. These markers (spellStart,
   spellEnd, gramStart, gramEnd) are inserted by Word's proofing engine and
   can break the tag if not removed.

2. Merges split {{ ... }} tags in each paragraph before Nunjucks renders.
   If a tag was split across multiple <w:t> elements, the tool reassembles
   them into one <w:t>.

   Caveat: the merge skips paragraphs containing a <w:drawing> element
   (image, shape, or text box) between the text runs that form the tag —
   merging would lose the drawing. If Word split a tag in the same paragraph
   as an image, the merge doesn't happen and the tag stays broken. In that
   case, use the "Ignore" trick or put the link on its own paragraph.

3. Normalizes smart quotes inside {{ ... }} and {% ... %} tags. Word's
   autocorrect converts straight quotes to curly quotes; Nunjucks cannot
   parse curly quotes. The tool replaces curly quotes with straight quotes
   inside tags only (the visible text is untouched).

If you still get the error after these defenses, the debug helper (if
present) prints the ~240 characters around the offending position.

--------------------------------------------------------------------------------
FILE NAMING
--------------------------------------------------------------------------------

Output filenames are based on the "Name Column" (under Column Settings):

- If a Name Column is selected, each DOCX is named after that column's value
  for the row, sanitized: characters like <>:"/\|?* are replaced with "_",
  and trailing dots/spaces are removed.
- If no Name Column is selected, files are named doc_000001.docx,
  doc_000002.docx, etc. (6-digit zero-padded index).

Dots in the name are replaced with underscores, so "John Smith" becomes
"John_Smith.docx" and "Jane.Doe" becomes "Jane_Doe.docx".

FILENAME COLLISIONS
-------------------

If two rows produce the same filename after sanitization, the second one
overwrites the first in the zip. Use a Name Column with unique values to
avoid this.

--------------------------------------------------------------------------------
ERROR HANDLING
--------------------------------------------------------------------------------

Per-row errors are recorded in results.json:

  {
    "docx": {
      "doc_000001": true,
      "doc_000002": "Template render failed in word/document.xml: ...",
      "doc_000003": true
    }
  }

- true: successful render
- string: error message (the row failed)

Errors don't stop the run — the tool continues with the remaining rows.
Failed rows are skipped from joined.docx.

Common errors:
- "Template render failed": syntax error in the template (see PROOFING)
- "Template has no word/document.xml": not a valid .docx
- "[IMG ERR] ...": image fetch or QR generation failed
- "[LINK] Could not convert marker": link tag was inside a field code or
  text box; move it to a plain paragraph

--------------------------------------------------------------------------------
URL PARAMETERS
--------------------------------------------------------------------------------

You can pre-load files and settings from the URL:

  ?docx=https://example.com/template.docx   load the DOCX template
  ?xlsx=https://example.com/data.xlsx       load the data spreadsheet
  ?sheet=Main                               primary sheet
  ?common=id                                common column for joining sheets
  ?name=full_name                           name column for filenames
  ?sort=last_name                           sort column
  ?combine=0|1                              0 = one zip per file, 1 = join
  ?joinmode=pagebreak|newlines              join separator
  ?joincount=N                              newlines count (joinmode=newlines)
  ?repeating=0|1                            enable repeating sections
  ?crop=0|1                                 crop images (1) or stretch (0)

Both the query string and the hash work: ?docx=... and #docx=... are
equivalent. The query string takes precedence if both are present.

Example:
  merge.html?xlsx=https://example.com/data.xlsx&docx=https://example.com/tpl.docx

--------------------------------------------------------------------------------
LIMITATIONS
--------------------------------------------------------------------------------

- One template per run. To run multiple templates, run the tool multiple
  times.
- No formula evaluation in XLSX: formulas are read as their cached values.
  If a formula's cached value is missing or stale, the output uses the stale
  value. Re-save the spreadsheet in Excel to refresh the cached values.
- Dates come through as strings in the spreadsheet's locale format. If a
  different format is needed, compute it in Excel before loading.
- No document protection / read-only output.
- No PDF export (client-side only).
- No filter / limit / offset for testing large datasets.
- Image fetching uses browser fetch; URLs that block CORS or require auth
  will fail. Data URLs work without fetch.
- No timeout on image fetches. A slow URL can hang the run indefinitely.
- Templates with multiple styles of the same document part are not handled
  specially (only the base part's styles are used when joining).

--------------------------------------------------------------------------------
SUPPORTED NUNJUCKS FILTERS
--------------------------------------------------------------------------------

Standard Nunjucks filters are available inside {{ ... }}:
  upper, lower, title, trim, round, abs, default, replace, join, length,
  first, last, reverse, sort, batch, groupby, dump, escape, safe, ...

Example:
  {{ name | upper }}
  {{ price | round(2) }}
  {{ bio | default("(no bio)") }}
  {{ url | replace("http://", "https://") }}

--------------------------------------------------------------------------------
QUICK REFERENCE
--------------------------------------------------------------------------------

Template placeholders:
  {{ field }}                                 simple lookup
  {{ nested.field }}                          nested lookup
  {% for x in items %}...{% endfor %}         repeat a block per item
  {% if cond %}...{% endif %}                 conditional
  {{ field | filter }}                        apply a filter
  {{ link(url, text) }}                       hyperlink
  {{ link(url, text, tooltip) }}              hyperlink with tooltip

Image Alt Text:
  photo_url                                   URL image placeholder
  fg=RRGGBB bg=RRGGBB {{ qr_url }}            QR placeholder
  fg=RRGGBB bg=RRGGBB round {{ qr_url }}      QR, rounded corners
  fg=RRGGBBAA bg=RRGGBBAA {{ qr_url }}        QR with alpha (8-digit hex)

Sheet naming:
  Main                                        primary sheet
  items                                       loop list (sheet name)
  orders.lines                                nested loop (dot path)

Buttons:
  Excel Source → Choose File                  load spreadsheet
  DOCX Template → Choose File                 load template
  Download XLSX Template                      header-only spreadsheet from template
  Use Sample Template                         minimal DOCX from first row
  Download Sample                             download generated sample
  Go                                          run the merge
  Cancel                                      stop the run

Outputs:
  docx/<name>.docx                            one per row
  joined.docx                                 combined (if Combine is on)
  results.json                                per-row status

================================================================================
END OF README
================================================================================