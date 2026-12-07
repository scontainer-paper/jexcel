# JExcel web application

## Run

From the repository root:

```bash
uv sync --locked
uv run --locked jexcel-web
```

Open http://127.0.0.1:8765. The interface and diagnostics are in English.
The Python service and all JavaScript assets run locally. No CDN, external AI
service, or DocumentServer is required. The grid uses vendored Tabulator 6.3.1
under the MIT license in `static/vendor/LICENSE.tabulator`.

The default server binds to loopback. This is a local, single-user application;
authentication and multi-user access control must be added before exposing it
to a public network. Override the listening port or storage location with:

```bash
uv run --locked jexcel-web --port 8765 --data-dir /path/to/workbooks
```

## Workflow

1. Paste JSON Schema. The field tree refreshes while editing. Review the list
   of removed or changed keywords and download the effective schema if needed.
2. Choose **Preserve empty values and null** and **Scalar arrays in one cell (@)**
   independently, then select **Generate Excel template**. Worksheets, grouped headers, scalar
   columns, array index columns, and inter-sheet links are derived automatically.
   Required fields have red asterisks. Numeric bounds, text length/format rules,
   and array size limits appear beneath their field names in the headers.
3. Double-click a cell to edit. Paste rectangular blocks from Excel. Scalar
   enums, Booleans, states, and existing parent references offer suggestions.
   **Open entries** opens an array's worksheet. **Add row** opens the parent
   selector for a new child entry. The current item index remains editable.
4. Errors highlight their cells and appear in the left sidebar. Selecting
   or hovering over an error cell shows its cause and suggested correction in a
   nearby bubble. Corrections remove the bubble; Escape dismisses it. Click an
   error address in the summary to open its worksheet, cell, and bubble. Undo and
   redo apply a pasted block as one transaction.
5. **Validate & export JSON** checks the current data, opens a preview, and offers
   a single record, records keyed by ID, or a list of records. Confirmation
   revalidates the saved revision before downloading the complete JSON.

**Download blank template** downloads the generated `.xlsx` with headers and empty
input rows, for offline filling. **Download filled Excel** includes the current
cells and entered values, even when errors remain.
**Import Excel** reads the native JExcel workbook and exposes data errors for
correction. Modified headers, formulas, missing worksheets, and a mismatched
schema are rejected before replacing the draft.

Downloaded Excel files retain the same required markers and header rules as the
editor. Scalar `enum` and `const` choices become native Excel validation lists,
including choices for nested fields and array elements. Long lists and choices
containing commas are stored in a hidden list worksheet. Whole-array constraints
apply to the array as a whole; they are not converted into item dropdowns.
The original unannotated JExcel headers remain importable.

### Example data

**Load example schema** inserts the bundled schema into the schema editor.
**Generate example data** works with the schema currently supplied by the user.
It generates 1–20 records in a new workbook and opens it in the editor. Existing
workbooks are preserved; **Return to previous workbook** restores the workbook
that was open before generation.

Generation first tries to populate optional fields, nested arrays, and distinct
heterogeneous alternatives. Every result must satisfy the effective schema,
including whole-array enums, unique items, tuple positions, `contains` counts,
formats, and other static constraints. Schema-provided examples or defaults
are used only when valid. The generated Excel is read back and checked for exact
JSON equality before opening. Downloading its cells produces `example-data.xlsx`;
downloading the blank version produces `blank-template.xlsx`.

The generator uses a bounded search with hypothesis-jsonschema. Tuple syntax is
translated for the search library, while the original Draft 2020-12 validator
accepts or rejects every proposed value. It runs in a separate process with a
20-second limit. Conflicting constraints or failure to find a representable value
produce an error instead of invalid example data. The open workbook is retained.
If the schema requires empty or null values, enable **Preserve empty values and
null** so the generated Excel can preserve them.

Array worksheets always use explicit indices. Sorting the displayed rows or
reordering rows in Excel does not change array order. Excel row numbers in the
editor identify saved worksheet coordinates; they are not array positions.

Drafts are saved to SQLite after each accepted edit, including invalid data.
New installations store the database at `~/.local/share/jexcel/projects.sqlite3`.
Existing installations continue using their saved database under `~/.local/share/dcexcel`.
The browser
remembers the last workbook ID and offers **Resume saved workbook** after a
refresh or service restart. Pending saves are shown explicitly. A failed save
retains the edit queue and offers **Retry saving**. Revision checks prevent one
tab from silently overwriting another tab's changes.

## Schema profile

The effective schema uses JSON Schema Draft 2020-12. Supported structures are
explicitly named object properties, scalar types, arrays, nested arrays, tuples
with `prefixItems`, and finite `oneOf`, `anyOf`, and `allOf` combinations.

Static validation rules include:

- `enum`, `const`, and `type`;
- `minimum`, `maximum`, `exclusiveMinimum`, `exclusiveMaximum`, `multipleOf`;
- `minLength`, `maxLength`, `pattern`, and the standard formats listed in `policy.py`;
- `required`, `minProperties`, `maxProperties`, `propertyNames`;
- `minItems`, `maxItems`, `uniqueItems`, `contains`, `minContains`, `maxContains`.

Rules apply to reconstructed data, including entire objects and arrays.
For example, `enum: [[1, 2], [3]]` restricts the whole array; it does not mean
that each element independently selects from those arrays. Finite array enums
can also supply the item structure when `items` is absent.

All object schemas are closed: `additionalProperties` is always `false`.
References and definition containers, conditionals, negation, dependencies,
pattern-based properties, unevaluated-field rules, and unsupported extensions
are removed with their JSON Pointer locations shown in the UI. Enum/const
values are data and are never traversed as schema keywords. A removed reference
that leaves a field without a finite type must be replaced with its explicit
structure before generation. Unknown `format` names produce a schema error
rather than silently disabling their validation.

Boolean `false` is allowed for forbidden fields or tuple tails. The root must
describe a fillable record. Historical tuple `items: [...]` is converted to
`prefixItems`. Supply Draft 2020-12 schemas for other keyword semantics.

With **Preserve empty values and null** selected, optional State cells preserve
empty objects, arrays, strings, and null separately from missing fields. Ordinary
values leave State blank. Turning this option off uses the engine's simplified
empty-value semantics and keeps all array indices explicit.

With **Scalar arrays in one cell (@)** selected, one-dimensional arrays of a
single scalar type use one cell, for example `1.2@1.4@1.6`. Headers show the
element type and separator, such as **Number list (@)**. Object arrays and
heterogeneous arrays retain their worksheets; a homogeneous scalar list nested
inside an object or another array can use the compact cell format. Errors show
the item number and its value, and highlight that value within the cell.
Opening the cell editor selects the offending item for replacement.
Item constraints and whole-array
constraints are checked after each edit. The selected format is preserved in
saved drafts, generated examples, and downloaded Excel workbooks.

For text containing `@`, quote that item: `alpha@"a@b"` represents two strings.
Double an embedded quote inside a quoted item. Empty tokens and unquoted `null`
represent null; `""` represents an empty string. The schema determines whether
those values are allowed. A blank cell remains unfilled; with State enabled,
`emptyArr` explicitly records an empty array.

## Validation and feedback

Every child row, including blank rows, shows **Select parent**. It opens the
original parent worksheet in a modal, with all data columns, nested headers, and
row numbers. The current parent is selected and can be confirmed without creating
an edit. Selecting another parent updates the target row and its descendants in
one undoable operation. Array order follows explicit indices; moving an entry
appends it to the destination and closes the gap in an otherwise continuous
source array. Empty or duplicate parent identifiers cannot be selected.

**Open entries** only navigates: it never creates data. **Add row** focuses an
unused row and opens parent selection on child worksheets. Cancelling leaves the
workbook unchanged. **Delete entry** previews the selected entry and linked rows
to be removed, then removes them together and closes the resulting index gap.
Deleting the last item records an empty array when State columns are available.
Undo restores the complete operation, including child rows and indices.

Cell dropdowns list all options independently of the current text. Outside edit
mode, Delete and Backspace clear the selected cells as one undoable operation;
inside an editor they retain normal text-editing behavior.
Clicking a row number selects that row's data cells; Delete or Backspace clears
them without deleting linked entries. **Delete entry** removes the entry and its
descendants together.
Undo and Redo are disabled when unavailable. Ctrl/Cmd+Z and Ctrl/Cmd+Shift+Z
operate on workbook edits outside text editing. Undo and Redo return to the
affected worksheet and highlight the edited cell.

Error cards show the worksheet, clickable cell addresses, the problem, and its
correction. Additional context is collapsed under **Details**. Missing identifiers
on the same child row share one card with a **Select parent** action. Cell-address links within each message open and highlight the corresponding
cell and its nearby error bubble. The sidebar is hidden when there are no errors.
It expands horizontally with a short animation, uses at most 25% of the viewport
width, and scrolls internally. The worksheet keeps its vertical position throughout
opening and closing, and regains the full width after errors are corrected.
Related missing references are grouped beneath duplicate numbers in the same
record and array group. Users can expand the affected rows and open the linked
worksheet. These instructions do not change values automatically.

The browser Worker maintains indexes for row keys and parent references. It
reports structural changes without blocking the editing thread. These findings
are provisional while the canonical check is running.

Each edit transaction is also sent to the local Python service. The service
uses `ExcelHandler.read_tables`, which shares the XLSX importer's reconstruction,
structure checks, schema validation, and worksheet error coordinates. It does
not write and reopen an XLSX for each edit. The response replaces provisional
findings only when its revision matches the current editor state. The same
validator gates the final JSON download.

The online profile currently allows 100 worksheets, 500 columns per worksheet,
100,000 rows per worksheet, and two million allocated cells per workbook.

## Array position semantics

Scalar-only item sheets allow null gaps with or without State. Sheets whose item
structures include objects or arrays allow null gaps only without State. The
server supplies this policy as `nullGaps`; both browser validators use it. A child
row must still reference an existing parent. A keyed blank scalar row retains a
null at its explicit position, including the final position. The original schema
validates the completed JSON. **Delete entry** removes one logical position and
shifts later indices by one, preserving other gaps; clearing a row leaves a null
position when a later index remains.
