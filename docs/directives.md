# Template language reference

This is the author-facing reference for the currently executable template language. It documents what the implementation supports now. Features proposed in [`../SPEC.md`](../SPEC.md) but not implemented are listed separately at the end.

## Tags at a glance

| Syntax | Kind | Purpose |
| --- | --- | --- |
| `{{ expression }}` | Output tag | Evaluate a value and place it in the cell. |
| `{% for item in items %}` | Opening directive | Start a rectangular repeated block. |
| `{% endfor %}` | Closing directive | Mark the bottom-right corner of a repeated block. |
| `{% if condition %}` | Opening directive | Start the true rectangle of a conditional block. |
| `{% else %}` | Branch directive | End the true rectangle and introduce the false rectangle. |
| `{% endif %}` | Closing directive | Mark the bottom-right corner of a conditional block. |
| `{% region %}` | Opening directive | Start an explicit vertical layout boundary. |
| `{% endregion %}` | Closing directive | Mark the bottom-right corner of a region. |

Output tags use `{{ ... }}`. Directives use `{% ... %}`. Output tags produce values; directives control rectangular worksheet structure and are removed from the rendered cells.

## Spatial authoring rules

Structural tags are paired by their coordinates rather than by a block name.

1. Put the opening directive in the top-left cell of the intended rectangle.
2. Put the matching closing directive in the bottom-right cell.
3. The opening directive must be the first non-whitespace template token in its cell.
4. The closing directive must be the last non-whitespace template token in its cell.
5. Both boundary cells remain part of the rendered body after directive text is removed.
6. Nested rectangles must be completely contained by their parent.
7. Sibling rectangles must be disjoint; they may not partially overlap.
8. Marker geometry must produce exactly one interpretation. The compiler reports ambiguous layouts instead of guessing.

A one-cell block is legal when the opening directive appears before the closing directive in the same cell:

```text
{% for city in cities %}{{ city }}{% endfor %}
```

There are no required `id=` attributes in the current language.

## Output expressions

An output tag evaluates an expression:

```text
{{ invoice.number }}
```

When the expression is the cell's only content, the engine preserves its native scalar type, such as a number, boolean, date, or blank.

When literal text is mixed with an expression, the result is text:

```text
Invoice {{ invoice.number }}
```

A collection cannot be written directly to a scalar cell. Use a `for` block to repeat cells, or use `join` when the desired result really is one text value.

### Missing output values

A missing name, mapping property, or index is different from a present `null`. By default, an
unhandled missing value reports `E1301` and the render returns no plan or workbook. The caller may
set `missing_output` to one of three `MissingOutputPolicy` values:

| Policy | Result for a missing `{{ ... }}` output tag |
| --- | --- |
| `error` | Default. Report fatal `E1301`. |
| `blank` | Substitute a blank and report nonfatal warning `W1301`. |
| `preserve` | Keep the exact original tag substring, including braces and spacing, and report nonfatal warning `W1301`. |

For a sole output tag, `blank` writes `None`, so the destination is an ordinary blank Excel cell
with the source presentation. In mixed text, it contributes an empty string:

```text
Reference: {{ missing_reference }}
```

With `blank`, that cell becomes `Reference: `. With `preserve`, it remains
`Reference: {{ missing_reference }}`. Other literal text and successful output tags in the same cell
are unaffected.

The policy handles a compound output expression as one complete tag. If `missing_price` is absent in
this expression, no partial arithmetic result is emitted:

```text
{{ quantity * missing_price }}
```

`blank` blanks that whole tag. `preserve` retains the whole exact substring. For example, the
noncanonical spacing in `{{  quantity * missing_price  }}` is also retained exactly.

Use `default(...)` when the template author knows the intended fallback:

```text
{{ customer.phone | default("—") }}
```

`default` consumes the missing value before the output policy, so it produces the fallback without
`W1301`. A present `null` does not select the fallback and otherwise keeps its existing behavior.

The same policy handles an unavailable `{% for ... %}` collection: an absent name, key, or index,
or a present `null` collection. `error` reports fatal `E1301` for missing and `E1303` for null.
`blank` produces one source-sized block with every authored material cell blank; `preserve` keeps
every cell's exact authored value, including directive and output tags. Both retain formatting,
merges, and neighboring cell positions under every shift mode. The body is not evaluated. A missing
collection warns with `W1301`; a null collection warns with `W1302` at the opening directive.
This differs from a present empty collection, which uses the ordinary empty-repeat placeholder.

A present `null` receiver of `join`, `sum`, `min`, `max`, or `count` in an output tag follows the
whole-tag `blank` or `preserve` behavior and warns with `W1302`. Under `error`, it remains fatal
`E1304`. A missing receiver follows the ordinary missing-value path, while a wrong non-null type
remains fatal. Directly rendering a present `null` remains an ordinary blank cell without a warning.

A missing condition in `{% if ... %}` always reports fatal `E1301`. Invalid filters, wrong runtime
types, division by zero, layout collisions, and other non-missing errors also remain fatal.

Configure the policy per render; it is not template syntax:

```python
from excel_template_writer import MissingOutputPolicy, render_sheet

result = render_sheet(
    compiled,
    context,
    missing_output=MissingOutputPolicy.PRESERVE,
)
plan = result.require()  # W1301 warnings do not prevent a successful plan
```

### Excel formatting

Format placeholder cells in Excel exactly as their output should appear. Under `shift="rows"` and
`shift="cells"`, every rendered destination inherits the source cell's font, fill, border,
alignment, number format, and protection. Under `shift="none"`, each fixed destination keeps its
own authored presentation instead. Blank formatted cells remain writable fixed destinations.

For example, keep `{{ line.amount }}` as a numeric expression and give its template cell an Excel
currency number format. Repeated values remain numeric and each copy receives that format. The
language does not infer currency, percentages, dates, table stripes, or first/last-row borders.

Whole-row repeats also copy explicit row height and supported row properties. `shift="cells"`
cannot repeat a custom row height because Excel row height applies to the entire worksheet row; the
adapter rejects that combination rather than changing neighboring lanes.

`shift="none"` keeps every destination row's existing row properties, including distinct custom
heights. This is useful for fixed bands with alternating direct fills, borders, or number formats.

Merged ranges fully contained in a row- or cell-shift block repeat with it. Under `shift="none"`,
each destination must already contain an exact matching merge. A crossing or mismatched merge is
invalid.

### Numeric output

A sole expression such as `{{ invoice.amount }}` writes a numeric cell for a supported number.
Its stored amount and display format are independent: `Decimal("12.50")` stores the amount `12.5`,
while the authored number format `0.00` displays `12.50`. Formatting does not round the stored
value. Mixed content such as `Amount: {{ invoice.amount }}` deliberately produces text.

Finite built-in floats retain their exact type and bits when renderer output is reopened with the
pinned OpenPyXL reader and the authored number format is not interpreted as a date, time, or
duration. The numeric XML token preserves the binary64 value regardless of format. Authored
formats remain preserved; recognized temporal formats may reopen as temporal Python values or
`#VALUE!` for out-of-range serials. This is reader interpretation, not token loss, and adds no
temporal fidelity guarantee. Preservation after desktop Excel opens, edits, recalculates, or
resaves the file is not guaranteed, and integers receive no new fidelity guarantee.

Decimal numeric output requires a finite amount with at most 15 significant digits, counting
coefficient digits after removing trailing zeros (zero counts as one). Conversion to float must
be finite, and a nonzero amount must be at least `sys.float_info.min` in magnitude after conversion.
Finally, `Decimal(repr(float(value)))` must equal the original amount. Accepted values remain
numeric in XML with the original decimal amount and reopen as floats under the same
non-temporal-format condition; recognized temporal formats have the same reader interpretation
described above. Decimal type, exponent, scale, and signed-zero identity are not retained.
These rules apply to final numeric cells, including arithmetic results; unused
Decimals and Decimals deliberately rendered as text are not subject to this boundary.

The renderer never implicitly rounds or converts an unsupported amount to text. Callers own
rounding and preprocessing, including any result columns computed in Polars. Errors `E3203`–`E3205`
identify every affected rendered worksheet/cell. Compatibility errors `E3206`–`E3207` and Normal
style error `E3208` identify `<workbook>!A1`. Any of these errors leaves an absent output absent or
an existing output unchanged.

### Expression features

The current expression language supports:

| Feature | Example |
| --- | --- |
| Name | `invoice` |
| Mapping property | `invoice.customer.name` |
| Mapping/list index | `items[0]`, `invoice["number"]` |
| String literal | `"unknown"`, `'unknown'` |
| Number literal | `10`, `12.5` |
| Boolean literal | `true`, `false` |
| Null literal | `null`, `none` |
| Comparison | `total >= 100`, `status == "open"` |
| Boolean operators | `active and paid`, `vip or staff`, `not disabled` |
| Numeric unary operators | `-adjustment`, `+amount` |
| Numeric arithmetic | `quantity * price + tax`, `(total - discount) / parts` |
| Parentheses | `(active or vip) and paid` |
| Filter pipeline | `name \| upper` |

Property syntax reads mapping keys. It does not invoke attributes or methods on arbitrary Python objects. Platform data should be normalized to mappings and ordered collections before rendering.

### Render context values

Template authors use normal variable names; they do not declare types or use wrappers such as
`TypedValue(value, "table")`. The platform supplies a context made from:

- null, strings, booleans, integers, finite floats and decimals;
- timezone-naive dates, datetimes, and times;
- records with string keys;
- finite ordered lists or tuples containing supported values.

Runtime types determine which expression operations are legal. Template syntax determines
presentation. For example, the same list of records may be rendered by a one-row repeat as a table
body or by a multi-row repeat as cards.

The engine normalizes the complete input into an immutable snapshot before evaluating any sheet.
Records become read-only mappings and lists or tuples become tuples. This prevents caller-side
mutation from changing one render halfway through. Sets, generators, non-string record keys,
non-finite numbers, timezone-aware temporal values, cycles, arbitrary objects, and unadapted
DataFrames are rejected. Diagnostics name the input path, for example
`context.lines[2].amount`.

Pandas, Polars, Arrow, DuckDB, ORM, and similar objects belong behind explicit `TypeAdapter`
instances. An adapter converts one declared runtime type into ordinary string-keyed records and
ordered collections; its output is normalized recursively. Adapters cannot override canonical
values, and ambiguous, duplicate, failing, or cyclic conversions are explicit errors.

The optional Polars integration supplies adapters for eager `polars.DataFrame` values:

```python
from excel_template_writer.adapters.polars import polars_adapters
from excel_template_writer.xlsx import render_workbook

render_workbook(
    "template.xlsx",
    "output.xlsx",
    {"lines": frame},
    adapters=polars_adapters(),
)
```

It preserves frame row order and column names, adds no index column, and converts Polars nulls and
float NaNs to template `null`. It does not accept or collect `LazyFrame` values. Nanosecond
`Datetime`, `Time`, and timezone-bearing `Datetime` columns are rejected because materializing them
as Python values would lose precision or violate the canonical temporal model. Templates still use
ordinary expressions such as `line.amount`; the adapter introduces no Polars-specific directive.

### Resource limits

The engine applies permissive default safety limits before and during rendering. They cover context
depth and size, individual collection length, repeat iterations, planned cells, worksheet
dimensions, workbook sheet count, and compressed/uncompressed XLSX package size. Platform code may
override these through `ResourceLimits`; there is no template directive that can weaken them.

Excel's absolute limits of 1,048,576 rows, 16,384 columns, and 32,767 characters in one text cell
always apply. Limit failures stop immediately and produce no context, plan, or output workbook.
Wall-clock cancellation belongs to the hosting platform.

Private names or keys beginning with `_`, imports, assignment, comprehensions, lambdas, and arbitrary function or method calls are prohibited.

### Implemented filters

| Filter | Meaning | Example |
| --- | --- | --- |
| `default(value)` | Return the fallback only when the input path is missing. A present `null` remains null. | `phone \| default("-")` |
| `string` | Convert a value to text; null becomes an empty string. | `reference \| string` |
| `upper` | Convert to uppercase text. | `customer.name \| upper` |
| `lower` | Convert to lowercase text. | `customer.name \| lower` |
| `join(separator)` | Join collection items as text. The default separator is `", "`. | `labels \| join(" / ")` |
| `date(format)` | Format a native date or datetime as deterministic text. | `report_date \| date("dd mmmm yyyy")` |
| `sum` | Add numeric collection items, or add one numeric record column named by a literal argument. | `lines \| sum("amount")` |
| `min` | Return the lowest non-null numeric item or record-column value. | `lines \| min("amount")` |
| `max` | Return the highest non-null numeric item or record-column value. | `lines \| max("amount")` |
| `count` | Count collection items, or non-null values in a literal record column. | `lines \| count("amount")` |

Filter names, argument counts, and literal argument types are checked while compiling the template.
Unknown filters and dynamic arguments such as `date(format_variable)` are errors. The filters
`datetime`, `number`, and `money` remain proposed and are not executable yet.

#### `date(format)`

Use `date` when a native date must become text, especially inside a sentence:

```text
{{ report_date | date("yyyy-mm") }}
For the month ending {{ report_date | date("dd mmmm yyyy") }}
```

The case-insensitive format codes are:

| Code | Output for 2026-08-31 |
| --- | --- |
| `yyyy`, `yy` | `2026`, `26` |
| `mmmm`, `mmm` | `August`, `Aug` |
| `mm`, `m` | `08`, `8` |
| `dddd`, `ddd` | `Monday`, `Mon` |
| `dd`, `d` | `31`, `31` |

Spaces and ordinary punctuation are literal. For literal words inside the format, use an
Excel-style double-quoted section while quoting the complete expression argument with single
quotes:

```text
{{ report_date | date('dd "of" mmmm yyyy') }}
```

A backslash escapes the next format character. The engine rejects empty formats, unknown letters,
unsupported field widths, braces such as `{yyyy}`, Python `%Y` codes, unterminated quoted text, and
advanced Excel number-format constructs. Month and weekday names are English in the current
release.

The input must be a native `date` or `datetime` value. A datetime contributes only its calendar
date. Strings, numbers, and `null` are rejected instead of being parsed or guessed. A missing input
raises the missing-value failure; when it reaches an output-tag boundary unhandled, the configured
missing-output policy applies to that complete tag.

`date` always returns text, including when it is the only expression in a cell. To preserve a
native Excel date, keep the expression unfiltered and format the placeholder cell in Excel:

```text
{{ report_date }}
```

For example, the Excel custom number format `"For the month ending "dd mmmm yyyy` displays a full
label while preserving the underlying date value.

#### Collection aggregates

Use `sum`, `min`, or `max` without an argument to reduce an ordered numeric collection:

```text
{{ amounts | sum }}
{{ amounts | min }}
{{ amounts | max }}
```

Pass one literal column name to reduce that top-level key from every record in a table-shaped
collection:

```text
{{ lines | sum("amount") }}
{{ lines | min("amount") }}
{{ lines | max("amount") }}
```

`count` without an argument counts every collection item, including null items. `count(column)`
requires records and counts present non-null values at that literal key:

```text
{{ lines | count }}
{{ lines | count("amount") }}
```

Column names are literal keys, not dotted paths or dynamic expressions. Every collection item must
be a record containing the selected key. A missing key raises the missing-value failure and names
the failing index and key; when that failure reaches an output-tag boundary unhandled, the configured
missing-output policy applies to the complete aggregate tag. A non-record item reports `E1304`.
`sum`, `min`, and `max` also report `E1304` for booleans, strings, and other non-numeric selected
values. Numeric strings are not converted.

Numeric aggregates skip present `null` values. Empty and all-null `sum` inputs return integer `0`;
empty and all-null `min` or `max` inputs return `null`, producing a blank sole-expression cell.
`count` returns integer `0` for an empty selection. Integers may combine with floats or decimals,
but floats and decimals cannot appear in one numeric aggregate because the engine will not choose a
lossy conversion. Numeric results retain template-controlled Excel formatting.

#### Numeric arithmetic

The expression language supports unary signs and the four basic numeric operators:

```text
{{ -adjustment }}
{{ quantity * unit_price + tax }}
{{ (subtotal - discount) / installment_count }}
```

Standard precedence applies: unary signs, then `*` and `/`, then `+` and `-`, then comparisons and
boolean operators. Operators at the same level evaluate left to right. Use `*`, not the letter `x`,
for multiplication.

The filter pipeline applies to the complete expression on its left. Parenthesize each filtered
operand when combining aggregate results:

```text
{{ (lines | max("high")) - (lines | min("low")) }}
```

Arithmetic accepts integers, finite floats, and finite decimals. It does not coerce booleans or
strings, and `+` does not concatenate text or collections. Integers may combine with floats or
decimals; floats and decimals may not mix. Integer or float division returns a float, while decimal
division returns a decimal. A present null operand propagates to a null result instead of becoming
zero. Invalid operand types report `E1305`, division by zero reports `E1306`, and a non-finite
derived number reports `E1307`.

## `for` and `endfor`

### Syntax

```text
{% for <variable> in <collection-expression> [direction="down"] [shift="rows"|"cells"|"none"] %}
...
{% endfor %}
```

The loop variable must be a normal identifier and cannot begin with `_`. Options must use quoted string values. Each option may appear at most once.

`direction="down"` is the only implemented direction and is the default. `direction="right"` is not accepted yet.

`shift="rows"` is the default. `shift="cells"` isolates movement to the block's columns.
`shift="none"` fills fixed destinations without moving worksheet content.

### One-row rectangular repeat

For a block spanning `A4:D4`:

```text
A4: {% for line in lines %}{{ line.description }}
B4: {{ line.quantity }}
C4: {{ line.unit_price }}
D4: {{ line.total }}{% endfor %}
```

If `lines` contains three records, the entire `A4:D4` body is rendered three times at rows 4, 5, and 6. Static content below it moves down because the default shift policy is `rows`.

The data must already be in display order. The renderer does not sort or match it to headers.

### Multi-row repeat

The opening and closing cells can define a taller rectangle:

```text
A4: {% for card in cards %}{{ card.title }}
...
D5: {{ card.total }}{% endfor %}
```

This defines `A4:D5`, a two-row body. Each item contributes a complete two-row instance, plus any height added by nested regions.

### Loop scope

Inside the body, the loop variable is available to output expressions, conditions, and nested loops:

```text
{% for group in groups %}{{ group.name }}
{% for item in group.items %}{{ item }}{% endfor %}
{% endfor %}
```

The parent scope remains visible inside a nested loop. Each child scope is separate; rendering does not mutate the input context.

Loop metadata such as `loop.index` or `loop.first` is not implemented yet.

### Empty collections

An empty collection keeps exactly one source-body instance:

- directive tags disappear;
- item-dependent expressions become blank;
- static literal content remains;
- the block retains one row or one multi-row body worth of layout.

For this source row:

```text
A4: {% for item in items %}{{ item.name }}
B4: Formatted placeholder{% endfor %}
```

an empty `items` collection produces a blank `A4` and the literal text `Formatted placeholder` in `B4`.

This placeholder rule is special to expressions rooted at the deliberately absent item and produces
no `W1301`. A missing value in another body output tag follows `missing_output`; a missing or null
controlling collection follows the unavailable-repeat recovery rule above. There is no `{% empty %}`
branch yet.

### `shift="rows"`

```text
{% for item in items shift="rows" %}...{% endfor %}
```

This is the default. When the block changes height, every cell below its bottom edge moves by the same amount. Use it for ordinary report tables and vertically stacked sections.

Two sibling blocks whose source row spans overlap cannot independently use whole-row shifting. The compiler rejects that layout because both blocks would claim the same rows.

### `shift="cells"`

```text
{% for item in items shift="cells" %}...{% endfor %}
```

Only cells in columns covered by the block move. Cells in neighboring columns remain stationary.

This permits independently growing side-by-side lists, provided both siblings use `shift="cells"` and their rectangles are disjoint:

```text
A4: {% for left in left_items shift="cells" %}{{ left }}{% endfor %}
C4: {% for right in right_items shift="cells" %}{{ right }}{% endfor %}
```

Content below column A moves as the left list grows; content below column C moves independently as the right list grows.

### `shift="none"`

```text
{% for item in items shift="none" %}...{% endfor %}
```

This mode fills existing worksheet positions and never inserts or shifts cells or rows. For a
one-row block beginning at row 5, item one writes row 5, item two writes row 6, and so on. A
multi-row block uses its complete authored height as the fixed stride.

Every later destination rectangle must be value-empty before rendering. Direct styles, protection,
number formats, and row heights do not make a blank cell occupied and are preserved per destination.
Values, formulas, literal or template text, hyperlinks, comments, and incompatible merges are not
safe fixed destinations and make rendering fail atomically. The collision diagnostic points to the
obstructing cell.

For example, authors can prepare alternating direct row colors in rows 5–12 and fill them without
copying the first row's color:

```text
A5: {% for item in items shift="none" %}{{ item.label }}
B5: {{ item.amount }}{% endfor %}
```

Rows not reached by the collection stay untouched. If the collection continues past the prepared
band, it may use ordinary default blank cells; styles and the worksheet used range are never treated
as an inferred capacity boundary. Put a real footer or other occupied content after the band when
overflow must fail there.

The first implementation does not allow structural loops, conditions, or regions inside a
`shift="none"` body. A no-shift loop may itself be nested inside another construct; the parent still
controls movement of its completed layout.

## `region` and `endregion`

### Syntax

```text
{% region [direction="down"] [shift="rows"|"cells"] %}
...
{% endregion %}
```

A region is an explicit rectangular layout container. Its opening tag is the top-left corner and
its closing tag is the bottom-right corner. It introduces no variable and does not inspect the
cells around it to infer a boundary.

`direction="down"` is the default and only implemented direction. One region has one growth axis;
horizontal and mixed-direction regions are rejected rather than guessed.

### Measuring child layouts together

The source rectangle reserves a minimum amount of space. The renderer first completes all direct
children inside it, then exposes the completed region to the surrounding worksheet as one unit.
Side-by-side child lanes use the tallest completed bottom edge, while vertically stacked children
accumulate their actual movement. Nested regions are measured from the inside out.

For a region from `A1:J10`, child output ending on or above row 10 causes no movement outside the
region. If its completed content ends on row 14, the region has four rows of external growth.

### `shift="rows"`

This is the default. External growth inserts complete worksheet rows below the region's source
bottom. Content in every column moves together.

### `shift="cells"`

External growth moves only cells below the source bottom in the region's exact column band. For an
`A1:J10` region that grows by four rows, `A20:J20` moves to `A24:J24`, while `K20:P20` stays on row
20. This is the explicit way to say that several internal lanes form one visual section without
moving a neighboring section.

```text
A1: {% region shift="cells" %}
A2:C2: first repeated lane, using shift="cells"
D2:F2: second repeated lane, using shift="cells"
G2:I2: third repeated lane, using shift="cells"
J10: {% endregion %}
```

The region markers disappear. Static and formatted blank cells below the region move only when
they are in the affected band. A merged range may not cross the region rectangle or the edge of a
cell-shift band. Because Excel row heights apply across a complete worksheet row, cell-band
movement does not translate row dimensions independently.

## `if`, `else`, and `endif`

Conditions use vertically stacked, equal-width branch rectangles.

### With an `else` branch

For a true branch in `A4:D4` and a false branch in `A5:D5`:

```text
A4: {% if account.active %}Account
D4: ACTIVE{% else %}
A5: Account
D5: INACTIVE{% endif %}
```

The geometry is:

```text
A4 ┌──────── true branch ────────┐ D4 / else
A5 └──────── false branch ───────┘ D5 / endif
```

The `if` marker is the top-left corner of the true branch. `else` is its bottom-right corner. The false branch starts on the next row at the same left column and ends at `endif`.

Only the selected branch is rendered. The other branch contributes no cells or height, so content below compacts upward.

### Without an `else` branch

```text
A4: {% if account.vip %}VIP account
D4: Visible{% endif %}
```

The `if` and `endif` cells define one true rectangle. A truthy condition renders it. A false condition produces no block and closes its vertical space.

A one-cell condition is also legal:

```text
{% if show_note %}Important{% endif %}
```

### Conditional scope and shifting

An `if` directive does not add variables to scope. Its expression can read the surrounding context, including variables from containing loops.

A missing value in the condition always reports fatal `E1301`, regardless of `missing_output`. The
renderer never interprets missing as false because branch selection changes measured workbook
geometry.

Conditions do not accept `direction` or `shift` options. At the worksheet root they use row
shifting. Inside a loop or region they inherit the nearest container's shift policy, so a
condition in a `shift="cells"` lane does not move unrelated neighboring columns.

Nested blocks must be entirely inside one branch. A loop or condition cannot cross the boundary between the true and false rectangles.

## Template-authored charts

Charts are authored in Excel rather than created with a template directive. The supported profile
keeps a worksheet chart's data formulas exactly as authored. A chart that references
`A2:A10` and `B2:B10` continues to plot those nine rows when the table repeat renders twelve rows;
the remaining three rows are written but are not plotted. If fewer rows are rendered, the unused
referenced cells are blank and the chart's existing empty-cell setting controls their display.

Use direct worksheet references. A chart below a growing table moves downward when its one-cell or
two-cell anchor receives one unambiguous translation from the completed layout. A chart beside a
growing `shift="cells"` lane stays where authored when its anchor is outside that lane. Absolute
anchors stay fixed, and a two-cell anchor transformation that would resize the chart is rejected.
Ordinary two-dimensional area, bar or column, line, pie, and scatter charts are supported. Chart
sheets, pivot or combined charts, three-dimensional charts, external or named references, dynamic
formulas, and native Excel Table structured references are rejected. Charts are never resized,
repeated, or assigned a larger data range by rendering.

## Template-authored images

Embedded PNG and JPEG pictures already present on a worksheet are preserved without a template
directive. Their original media bytes, size, offsets, picture formatting, descriptive metadata,
and ordering relative to supported charts and other pictures remain authoritative.

Cell-anchored pictures follow the completed layout. A picture below a default row-shifting table
moves down with it. Under `shift="cells"`, a picture moves only when its anchor marker is inside the
affected column lane; a picture beside the lane remains fixed. Absolute anchors remain fixed. A
two-cell anchor must receive the same translation at both corners, because rendering does not resize
pictures.

Pictures are not repeated. If a repeat would copy an anchor, or a condition would remove it, the
template is rejected. Linked images, unsupported formats, picture hyperlinks, vector fallbacks,
worksheet backgrounds, header/footer pictures, and grouped drawings are not silently dropped;
they are outside the supported profile.

## Template-authored text shapes

Static editable text shapes already authored in Excel are preserved without a directive. This
includes ordinary ungrouped text boxes and text-bearing decorative shapes such as rectangles,
rounded rectangles, arrows, and callouts. Their rich text, paragraphs, fill, outline, preset
geometry, rotation, margins, wrapping, autofit or overflow settings, name, and description remain
authoritative.

When a sheet contains only supported text shapes in its drawing and their anchors stay fixed,
the writer copies the original drawing XML unchanged. For example, expanding a table on the
first sheet leaves the text boxes on a static notes sheet intact.

Shape text is not template syntax in this release. For example, `{{ customer.name }}` written
inside a text box remains those literal characters in the rendered workbook. The renderer does not
measure the text or resize the shape.

Cell-anchored shapes follow the completed layout like pictures and charts. A one-cell shape below a
growing table moves down. Under `shift="cells"`, marker coordinates decide whether the shape is in
the moving lane; its visible bounds do not. Absolute anchors remain fixed. Both corners of a
two-cell anchor must receive the same translation, because resizing is not supported. Shapes are
never copied per repeat instance.

Grouped shapes, connectors, WordArt or warped text, dynamic fields, cell-linked text, macros,
shape hyperlinks, image-filled shapes, SmartArt, form controls, OLE objects, legacy VML, and linked
or external content are rejected explicitly.

## Common invalid templates

### Opening tag after output content

```text
{{ title }}{% for item in items %}
```

An opening marker must be the first non-whitespace template token in its cell.

### Content after a closing tag

```text
{% endfor %} trailing text
```

A closing marker must be the final non-whitespace template token in its cell.

### Partially overlapping rectangles

Two blocks may be nested or disjoint. They cannot overlap like offset rectangles. The compiler reports `E1205` rather than choosing which block owns the shared cells.

### Missing closing marker

Every `for` needs one compatible `endfor`, every `if` needs one compatible `endif`, and every
`region` needs one compatible `endregion`. The compiler reports `E1201` when it cannot form a
complete spatial pairing.

### Collection in a scalar cell

```text
{{ lines }}
```

This is an error. Use a loop to create cells or `join` to intentionally produce text.

### Unknown or unsupported options

Unknown directives, duplicate loop or region options, and `direction="right"` are rejected during
compilation. Loops accept `rows`, `cells`, or `none`; regions accept only `rows` or `cells`.

## Diagnostic codes

| Code | Meaning |
| --- | --- |
| `E1001` | Unterminated output expression |
| `E1002` | Unterminated directive |
| `E1003` | Empty output expression |
| `E1101` | Invalid expression syntax |
| `E1102` | Invalid or unsupported directive syntax |
| `E1103` | Unknown directive option; reserved in the current diagnostics model |
| `E1104` | Unknown filter or invalid filter argument contract |
| `E1105` | Invalid or unsupported `date` format |
| `E1201` | Unmatched block marker |
| `E1202` | Invalid block geometry |
| `E1203` | Ambiguous block pairing |
| `E1204` | Marker is not at the required cell-token boundary |
| `E1205` | Partially overlapping blocks |
| `E1301` | Missing value during rendering |
| `W1301` | Missing value in an output tag or repeat was blanked or preserved by `missing_output` |
| `W1302` | Null collection in a filter output tag or repeat was blanked or preserved by `missing_output` |
| `E1302` | Collection used as a scalar cell value |
| `E1303` | `for` expression did not produce a supported collection |
| `E1304` | Runtime value has the wrong type for a compiled filter |
| `E1305` | Runtime value has the wrong type for numeric arithmetic |
| `E1306` | Numeric division used a zero divisor |
| `E1307` | An expression operation produced a non-finite number |
| `E1401` | Two allocations collided, or a `shift="none"` footprint reached occupied content |
| `E1402` | Sibling blocks have conflicting whole-row shift lanes |
| `E1501` | Render context root is not a mapping |
| `E1502` | Record key is not a string |
| `E1503` | Context contains an unsupported value type |
| `E1504` | Context contains a set or frozenset instead of an ordered collection |
| `E1505` | Context contains a non-finite float or decimal |
| `E1506` | Context contains a cyclic record or collection |
| `E1507` | Context contains a timezone-aware datetime or time |
| `E1510` | More than one adapter is registered for the same source type |
| `E1511` | Unrelated adapters match a value, so no unique most-specific adapter exists |
| `E1512` | A value adapter raised an exception |
| `E1513` | Adapter conversion formed a direct or indirect cycle |
| `E1601` | Canonical context exceeded a configured resource limit |
| `E1602` | Rendering exceeded a configured repeat, cell, row, or column limit |
| `E1603` | Rendered geometry exceeded an absolute XLSX grid limit |
| `E1604` | Rendered cell text exceeded Excel's absolute character limit |
| `E2104` | Merge crosses a boundary or does not match fixed no-shift destination topology |
| `E2105` | Conditional formatting would require an unsupported transform |
| `E2106` | Data validation would require an unsupported transform |
| `E2107` | Native Excel Table is unsupported by the current writer |
| `E2108` | Linked image, grouped shape, or another unsupported drawing object cannot be preserved |
| `E2109` | Hyperlink would be copied or moved |
| `E2110` | Comment would be copied or moved |
| `E2111` | Cell shifting would repeat a worksheet-wide custom row height |
| `E2112` | Chart sheet is unsupported |
| `E2113` | Chart type is outside the supported worksheet-chart profile |
| `E2114` | Chart formula is not a direct in-workbook A1 range |
| `E2115` | Chart anchor is unsupported, removed, copied, or would require resizing |
| `E2116` | Embedded image format is outside the supported PNG/JPEG profile |
| `E2117` | Image anchor is unsupported, removed, copied, or would require resizing |
| `E2118` | Text shape uses unsupported DrawingML content or relationships |
| `E2119` | Text-shape anchor is unsupported, removed, copied, or would require resizing |
| `E2201` | Compressed size, uncompressed size, or ZIP member count exceeded a package limit |
| `E2202` | Workbook exceeded the configured worksheet-count limit |
| `E3101` | Formula would require copying, movement, or translation |
| `E3201` | Input and output resolve to the same path |
| `E3202` | Input or output is not an `.xlsx` file |
| `E3203` | Decimal numeric amount exceeds 15 significant digits |
| `E3204` | Decimal conversion overflows, underflows, or produces a nonzero binary64 subnormal |
| `E3205` | Round-trip-safe numeric token does not equal the Decimal amount |
| `E3206` | Installed OpenPyXL version is not certified |
| `E3207` | Numeric serializer hook, ownership, activation, or behavioral self-test failed |
| `E3208` | Source workbook has no unambiguous Normal cell style |

Diagnostics include at least the worksheet and cell, and lexical diagnostics also carry character offsets.
Context diagnostics instead carry a canonical input path beginning with `context`.

## Not implemented as directives

The following syntax is not currently recognized:

- `{% empty %}`;
- `{% set %}`;
- `{% include %}`, `{% import %}`, or macros;
- `{% break %}` and `{% continue %}`;
- sheet repetition;
- image directives;
- horizontal `for` expansion.

Excel formulas are also outside the first release. Do not treat unsupported syntax as comments: an unknown directive is a compilation error.

## Working examples

The maintained [`../samples/README.md`](../samples/README.md) catalog contains focused, executable
Python examples with matching template and rendered workbooks for every current feature area.
Regenerate the complete set with:

```powershell
uv run --all-extras python -m samples.generate_all
```

The generated workbook [`../scratch/demo_template.xlsx`](../scratch/demo_template.xlsx) is a broader
acceptance playground containing visible tags for every currently demonstrated construct. Compare it
with [`../scratch/demo_output.xlsx`](../scratch/demo_output.xlsx), or regenerate both with:

```powershell
uv run python scratch/demo.py
```

The executable [`../scratch/value_model_example.py`](../scratch/value_model_example.py) demonstrates
canonical scalar, record, list, and table-shaped inputs plus representative rejection diagnostics.
