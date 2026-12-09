# Excel Template Engine

Fill **`.xlsx`** report templates from a Java **`Map<String, ?>`**. Put **`{{placeholders}}`** in cells (and in Excel print headers/footers); pass lists to repeat table rows or use **`{{#each}}` / `{{#if}}` / `{{#unless}}`** blocks for multi-row sections.

Requires **Java 17**. Uses Apache POI internally—you do not need POI on the classpath unless you also manipulate workbooks yourself.

## Add the dependency

Install from source if needed: `mvn install` in this repo.

```xml
<dependency>
    <groupId>com.tx.excel</groupId>
    <artifactId>excel-template-engine</artifactId>
    <version>1.0.0-SNAPSHOT</version>
</dependency>
```

## Render a template

**File to file:**

```java
import com.tx.excel.template.ExcelTemplateEngine;

import java.nio.file.Path;
import java.util.List;
import java.util.Map;

Map<String, Object> data = Map.of(
    "title", "Payroll",
    "company", Map.of("name", "Acme"),
    "period", "Sep 2026",
    "printedBy", "Ram",
    "total", 1250.5,
    "items", List.of(
        Map.of("name", "Ada", "amount", 700),
        Map.of("name", "Bob", "amount", 550.5)
    )
);

ExcelTemplateEngine.render(
    Path.of("report-template.xlsx"),
    Path.of("report-filled.xlsx"),
    data);
```

**Streams / bytes:**

```java
ExcelTemplateEngine.render(templateInputStream, outputStream, data);

byte[] filled = ExcelTemplateEngine.render(templateInputStream, data);
```

When rendering to a `Path`, the output file is only replaced once rendering succeeded, so a failed render leaves the previous file intact; the output may also be the template file itself.

IO and template errors throw **`com.tx.excel.template.exception.ExcelTemplateException`** (import as `ExcelTemplateException`).

## Design your template in Excel

### Scalar fields

| In the cell | In your map |
|-------------|-------------|
| `{{title}}` | `"title"` → value |
| `{{company.name}}` | nested map under `"company"` |

Map keys are matched case-insensitively. Dot paths walk nested maps.

### Your data: maps, records, beans, ResultSets

The data can be a `Map`, a **record** or a **JavaBean**, and so can anything inside it. Names match case-insensitively everywhere.

| In your data | A path reads |
|--------------|--------------|
| `Map` | its keys |
| record | its components: `customer.address.city` |
| JavaBean | getters (`getSku()` → `sku`, `isBulk()` → `bulk`) and public fields |
| `Optional` | the value inside, or blank |

A list can be any `Collection` or array, a **JDBC `ResultSet`**, a `Stream`, an `Iterator` or other `Iterable`:

```java
try (ResultSet rows = statement.executeQuery("SELECT id, customer AS client, amount FROM orders")) {
    ExcelTemplateEngine.render(template, output, Map.of("orders", rows));
}
```

- A `ResultSet` row is read by **column label**, so `{{orders.client}}` uses the alias. When two columns share a label (a join without aliases) the first wins. `CLOB` columns are read as text; binary columns render blank.
- Streams, iterators and `ResultSet`s are read **once**, on first use, and the rows kept for the render, so the same list can drive an `{{#if}}` and a table. A `ResultSet` is read from its current position and is **not closed** by the engine; all its rows are held in memory.
- JDK types such as `String` or `LocalDate` have no properties: `{{name.length}}` is missing, not `5`.
- A getter that throws fails the render with the property name and the cause.



If a cell contains **only** one placeholder, numbers, dates, and booleans are written according to the cell’s existing format. Text like `Period: {{period}}` is plain string replacement.

Excel stores numbers with 15 significant digits. A whole number with more digits than that (a 19-digit `long` ID, a large `BigDecimal` or `BigInteger`) is written as **text** so no digit changes; smaller values stay numbers. `BigDecimal` values are always written out in full (`1000`, not `1E+3`).

### Dates and times

Every Java date or time type is written as a real Excel date, so it sorts, filters and works in formulas:

| Value | Written as |
|-------|-----------|
| `LocalDate`, `LocalDateTime`, `LocalTime` | as they are |
| JDBC `java.sql.Date`, `Timestamp`, `Time` | the value the database holds (a `TIMESTAMP` column shows what is stored) |
| `Instant`, `OffsetDateTime`, `ZonedDateTime`, `java.util.Date`, `Calendar` | converted to the render's **time zone** (the JVM default unless set) |

- **Cell format:** a cell formatted as a date keeps its format. A cell left as *General* gets a date format, so it never shows a bare number such as `46082`. The defaults are Excel's built-in short date (`m/d/yy`), date-time (`m/d/yy h:mm`) and time (`h:mm:ss`) formats; Excel shows the first two in the reader's regional style.
- **Text:** a date in mixed text (`Due: {{due}}`), in a *Text*-formatted cell or inside formula text is written as `2026-03-01`, `2026-03-01 14:30:00` or `14:30:00`.
- **Text into a date cell:** a date-formatted cell also accepts ISO text from your data (`2026-03-01`, `2026-03-01 14:30`, `2026-03-01T14:30:00+05:30`) and turns it into a date.
- Dates before Excel's first date (1900; 1904 for workbooks set to the 1904 date system) are written as text.

All of these can be set per render:

```java
ExcelTemplateOptions options = ExcelTemplateOptions.defaults()
        .zone(ZoneId.of("Asia/Kolkata"))                 // for instants
        .dateFormat("dd-mmm-yyyy")                       // Excel formats for General cells
        .dateTimeFormat("dd-mmm-yyyy hh:mm")
        .textFormats(DateTimeFormatter.ofPattern("dd/MM/yyyy"),        // dates in text
                     DateTimeFormatter.ofPattern("dd/MM/yyyy HH:mm"),
                     DateTimeFormatter.ofPattern("HH:mm"));
ExcelTemplateEngine.render(template, output, data, options);
```

### Placeholders inside formulas

A formula may use placeholders, such as `=B5*{{taxRate}}` or `=IF({{isMember}},B5*0.9,B5)`. The value goes in as a **value, never as formula code**:

| Value | Written as |
|-------|-----------|
| number | the number; negatives in brackets: `(-1.5)` |
| boolean | `TRUE` / `FALSE` |
| date (`Date`, `LocalDate`, `LocalDateTime`) | Excel's date number |
| text, anything else | a quoted text literal in brackets: `("O""Neil")` |
| `null` or missing | empty text `("")` |

So a value such as `1)+HYPERLINK("http://…")` is only text and cannot add a function. Inside a text literal of the template (`="Dear {{name}}"`) the value's quotes are escaped. A placeholder can therefore not supply a range or a function name. A formula that is not valid once filled fails the render with an error naming its cell.

### Strict mode: catch missing data

By default a key missing from the data renders as a blank. Strict mode makes it an error instead, so a misspelt placeholder or a column missing from a query is caught before the file is written:

```java
ExcelTemplateEngine.render(template, output, data, ExcelTemplateOptions.defaults().strict(true));
```

The `MissingTemplateDataException` lists every missing key with the first template cell that uses it (`{{titel}} at Summary!A1`); `missing()` gives the same as a map. A key present with a `null` value is not missing (database nulls render blank), and neither are the fields of the one blank row an empty table keeps. A `{{#if flag}}` whose key is absent is missing too: put the key in with `false` or `null`.

### Repeating table (simple)

1. Add a column header row in Excel (labels only).
2. On the **next row**, use one prototype row, e.g. `{{items.name}}` and `{{items.amount}}`.
3. Put a **`List`** (or array) in data under `items`; each element should be a **map** (or the row fields you reference). The list may also sit inside a map: `{{order.lines.sku}}` repeats once per entry of `order.lines`.

That row is copied once per list item. An **empty list** clears placeholders on the prototype row but keeps the row.

### Row blocks (`#each` / `#if` / `#unless`)

For several rows per item or optional sections, put markers in **their own cells** (one marker per cell, exact spelling):

```
{{#each items}}
   … body rows …
{{/each}}

{{#if showTotal}}
   … optional rows …
{{/if}}
```

Inside `#each`, a placeholder is looked up in this order:

1. `{{@root.title}}` always reads from the top-level data (also in markers: `{{#if @root.showNotes}}`).
2. The list's own path reads from the current item: inside `{{#each order.lines}}`, `{{order.lines.sku}}` and `{{sku}}` are the same; `{{order.lines}}` is the item itself (for lists of plain values such as strings).
3. Other names try the current item's fields, then the enclosing `#each` items, then the top-level data. An item field therefore hides a top-level field with the same name; use `@root.` to reach the top-level one.

Marker rows are removed in the output.

**`#if` is true when:** value is non-null; boolean `true`; non-zero number; non-empty list; non-empty string (not `false` or `0`).

**`{{#unless path}}` … `{{/unless}}`** is the opposite: its rows appear only when `#if` would hide them, i.e. the value is `false`, `0`, empty, blank, `null` or missing. Typical use, a message for an empty section:

```
{{#each surcharge}}
{{surcharge.CO_CODE}} | SURCHARGE | {{surcharge.SURCHARGE_AMT}}
{{/each}}
{{#unless surcharge}}
No surcharges for this period
{{/unless}}
```

It also works per item inside `#each` (`{{#unless people.email}}(no email on file){{/unless}}` on its own rows). Close it with `{{/unless}}`; closing with `{{/if}}` is an error.

### Print header and footer

In Excel: **Page Layout → Header/Footer**. Use `{{company.name}}`, `{{printedBy}}`, etc. in left, center, or right (same rules as cells). An `&` in a value prints as a literal ampersand (`AT&T`); Excel codes you type in the template, such as `&P` for the page number, keep working.

## Optional: build a template from a filled sample

If you already have a **filled** workbook and know which cells are headers vs table data, **`ExcelTemplateFactory`** can stamp `{{…}}` and leave one table prototype row:

```java
import com.tx.excel.template.factory.ExcelTemplateFactory;
import com.tx.excel.template.factory.ExcelTemplateLayout;

ExcelTemplateLayout layout = new ExcelTemplateLayout()
    .header(0, 0, "title")
    .table(1, 2, "items");   // column header row 1, first data row 2, list key "items"

ExcelTemplateFactory.writeTemplate(filledSamplePath, templatePath, layout);
```

You can also **`extractData(sample, layout)`** to pull a map from the sample (useful for round-trip tests or migrations).

## Formulas in generated rows

- A reference to a cell in a repeated row means **the copy in the same item**: `=B5*2` on the template row becomes `=B7*2` on the third item. In nested `#each`, a subtotal under the inner block sums only its own item's lines.
- A reference from **outside** a repeated block covers every copy: `SUM(C5:C5)` under a one-row table becomes `SUM(C5:C9)` for five items. This works from other sheets and in named ranges (print areas grow too).
- A `$`-anchored row stays on the first item, so `SUM($C$5:C5)` gives a running total.
- References from inside a block to rows outside it (a header rate, for example) are **not** moved per copy.
- A reference to rows that are removed (empty list, false `#if`, marker rows) becomes `0`; a range that only partly covered them is trimmed.
- A range is one rectangle, so a total over a row that sits *between* repeated groups (for example a per-order subtotal) spans everything from the first copy to the last, including the rows in between.
- Output files ask Excel to recalculate on open; values stored in the file may be stale until then.

## Limitations

- **`.xlsx` only.** An `.xls` template is rejected when it uses lists, `#each` or `#if`.
- **`#each` / `#if` / `#unless` markers** must be the entire cell contents (after trim).
- Rows, merged cells, conditional formatting ranges and cell comments follow the layout. **Data validation ranges, pictures, charts, Excel tables and page breaks do not move**, and absolute references inside conditional-formatting rules are not adjusted.
- The whole workbook is held in memory (POI XSSF). As a guide, 200,000 rows × 10 columns render in about 30 seconds.
- Text inside data values is written as-is: a value of `{{secret}}` is not treated as a placeholder.

## Main API

| Class | Package | Use |
|-------|---------|-----|
| **`ExcelTemplateEngine`** | `com.tx.excel.template` | `render(...)` — production path |
| **`ExcelTemplateFactory`** | `com.tx.excel.template.factory` | Create templates or extract data from samples |
| **`ExcelTemplateLayout`** | `com.tx.excel.template.factory` | Describes header cells and table rows for the factory |
| **`ExcelTemplateOptions`** | `com.tx.excel.template` | Render settings, such as strict mode |
| **`ExcelTemplateException`** | `com.tx.excel.template.exception` | Unchecked errors from render/factory |
| **`MissingTemplateDataException`** | `com.tx.excel.template.exception` | Strict mode: the keys missing from the data |

Internal packages (`data`, `poi`, `block`) are not part of the public API; depend only on the classes above unless you extend the engine.
