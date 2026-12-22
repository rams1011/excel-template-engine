# Template Engine

Design a report in Excel, put `{{placeholders}}` where the data goes, and fill it from Java. Your fonts, borders, number formats and formulas stay as you designed them. CSV files work the same way, from a text template with the same placeholders.

```java
ExcelTemplateEngine.render(Path.of("quicksolver-all7-ytd.xlsx"), Path.of("quicksolver_all7_ytd_202610.xlsx"), data);
CsvTemplateEngine.render(Path.of("quicksolver-all7-ytd.csv.tmpl"), Path.of("quicksolver_all7_ytd_202610.csv"), data,
        CsvTemplateOptions.defaults());
```

Every example here comes from one report, the **QuickSolver All7 YTD** report: written premium (`dwp`) and surcharges (`surcharge`) per company for the year to date, with parameters such as `YTD_THROUGH`.

**The journey**

1. [Install](#1-install)
2. [Generate your first report](#2-generate-your-first-report)
3. [Design the template](#3-design-the-template): [fields](#31-single-fields), [tables](#32-tables-one-row-per-item), [blocks](#33-blocks-several-rows-per-item), [optional sections](#34-optional-sections-and-empty-messages), [formulas](#35-formulas), [formats and dates](#36-formats-numbers-and-dates), [print header/footer](#37-print-header-and-footer)
4. [Supply the data](#4-supply-the-data): maps, records, beans, database queries
5. [Generate the file](#5-generate-the-file): files, streams, options
6. [Catch mistakes before release](#6-catch-mistakes-before-release): strict mode, testing a template
7. [CSV templates](#7-csv-templates): the same placeholders, line by line

**Look things up:** [Recipes](#recipes) · [Template from a filled sample](#create-a-template-from-a-filled-sample) · [Syntax cheat sheet](#syntax-cheat-sheet) · [Logging](#logging) · [Troubleshooting](#troubleshooting) · [Limitations](#limitations) · [API](#api)

---

## 1. Install

Requires **Java 17** or later. Build and install the library from this repository:

```shell
mvn install
```

Then add it to your project. Apache POI comes with it.

```xml
<dependency>
    <groupId>com.tx.template</groupId>
    <artifactId>template-engine</artifactId>
    <version>1.0.0-SNAPSHOT</version>
</dependency>
```

## 2. Generate your first report

**Step 1: create the template.** In Excel, type this into a new workbook, format it however you like, and save it as `all7-premium.xlsx`:

| | A | B | C | D |
|---|---|---|---|---|
| **1** | `QuickSolver-All7 premium report` | | | |
| **2** | `YTD Through` | `{{YTD_THROUGH}}` | | |
| **3** | | | | |
| **4** | `Company Code` | `Written Premium` | `DIA Rate` | `DIA Amount` |
| **5** | `{{dwp.COMPANY_CD}}` | `{{dwp.WRITTEN_PREMIUM}}` | `{{dwp.DIA_RATE}}` | `=B5*C5/100` |
| **6** | `Total` | `=SUM(B5:B5)` | | `=SUM(D5:D5)` |

Row 5 is the only table row you design. It repeats once per company.

**Step 2: fill it.**

```java
import com.tx.template.excel.ExcelTemplateEngine;

import java.math.BigDecimal;
import java.nio.file.Path;
import java.util.List;
import java.util.Map;

public class FirstReport {
    public static void main(String[] args) {
        Map<String, Object> data = Map.of(
                "YTD_THROUGH", "10/2026",
                "dwp", List.of(
                        Map.of("COMPANY_CD", "01", "WRITTEN_PREMIUM", new BigDecimal("150000.50"), "DIA_RATE", new BigDecimal("2.36")),
                        Map.of("COMPANY_CD", "02", "WRITTEN_PREMIUM", new BigDecimal("80000.00"), "DIA_RATE", new BigDecimal("2.38"))));

        ExcelTemplateEngine.render(Path.of("all7-premium.xlsx"), Path.of("all7-premium-202610.xlsx"), data);
    }
}
```

**Step 3: open `all7-premium-202610.xlsx`.**

| | A | B | C | D |
|---|---|---|---|---|
| **1** | `QuickSolver-All7 premium report` | | | |
| **2** | `YTD Through` | `10/2026` | | |
| **3** | | | | |
| **4** | `Company Code` | `Written Premium` | `DIA Rate` | `DIA Amount` |
| **5** | `01` | `150000.5` | `2.36` | `=B5*C5/100` → 3540.01 |
| **6** | `02` | `80000` | `2.38` | `=B6*C6/100` → 1904 |
| **7** | `Total` | `=SUM(B5:B6)` → 230000.5 | | `=SUM(D5:D6)` → 5444.01 |

The row formula was adjusted for each company, and the totals grew to cover both rows.

## 3. Design the template

Every sheet in the workbook is filled, all from the same data.

### 3.1 Single fields

| In the cell | Reads |
|---|---|
| `{{YTD_THROUGH}}` | `YTD_THROUGH` |
| `{{totals.COMPANIES}}` | `COMPANIES` inside `totals` (any depth) |
| `YTD {{YTD_START}} to {{YTD_END}}` | several values inside text |

- Names are **case-insensitive** and use letters, digits and `_`. They can't start with a digit or contain spaces or hyphens, so alias a column such as `Policy No` in your SQL.
- A cell holding **only** one placeholder receives a real number, date or boolean. A cell with other text around the placeholder becomes text.
- A missing or `null` value renders blank. Use [strict mode](#strict-mode) to make missing names an error.

### 3.2 Tables: one row per item

Use this when each item takes exactly one row. Design one row with `{{list.field}}` placeholders, as row 5 above. No markers are needed.

- The **whole sheet row** repeats, including fixed text, styles and formulas, and everything below moves down.
- A nested list works too: `{{company.surcharge.SURCHARGE_AMT}}` repeats once per entry in `company.surcharge`.
- Placeholders for other data can sit in the same row: `{{YTD_THROUGH}}` shows the same value on every line.
- An **empty list** keeps the row once with its list fields blank. To drop the row or show a message instead, use a block.
- One row repeats for **one** list. Put tables for different lists below each other, not side by side.

### 3.3 Blocks: several rows per item

Use `{{#each list}}` … `{{/each}}` when an item needs several rows, or contains a list of its own. Give **each marker its own row**: marker rows are removed from the output, along with anything else typed in them.

Each company's premium, with its own surcharges below it:

| | A | B |
|---|---|---|
| **1** | `{{#each dwp}}` | |
| **2** | `Company {{COMPANY_CD}}` | `{{WRITTEN_PREMIUM}}` |
| **3** | `{{#each surcharge}}` | |
| **4** | `{{SURCHARGE_TEXT}}` | `{{SURCHARGE_AMT}}` |
| **5** | `{{/each}}` | |
| **6** | `Surcharges` | `=SUM(B4:B4)` |
| **7** | `{{/each}}` | |

```java
Map<String, Object> data = Map.of("dwp", List.of(
        Map.of("COMPANY_CD", "01", "WRITTEN_PREMIUM", 150000.50, "surcharge", List.of(
                Map.of("SURCHARGE_TEXT", "Late filing surcharge", "SURCHARGE_AMT", 1011),
                Map.of("SURCHARGE_TEXT", "Too late", "SURCHARGE_AMT", 9))),
        Map.of("COMPANY_CD", "02", "WRITTEN_PREMIUM", 80000, "surcharge", List.of(
                Map.of("SURCHARGE_TEXT", "Audit surcharge", "SURCHARGE_AMT", 595.50)))));
```

| | A | B |
|---|---|---|
| **1** | `Company 01` | `150000.5` |
| **2** | `Late filing surcharge` | `1011` |
| **3** | `Too late` | `9` |
| **4** | `Surcharges` | `=SUM(B2:B3)` → 1020 |
| **5** | `Company 02` | `80000` |
| **6** | `Audit surcharge` | `595.5` |
| **7** | `Surcharges` | `=SUM(B6:B6)` → 595.5 |

Each subtotal covers only its own company. Inside a block, a nested list always needs its own `{{#each}}`; the one-row shortcut from 3.2 applies only outside blocks.

**Which value does a name read inside `#each`?**

| You write | It reads |
|---|---|
| `{{SURCHARGE_AMT}}` | the current item, then the enclosing items, then the top-level data |
| `{{dwp.COMPANY_CD}}` inside `{{#each dwp}}` | always the current company |
| `{{COMPANIES}}` inside `{{#each COMPANIES}}` | the item itself, for a list of plain values such as company codes |
| `{{@root.COMPANY_CD}}` | always the top-level data, even if the item has a `COMPANY_CD` too |

### 3.4 Optional sections and empty messages

`{{#if x}}` shows its rows when `x` has a value; `{{#unless x}}` shows its rows when it doesn't. There is no `else`: use the two together. Both can go inside `#each`, and blocks can be nested.

The All7 template ends like this, with a note added for snapshot runs:

| | A | B |
|---|---|---|
| **1** | `{{#each surcharge}}` | |
| **2** | `{{CO_CODE}}` | `{{SURCHARGE_AMT}}` |
| **3** | `{{/each}}` | |
| **4** | `{{#unless surcharge}}` | |
| **5** | `No surcharges for YTD through {{YTD_THROUGH}}` | |
| **6** | `{{/unless}}` | |
| **7** | `{{#if SNAPSHOT}}` | |
| **8** | `Figures from the snapshot database` | |
| **9** | `{{/if}}` | |

With `"surcharge", List.of(), "YTD_THROUGH", "10/2026", "SNAPSHOT", true`:

| | A | B |
|---|---|---|
| **1** | `No surcharges for YTD through 10/2026` | |
| **2** | `Figures from the snapshot database` | |

| Counts as false (hidden by `#if`, shown by `#unless`) | Counts as true |
|---|---|
| missing, `null`, `false`, `0`, an empty list, blank text, the text `"false"` or `"0"` | everything else |

Conditions test one value only. For a comparison such as *surcharge > 1,000*, calculate a boolean in Java or SQL and test that.

### 3.5 Formulas

Write ordinary formulas against the template's own rows. The engine adjusts them as rows are added.

| | A | B | C | D |
|---|---|---|---|---|
| **1** | `DIA rate` | `{{DIA_RATE}}` | | |
| **2** | `Company` | `Written premium` | `DIA amount` | `Running total` |
| **3** | `{{dwp.COMPANY_CD}}` | `{{dwp.WRITTEN_PREMIUM}}` | `=B3*B1/100` | `=SUM($B$3:B3)` |
| **4** | `Total` | `=SUM(B3:B3)` | | |

With a `DIA_RATE` of `2` and premiums of 100, 200 and 300:

| | A | B | C | D |
|---|---|---|---|---|
| **1** | `DIA rate` | `2` | | |
| **2** | `Company` | `Written premium` | `DIA amount` | `Running total` |
| **3** | `01` | `100` | `=B3*B1/100` → 2 | `=SUM($B$3:B3)` → 100 |
| **4** | `02` | `200` | `=B4*B1/100` → 4 | `=SUM($B$3:B4)` → 300 |
| **5** | `03` | `300` | `=B5*B1/100` → 6 | `=SUM($B$3:B5)` → 600 |
| **6** | `Total` | `=SUM(B3:B5)` → 600 | | |

| A formula that refers to… | becomes |
|---|---|
| a cell in its own repeated row or block | the copy belonging to the same item |
| repeated rows, from outside them (also from other sheets and named ranges) | a range covering every copy |
| repeated rows, with a `$` row | fixed on the first item, which gives running totals |
| a row outside the block, such as a rate at the top | the same cell for every item |
| rows that were removed | `0`; a range that only partly covered them is trimmed |

**A grand total over blocks with subtotals** would count the subtotals too, because a range is one rectangle. Put subtotals in a different column, or use Excel's `SUBTOTAL(9, …)` for both: it ignores other `SUBTOTAL` cells.

**To use a value from your data in a formula, give it a cell of its own and refer to that cell**, as `B1` does above. The cell can be in a hidden row or on another sheet.

You can also put a placeholder directly in a formula, inside quotes: `="Company "&"{{COMPANY_CD}}"` or `="YTD through {{YTD_THROUGH}}"`. Quotes in the value are escaped, so data can never add formula code.

<details>
<summary>Placeholders outside quotes, for templates built by code</summary>

Excel refuses a formula such as `=B5*{{DIA_RATE}}` when you type it. A template built with Apache POI can contain one if you turn formula validation off first:

```java
XSSFWorkbook workbook = new XSSFWorkbook();
workbook.setCellFormulaValidation(false);
workbook.createSheet("All7").createRow(0).createCell(0).setCellFormula("100*{{DIA_RATE}}");
```

The value is written as a value, never as a range or function name:

| Value | Written into the formula as |
|---|---|
| number | the number; negatives in brackets: `(-1.5)` |
| boolean | `TRUE` / `FALSE` |
| date | Excel's date number |
| text | quoted text: `("O""Neil")` |
| `null` or missing | empty text: `("")` |

</details>

**Formula results are calculated when Excel opens the file.** A program that reads the file without calculating it sees old or empty results.

### 3.6 Formats, numbers and dates

Format the placeholder cell in Excel, and the value takes that format:

| The cell's format | What is written |
|---|---|
| Number, Currency, Percentage… | a number; numeric text such as `"1,250.50"` is converted |
| Date or Time | a date; ISO text such as `"2026-03-01"` or `"2026-03-01T14:30:00-06:00"` is converted |
| Text | text, so codes such as `"007"` keep their zeros |
| General | numbers and booleans as they are, text as text, dates with a date format added |

- **Long numbers:** Excel keeps 15 digits. A whole number with more is written as text so that no digit changes.
- **Partly formatted text:** bold or coloured words within a placeholder cell are lost. Format the whole cell instead.

**Dates** become real Excel dates that sort, filter and calculate:

| Java value | Shown as |
|---|---|
| `LocalDate`, `LocalDateTime`, `LocalTime` | as it is |
| `java.sql.Date`, `Timestamp`, `Time` | what the database holds |
| `Instant`, `OffsetDateTime`, `ZonedDateTime`, `java.util.Date`, `Calendar` | converted to the render's time zone (the JVM's default unless [set](#options)) |

A date inside text (`YTD through {{YTD_END}}`) or in a Text cell is written as `2026-03-01`, `2026-03-01 14:30:00` or `14:30:00`. Change this with [`textFormats`](#options). Dates before Excel's first date (1900, or 1904 in workbooks using that date system) are written as text.

**A placeholder's own format.** Add a format after a colon to write one number or date as text in that format:

| Template | Written |
|---|---|
| `YTD through {{YTD_END:dd MMM yyyy}}` | `YTD through 31 Oct 2026` |
| `Premium: {{totals.WRITTEN_PREMIUM:#,##0.00}}` | `Premium: 1,250.50` |
| `{{RUN_TIMESTAMP:dd/MM/yyyy HH:mm}}` alone in a cell | the text `01/11/2026 02:03` |
| footer `Report for {{YTD_END:MMMM yyyy}}` | `Report for October 2026` |
| formula `="As of " & "{{YTD_END:dd/MM/yyyy}}"` | `As of 31/10/2026` |

- **Numbers** take `0`, `0.00`, `#,##0.00` or `0.###`, rounded half up, with an optional `$` in front: `$#,##0.00` gives `$1,250.50`, and `-$1,250.50` for a negative amount. **Dates** take a Java pattern such as `dd/MM/yyyy` or `MMM yyyy`; month and day names are in the JVM's language. A date's own format wins over `textFormats`.
- **The result is always text**, also alone in a cell, so it can't be summed and sorts as text. For a real number or date, leave the format out and format the cell in Excel.
- In a formula a formatted placeholder must be **inside quotes**: outside them, `=SUM({{AMOUNT:0.00}}, 1)` would add text, so the template is refused.
- `null` and lists stay empty. A format on any other value fails the render with its cell: `Data!B5, {{NAME:0.00}}: a format is only for numbers and dates`. So does a date format with hours on a date without a time.
- Formats are checked before anything is filled; a misspelt one, such as `{{YTD_END:yyyy-ll}}`, is a `TemplateSyntaxException` with its cell. So is a misspelt name or marker, such as `{{1YEAR}}` or `{{#if}}`. [`problems`](#test-your-template) finds them all without data.

### 3.7 Print header and footer

In Excel, go to **Page Layout → Page Setup → Header/Footer** and type placeholders in the left, center or right section, for example `QuickSolver-All7 {{YTD_THROUGH}}` or `Run {{RUN_TIMESTAMP}}`. Excel's own codes, such as `&P` for the page number, keep working, and an `&` in your data (`AT&T`) prints correctly.

## 4. Supply the data

The data is a `Map`, a record or a JavaBean, and so is anything inside it. Mix them freely.

| You pass | A name reads |
|---|---|
| `Map` | a key |
| record | a component |
| JavaBean | a getter (`getCompanyCd()` → `companyCd`, `isSnapshot()` → `snapshot`) or a public field |
| `Optional` | the value inside, or blank |

A list can be a `Collection`, an array, a `Stream`, an `Iterator`, any other `Iterable`, or a JDBC `ResultSet`.

**Records:**

```java
record Premium(String COMPANY_CD, BigDecimal WRITTEN_PREMIUM, BigDecimal DIA_RATE) {}
record All7Report(String YTD_THROUGH, List<Premium> dwp) {}

All7Report report = new All7Report("10/2026",
        List.of(new Premium("01", new BigDecimal("150000.50"), new BigDecimal("2.36"))));
ExcelTemplateEngine.render(template, output, report);
```

**A database query:** pass the `ResultSet` as the list. Placeholders use the column labels, so `AS` aliases apply.

```java
String sql = """
        SELECT company_cd AS COMPANY_CD, SUM(standard_premium) AS WRITTEN_PREMIUM, dia_rate AS DIA_RATE
        FROM premium WHERE premium_month BETWEEN ? AND ?
        GROUP BY company_cd, dia_rate ORDER BY company_cd""";
try (PreparedStatement query = connection.prepareStatement(sql)) {
    query.setObject(1, LocalDate.of(2026, 1, 1));
    query.setObject(2, LocalDate.of(2026, 10, 31));
    try (ResultSet dwp = query.executeQuery()) {
        Map<String, Object> data = new HashMap<>();
        data.put("RUN_TIMESTAMP", LocalDateTime.now());
        data.put("YTD_THROUGH", "10/2026");
        data.put("dwp", dwp);
        ExcelTemplateEngine.render(template, output, data);
    }
}
```

- **Keep the `ResultSet` open until `render` returns.** You close it; the engine doesn't.
- **Rows are read once and held in memory**, so one `ResultSet` or `Stream` can drive both an `{{#if}}` and a table in the same render.
- **Alias duplicate column names in joins.** When two columns share a label, the first one wins.
- `CLOB` columns are read as text. Binary columns render blank.
- **Use `HashMap` when a value may be `null`.** `Map.of` doesn't accept nulls.

## 5. Generate the file

| From → to | Call |
|---|---|
| file → file | `render(Path template, Path output, Object data)` |
| stream → stream | `render(InputStream template, OutputStream output, Object data)` |
| stream → bytes | `byte[] render(InputStream template, Object data)` |

Each also accepts [options](#options) as a last argument.

**A template packaged in your application:**

```java
try (InputStream in = getClass().getResourceAsStream("/templates/quicksolver-all7-ytd.xlsx")) {
    byte[] xlsx = ExcelTemplateEngine.render(in, data);
    // store it, attach it to an email, or return it from a web endpoint
}
```

For a download, use the content type `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`.

- **Rendering to a `Path` is safe to repeat.** Missing folders are created, and an existing file is replaced only after the render succeeds.
- **Rendering is thread-safe** as long as each render has its own streams and nothing changes the data meanwhile.

### Options

Options are immutable, so you can keep one instance and share it:

```java
ExcelTemplateOptions options = ExcelTemplateOptions.defaults()
        .strict(true)
        .zone(ZoneId.of("America/Chicago"))
        .dateFormat("dd-mmm-yyyy")
        .dateTimeFormat("dd-mmm-yyyy hh:mm")
        .timeFormat("hh:mm")
        .textFormats(DateTimeFormatter.ofPattern("dd/MM/yyyy"),
                     DateTimeFormatter.ofPattern("dd/MM/yyyy HH:mm"),
                     DateTimeFormatter.ofPattern("HH:mm"));
ExcelTemplateEngine.render(template, output, data, options);
```

| Option | Controls | Default |
|---|---|---|
| `strict` | whether a missing name is an error | `false`: renders blank |
| `zone` | the time zone for `Instant`, `java.util.Date` and similar | the JVM's time zone |
| `dateFormat`, `dateTimeFormat`, `timeFormat` | the Excel format given to dates in *General* cells | `m/d/yy`, `m/d/yy h:mm`, `h:mm:ss` |
| `textFormats` | the Java format for dates inside text (date, date-time, time) | `2026-03-01`, `2026-03-01 14:30:00`, `14:30:00` |

## 6. Catch mistakes before release

### Strict mode

By default a misspelt placeholder renders blank, which is easy to miss. **Turn strict mode on** to make it an error:

```java
try {
    ExcelTemplateEngine.render(template, output, data, ExcelTemplateOptions.defaults().strict(true));
} catch (MissingTemplateDataException e) {
    e.missing().forEach((name, cell) -> System.err.println(name + " is used at " + cell));
    // YTD_THRU is used at NewSolutionData!A4
}
```

It reports every missing name found in the render, each with the first cell using it, and writes no output.

- A name that is present with a `null` value is fine, so database nulls don't fail.
- Names in `#each`, `#if` and `#unless` must be present too. Pass `false`, `null` or an empty list instead of leaving them out.
- Rows that aren't rendered aren't checked, such as the body of an `#each` over an empty list.

### Test your template

A strict render with sample data catches most template mistakes. Give every list at least one item and turn every optional section on, so that all rows are checked:

```java
@Test
void all7TemplateMatchesItsData() throws Exception {
    try (InputStream in = getClass().getResourceAsStream("/templates/quicksolver-all7-ytd.xlsx")) {
        byte[] xlsx = ExcelTemplateEngine.render(in, sampleData(), ExcelTemplateOptions.defaults().strict(true));

        try (Workbook workbook = WorkbookFactory.create(new ByteArrayInputStream(xlsx))) {
            Sheet sheet = workbook.getSheetAt(0);
            assertEquals("01", ExcelTemplateEngine.cellText(sheet.getRow(6).getCell(0)));  // A7: the first company
        }
    }
}
```

`cellText` returns a cell as displayed, or the formula itself for a formula cell. To check a formula's result, use POI's `FormulaEvaluator`.

To check a template's names, markers and [placeholder formats](#36-formats-numbers-and-dates) before you have the data, for example when it is deployed:

```java
List<String> problems = ExcelTemplateEngine.problems(Files.newInputStream(template));
// [NewSolutionData!A3: {{YTD_END:yyyy-ll}}: 'yyyy-ll' is neither a number format such as 0.00 nor a date format such as yyyy-MM-dd]
```

## 7. CSV templates

A CSV template is the file as it should look, typed in a text editor, with placeholders where the values go. Save it as UTF-8. This is the All7 report's `quicksolver-all7-ytd.csv.tmpl`:

```text
H,QUICKSOLVER_ALL7,{{YTD_START:yyyyMMdd}},{{YTD_END:yyyyMMdd}},{{RUN_TIMESTAMP:yyyyMMddHHmmss}}
Record,Company,Written premium,DIA rate
{{#each dwp}}
D,{{COMPANY_CD}},{{WRITTEN_PREMIUM:0.00}},{{DIA_RATE}}
{{/each}}
T,{{totals.COMPANIES}},{{totals.WRITTEN_PREMIUM:0.00}},
```

```java
CsvTemplateEngine.render(Path.of("quicksolver-all7-ytd.csv.tmpl"), Path.of("quicksolver_all7_ytd_202610.csv"), data,
        CsvTemplateOptions.defaults());
```

gives

```text
H,QUICKSOLVER_ALL7,20260101,20261031,20261101020304
Record,Company,Written premium,DIA rate
D,01,150000.50,2.36
D,02,80000.00,2.38
T,2,230000.50,
```

The data is the same as for Excel ([section 4](#4-supply-the-data)), and so are the names: `{{name}}`, `{{a.b}}`, `{{@root.name}}`, `{{#each}}`, `{{#if}}` and `{{#unless}}`, with a line in the place of a row.

| In the template | Gives |
|---|---|
| `{{name}}` | the value; `null` gives an empty field |
| `{{name:0.00}}`, `{{name:#,##0.00}}`, `{{name:$#,##0.00}}` | a number in that format, rounded half up |
| `{{name:yyyyMMdd}}`, `{{name:MM/dd/yyyy}}` | a date in that Java format |
| a line with `{{list.field}}` | the line once per item, and no line for an empty list |
| `{{#each list}}` ... `{{/each}}` on lines of their own | the lines between once per item; inside, `{{field}}` is the item's |
| `{{#if x}}`, `{{#unless x}}` ... `{{/if}}`, `{{/unless}}` | the lines between when `x` is (not) true or empty |
| `Run Date: {{name:MM/dd/yyyy}}` | text and values in one field |
| any other text | as it is, quotes included |

**What differs from Excel:**

- **A field with a placeholder is quoted when it needs it:** when its result holds the delimiter, a quote or a line break, so values never break the file. If your own text holds the delimiter, put quotes around the whole field: `"Through {{YTD_END:MM/dd/yyyy}}, in USD"`. Quotes that you write around a field are kept.
- **Formats go in the placeholder**, as there are no cells to format. Without one, numbers are written in full (never `1.2E7`) and dates with the [text formats](#options).
- **An empty list writes no line**, where Excel keeps a blank row.
- **Text starting with `=`, `+`, `-` or `@` gets a `'` first**, so that a spreadsheet shows it rather than running it as a formula. Numbers are never changed, and neither is a field whose own template text starts with one of these, such as `="{{COMPANY_CD}}"`. Turn this off with `protectFormulas(false)`.
- **Mistakes in the template are found before anything is written**, all at once, with their lines: `TemplateSyntaxException.problems()`. To check a template without data, use `CsvTemplate.parse(text, ',').problems()`; `uses()` lists every name it uses, to compare with the data you will give.

**Options**

```java
CsvTemplateOptions options = CsvTemplateOptions.defaults()
        .delimiter(';')
        .charset(Charset.forName("windows-1252"))
        .lineSeparator("\n")
        .strict(true);
```

| Option | Controls | Default |
|---|---|---|
| `delimiter` | the character between fields: `,` `;` `\|` or `\t` | `,` |
| `charset` | the file's character set; a value it can't hold fails the render | UTF-8 |
| `bom` | a byte order mark first, so Excel reads UTF-8 correctly; Unicode charsets only | `false` |
| `lineSeparator` | `"\r\n"` or `"\n"` | `"\r\n"` (RFC 4180) |
| `protectFormulas` | the `'` before text that looks like a formula | `true` |
| `strict`, `zone`, `textFormats` | as for [Excel](#options) | |

In strict mode the missing names are reported after the lines were written to the stream. Render to a `Path`, which is only replaced on success, or discard the stream.

### Rows without a template

`CsvTable` writes rows as they are: a header line with the column names, then one line per row with the values in the same order. Values are written as placeholders without a format are, with the same quoting, formula protection and options (`strict` does not apply). No rows give the header only.

```java
CsvTable.write(List.of("COMPANY_CD", "WRITTEN_PREMIUM", "DIA_RATE"), dwp, out, options);
```

```
COMPANY_CD,WRITTEN_PREMIUM,DIA_RATE
01,150000.50,2.36
02,80000.00,2.38
```

A column that a row does not have is an empty field. A value that can't be written fails with a `TemplateException` that names its row and column, such as `row 2, column SURCHARGE_TEXT: the value has characters that windows-1252 can't hold`.

---

## Recipes

### One continuous table from two queries

Put one block per query directly below the other. Each keeps its own column names and sort order:

| | A | B | C |
|---|---|---|---|
| **1** | `Company` | `Account` | `Amount` |
| **2** | `{{#each dwp}}` | | |
| **3** | `{{COMPANY_CD}}` | `DWP` | `{{WRITTEN_PREMIUM}}` |
| **4** | `{{/each}}` | | |
| **5** | `{{#each surcharge}}` | | |
| **6** | `{{CO_CODE}}` | `SURCHARGE` | `{{SURCHARGE_AMT}}` |
| **7** | `{{/each}}` | | |
| **8** | `Total` | | `=SUM(C3:C6)` |

With two premium rows and one surcharge row:

| | A | B | C |
|---|---|---|---|
| **1** | `Company` | `Account` | `Amount` |
| **2** | `01` | `DWP` | `150000.5` |
| **3** | `02` | `DWP` | `80000` |
| **4** | `02` | `SURCHARGE` | `595.5` |
| **5** | `Total` | | `=SUM(C2:C4)` → 230596 |

### A table that disappears when it is empty

Wrap the heading and the table in one `#if` on the list:

| | A | B |
|---|---|---|
| **1** | `{{#if surcharge}}` | |
| **2** | `Surcharge` | `Amount` |
| **3** | `{{#each surcharge}}` | |
| **4** | `{{SURCHARGE_TEXT}}` | `{{SURCHARGE_AMT}}` |
| **5** | `{{/each}}` | |
| **6** | `{{/if}}` | |

### A summary sheet with totals from a detail sheet

Put the table on a sheet named `Detail` and refer to its template row from the other sheet: `=SUM(Detail!B2:B2)`. It grows with the table.

## Create a template from a filled sample

If you already have a finished report, `ExcelTemplateFactory` can turn it into a template. Tell it which cells are single fields and where the table is. **Rows and columns count from 0:**

```java
ExcelTemplateLayout layout = new ExcelTemplateLayout()
        .header(3, 0, "YTD_THROUGH")   // A4 becomes {{YTD_THROUGH}}
        .table(5, 6, "dwp");           // headings in row 6, first data row in row 7

ExcelTemplateFactory.writeTemplate(sample, template, layout);

Map<String, Object> data = ExcelTemplateFactory.extractData(sample, layout);  // the sample's own values
```

Table field names come from the headings: *Standard Premium* becomes `{{dwp.standardPremium}}`.

- It works on the **first sheet** only.
- `writeTemplate` removes **every row below the first data row**, including totals and notes. Add those back in Excel afterwards.
- `extractData` reads every row from the first data row down as an item, so a total row in the sample becomes an item too.

## Syntax cheat sheet

| Syntax | Meaning | Where |
|---|---|---|
| `{{name}}`, `{{a.b.c}}` | a value | cells, quoted text in formulas, print header/footer |
| `{{list.field}}` | repeats its row once per item | a row outside any block |
| `{{#each list}}` … `{{/each}}` | repeats the rows between | alone in a cell, on its own row |
| `{{#if x}}` … `{{/if}}` | shows the rows when `x` is true or not empty | alone in a cell, on its own row |
| `{{#unless x}}` … `{{/unless}}` | shows the rows when `x` is false, empty or missing | alone in a cell, on its own row |
| `{{@root.name}}` | reads the top-level data from inside a list | anywhere a name is allowed |
| `{{name:format}}` | a number or date as text in that format | anywhere `{{name}}` is; in formulas only inside quotes |

In a [CSV template](#7-csv-templates), read "line" for "row" and "on its own line" for "alone in a cell".

## Logging

The engine logs through the SLF4J API, so its lines go to whatever logger your application uses (Logback, Log4j 2 and so on). It adds no logger of its own. Loggers are named after the classes, all below `com.tx.template`.

| Level | What is logged |
|---|---|
| `INFO` | One summary line per render, such as `Excel template all7.xlsx rendered to out.xlsx: 1 sheet, 10 rows in 85 ms`, `CSV template all7.csv.tmpl rendered to all7.csv: 5 lines in 12 ms` or `CSV table written: 3 columns, 2 rows in 4 ms (UTF-8)` |
| `DEBUG` | The options of a render, and for each sheet its blocks and list tables and how many template rows they became |

Only file names, counts, settings and times are logged, never a value from the data. Errors aren't logged: they reach your code as exceptions, so log them where you catch them. To see the detail, set `com.tx.template` to `debug`; to hide the summary, set it to `warn`.

## Troubleshooting

Template errors are thrown as `TemplateException` (unchecked), with the cell or line where there is one. Mistakes in the template itself, whatever the data, are a `TemplateSyntaxException`: unclosed or overlapping blocks, misspelt names, markers and formats, and in CSV templates every mistake its `problems()` lists.

| What you see | Cause and fix |
|---|---|
| A cell is unexpectedly blank | The name isn't in the data. Render in [strict mode](#strict-mode) to see which one. |
| `'{{COMPANY CD}}' is not a placeholder` | A space or hyphen in the name, a name that starts with a digit, or an expression. In Excel, braces without a letter in the place of the name, such as `{{ 12:30 }}`, are ordinary text. |
| `{{#if …}} must be alone in its cell` | The marker shares its cell with other text. Put it alone in a cell, on its own row. |
| `has a {{ without its }}` | The placeholder isn't closed, or only with one `}`. |
| `Unclosed {{#each}} at A5` | The closing marker is missing, or shares a row with another marker. Only the first marker in a row counts. |
| `Unbalanced {{#if}} at A5 closed by {{/each}} at A9` | Blocks overlap. Close the inner block first. |
| Excel won't accept a formula containing `{{…}}` | The placeholder is outside quotes. Put the value in its own cell and [refer to that cell](#35-formulas). |
| `Formula in NewSolutionData!D8 is not valid once its placeholders are filled` | A placeholder stands for a range or function name. It can only be a [value](#35-formulas). |
| `{{AMOUNT:0.00}} has a format but is outside quotes in a formula` | A format makes text, which a calculation can't use. Put the placeholder inside quotes, or leave the format out. |
| `'yyyy-ll' is neither a number format such as 0.00 nor a date format such as yyyy-MM-dd` | The format is misspelt. Numbers take `0.00`-style formats, dates Java patterns such as `dd/MM/yyyy`. |
| `a format is only for numbers and dates` | The placeholder's value is text or a boolean. Leave the format out, or give it a number or a date. |
| `Template data must be a Map, a record or a JavaBean` | You passed a list or a plain value. Wrap it: `Map.of("dwp", list)`. |
| A total is too small | Its range doesn't include the template's table row. For a table in row 5, use `SUM(D5:D5)`. |
| Formula results are empty in another program | It doesn't calculate formulas. Open and save the file in Excel first. |
| Times are off by some hours | The server's time zone differs from the reader's. Set [`zone`](#options). |
| `Log4j2 could not find a logging implementation` in the console | Harmless. Apache POI logs through Log4j; add `log4j-core` or a bridge to your logger to remove it. |

## Limitations

- **`.xlsx` only.** An old `.xls` template is rejected when it has repeating or optional rows.
- **Only rows repeat**, not columns or sheets.
- **Some things don't move with the rows:** data validation, pictures, charts, Excel tables (*Insert → Table*) and page breaks. Place them above the repeating rows or on another sheet. Merged cells, conditional formatting ranges and comments do move, but absolute references inside conditional formatting rules aren't adjusted.
- **Placeholders aren't filled** in sheet names, comments, text boxes, charts or link addresses.
- **CSV:** a field can't go over several lines in the template (a value can), and the template is read as UTF-8.
- **The whole workbook is held in memory.** As a guide, 200,000 rows × 10 columns take about 30 seconds. Excel's limit is 1,048,576 rows per sheet; a render that needs more fails with an `IllegalStateException`.

## API

| Class | Package | Use |
|---|---|---|
| `ExcelTemplateEngine` | `com.tx.template.excel` | `render(...)` fills a template; `problems(...)` finds misspelt names, markers and formats; `cellText(...)` helps in tests |
| `ExcelTemplateOptions` | `com.tx.template.excel` | settings for a render |
| `ExcelTemplateFactory`, `ExcelTemplateLayout` | `com.tx.template.excel.factory` | create a template, or read data, from a filled sample |
| `CsvTemplateEngine` | `com.tx.template.csv` | `render(...)` fills a CSV template |
| `CsvTemplateOptions` | `com.tx.template.csv` | delimiter, charset and the other settings for a render |
| `CsvTemplate` | `com.tx.template.csv` | reads a CSV template: its mistakes and the names it uses |
| `CsvTable` | `com.tx.template.csv` | `write(...)` writes rows as a CSV file, without a template |
| `CsvValues` | `com.tx.template.csv` | how values become field text |
| `ValueFormats` | `com.tx.template.data` | the number and date formats of `{{name:format}}`, and their checks |
| `TemplateDates` | `com.tx.template.data` | which Java types are dates, how ISO text is read as one, and the default date formats |
| `TemplateException` | `com.tx.template.exception` | template and file errors |
| `TemplateSyntaxException` | `com.tx.template.exception` | mistakes in the template itself, each with its place |
| `MissingTemplateDataException` | `com.tx.template.exception` | strict mode: the missing names and their cells or lines |

The other packages (`excel.block`, `excel.poi`, `io`) and the rest of `data` are internal and may change.

**Working on the engine itself:** run `mvn test`. Classes log with Lombok's `@Slf4j` (`lombok.config` names the field `log`); Lombok runs only while compiling and isn't a dependency of the jar. The compiler checks Javadoc (`-Xdoclint:all,-missing`), so a broken `{@link}` or a wrong `@param` name fails the build. The tests in `src/test/java` are grouped by topic and show further examples of each feature. They all use one report, the report engine's QuickSolver All7 YTD demo: its Excel and CSV templates (copies in `src/test/resources/templates`) and its data (`All7`). A test that needs a feature the report lacks changes cells of the template copy at run time. A file the tests have just written can be held for a moment by Windows (a virus scanner, the search indexer); `RetryingTempDirDeletion`, set in `src/test/resources/junit-platform.properties`, waits for it rather than failing the test.
