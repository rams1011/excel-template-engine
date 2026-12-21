package com.tx.template.csv;

import com.tx.template.All7;
import com.tx.template.csv.CsvTemplate.Kind;
import com.tx.template.csv.CsvTemplate.Use;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.util.List;

import static org.junit.jupiter.api.Assertions.assertEquals;

/** The form of a CSV template, whatever the data. */
class CsvTemplateTest {

    @Test
    void theReportsTemplateHasNoProblems() {
        assertEquals(List.of(), problems(All7.csvTemplate()));
    }

    @Test
    void aTemplateWithEveryKindOfLineHasNoProblems() {
        assertEquals(List.of(), problems("""
                Company,"Premium, YTD",DIA rate,Year
                {{#each dwp}}
                {{COMPANY_CD}},{{ WRITTEN_PREMIUM }},{{DIA_RATE:0.00}},{{@root.REPORT_YEAR}}
                {{#if surcharge}}
                  {{#each surcharge}}
                S,{{surcharge.CO_CODE}},{{SURCHARGE_AMT:#,##0.00}}
                  {{/each}}
                {{/if}}
                {{/each}}
                {{#unless dwp}}
                No premiums
                {{/unless}}
                {{surcharge.CO_CODE}},{{surcharge.SURCHARGE_TEXT}}

                Total,{{YTD_END:MM/dd/yyyy}},{{totals.WRITTEN_PREMIUM:0.00}},{{REPORT_YEAR:0000}}
                """));
    }

    @Test
    void fixedTextAndPlaceholdersAreSeparateFields() {
        CsvTemplate template = CsvTemplate.parse("D;\"DWP;YTD\";{{COMPANY_CD}};\n", ';');
        CsvTemplate.Line line = (CsvTemplate.Line) template.parts().get(0);
        assertEquals(List.of(new CsvTemplate.Text("D"), new CsvTemplate.Text("\"DWP;YTD\""),
                new CsvTemplate.Placeholder("COMPANY_CD", null), new CsvTemplate.Text("")), line.fields());
    }

    @Test
    void aFieldMayMixTextAndPlaceholders() {
        CsvTemplate template = CsvTemplate.parse("Total: {{totals.WRITTEN_PREMIUM:#,##0.00}} USD,\"Say \"\"{{A}}\"\", {{B}}\"", ',');
        assertEquals(List.of(), template.problems());
        assertEquals(List.of(
                new CsvTemplate.Mixed(List.of(new CsvTemplate.Text("Total: "),
                        new CsvTemplate.Placeholder("totals.WRITTEN_PREMIUM", "#,##0.00"), new CsvTemplate.Text(" USD")), false),
                new CsvTemplate.Mixed(List.of(new CsvTemplate.Text("Say \""), new CsvTemplate.Placeholder("A", null),
                        new CsvTemplate.Text("\", "), new CsvTemplate.Placeholder("B", null)), true)),
                ((CsvTemplate.Line) template.parts().get(0)).fields());
        assertEquals(List.of("totals.WRITTEN_PREMIUM", "A", "B"), template.uses().stream().map(Use::path).toList());
    }

    @Test
    void aPlaceholderIsOneFieldEvenWithTheDelimiterInside() {
        // A format may hold the delimiter, as in #,##0.00.
        CsvTemplate template = CsvTemplate.parse("{{totals.WRITTEN_PREMIUM:#,##0.00}},T", ',');
        assertEquals(2, ((CsvTemplate.Line) template.parts().get(0)).fields().size());
    }

    @Test
    void blocksHoldTheirLines() {
        CsvTemplate template = CsvTemplate.parse("H\n{{#each dwp}}\n{{#if DIA_RATE}}\nD\n{{/if}}\n{{/each}}\nT\n", ',');
        assertEquals(3, template.parts().size());
        CsvTemplate.Block each = (CsvTemplate.Block) template.parts().get(1);
        assertEquals(Kind.EACH, each.kind());
        assertEquals("dwp", each.path());
        CsvTemplate.Block inner = (CsvTemplate.Block) each.parts().get(0);
        assertEquals(Kind.IF, inner.kind());
        assertEquals(4, ((CsvTemplate.Line) inner.parts().get(0)).number());
    }

    @Test
    void theNamesUsedKnowTheBlocksAroundThem() {
        CsvTemplate template = CsvTemplate.parse(
                "{{YTD_END}}\n{{#each dwp}}\n{{#each surcharge}}\n{{SURCHARGE_AMT:0}}\n{{/each}}\n{{/each}}\n", ',');
        assertEquals(List.of(new Use(1, null, "YTD_END", null, List.of()),
                new Use(2, Kind.EACH, "dwp", null, List.of()),
                new Use(3, Kind.EACH, "surcharge", null, List.of("dwp")),
                new Use(4, null, "SURCHARGE_AMT", "0", List.of("dwp", "surcharge"))), template.uses());
        assertEquals("{{#each surcharge}}", template.uses().get(2).toString());
        assertEquals("{{SURCHARGE_AMT:0}}", template.uses().get(3).toString());
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', value = {
            "'{{#each dwp}}\nD\n'                    | line 1: {{#each dwp}} has no {{/each}}",
            "'D\n{{/each}}\n'                        | line 2: {{/each}} without {{#each}}",
            "'{{#each dwp}}\n{{/if}}'                | line 2: {{/if}} closes {{#each dwp}} of line 1; close it with {{/each}}",
            "'{{#if}}\n{{/if}}'                      | line 1: {{#if}} needs a name such as dwp, dwp.surcharge or @root.dwp",
            "'{{#each 1dwp}}\n{{/each}}'             | line 1: {{#each 1dwp}} needs a name such as dwp, dwp.surcharge or @root.dwp",
            "'D,{{#each dwp}}'                       | line 1: a block marker such as {{#each list}} or {{/each}} must be on a line of its own",
            "'D,x{{COMPANY_CD'                        | line 1: 'x{{COMPANY_CD' has a {{ or }} that is not part of a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "'D,Year {{1YEAR}}'                       | line 1: '{{1YEAR}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "'D,{{1COMPANY}}'                        | line 1: '{{1COMPANY}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "'D,{{YTD_END:}}'                        | line 1: '{{YTD_END:}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "'D,\"Late filing'                       | line 1: a quote is not closed; a field can't go over several lines",
            "'\"D\"WP,01'                            | line 1: text after a closing quote; write \"\" for a quote inside quotes",
            "'{{totals.WRITTEN_PREMIUM:qqqqqqq}}'    | line 1: {{totals.WRITTEN_PREMIUM:qqqqqqq}}: 'qqqqqqq' is neither a number format such as 0.00 nor a date format such as yyyy-MM-dd",
            "'{{totals.WRITTEN_PREMIUM:0.00$}}'       | line 1: {{totals.WRITTEN_PREMIUM:0.00$}}: '0.00$' is neither a number format such as 0.00 nor a date format such as yyyy-MM-dd",
            "''                                      | the template is empty"})
    void eachMistakeIsNamedWithItsLine(String template, String problem) {
        assertEquals(List.of(problem), problems(template));
    }

    private static List<String> problems(String template) {
        return CsvTemplate.parse(template, ',').problems();
    }
}
