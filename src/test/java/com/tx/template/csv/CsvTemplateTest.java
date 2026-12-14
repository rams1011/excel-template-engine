package com.tx.template.csv;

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
    void aCorrectTemplateHasNoProblems() {
        assertEquals(List.of(), problems("""
                Company,"Line, as of",Premium,Year
                {{#each dwp}}
                {{COMPANY_CD}},{{ line_cd }},{{PREMIUM:#,##0.00}},{{@root.report_year}}
                {{#if lines}}
                  {{#each lines}}
                L,{{lines.code}}
                  {{/each}}
                {{/if}}
                {{/each}}
                {{#unless dwp}}
                No data
                {{/unless}}
                {{rows.A}},{{rows.B}}

                Total,{{AS_OF:MM/dd/yyyy}},{{totals.PREMIUM:0.00}},{{REPORT_YEAR:0000}}
                """));
    }

    @Test
    void fixedTextAndPlaceholdersAreSeparateFields() {
        CsvTemplate template = CsvTemplate.parse("A;\"x;y\";{{REGION}};\n", ';');
        CsvTemplate.Line line = (CsvTemplate.Line) template.parts().get(0);
        assertEquals(List.of(new CsvTemplate.Text("A"), new CsvTemplate.Text("\"x;y\""),
                new CsvTemplate.Placeholder("REGION", null), new CsvTemplate.Text("")), line.fields());
    }

    /** A format may hold the delimiter, as in #,##0.00. */
    @Test
    void aPlaceholderIsOneFieldEvenWithTheDelimiterInside() {
        CsvTemplate template = CsvTemplate.parse("{{totals.PREMIUM:#,##0.00}},x", ',');
        assertEquals(2, ((CsvTemplate.Line) template.parts().get(0)).fields().size());
    }

    @Test
    void blocksHoldTheirLines() {
        CsvTemplate template = CsvTemplate.parse("H\n{{#each a}}\n{{#if b}}\nx\n{{/if}}\n{{/each}}\nT\n", ',');
        assertEquals(3, template.parts().size());
        CsvTemplate.Block each = (CsvTemplate.Block) template.parts().get(1);
        assertEquals(Kind.EACH, each.kind());
        assertEquals("a", each.path());
        CsvTemplate.Block inner = (CsvTemplate.Block) each.parts().get(0);
        assertEquals(Kind.IF, inner.kind());
        assertEquals(4, ((CsvTemplate.Line) inner.parts().get(0)).number());
    }

    @Test
    void theNamesUsedKnowTheBlocksAroundThem() {
        CsvTemplate template = CsvTemplate.parse("{{A}}\n{{#each dwp}}\n{{#each lines}}\n{{CODE:0}}\n{{/each}}\n{{/each}}\n", ',');
        assertEquals(List.of(new Use(1, null, "A", null, List.of()),
                new Use(2, Kind.EACH, "dwp", null, List.of()),
                new Use(3, Kind.EACH, "lines", null, List.of("dwp")),
                new Use(4, null, "CODE", "0", List.of("dwp", "lines"))), template.uses());
        assertEquals("{{#each lines}}", template.uses().get(2).toString());
        assertEquals("{{CODE:0}}", template.uses().get(3).toString());
    }

    @ParameterizedTest
    @CsvSource(delimiter = '|', value = {
            "'{{#each dwp}}\nx\n'                    | line 1: {{#each dwp}} has no {{/each}}",
            "'x\n{{/each}}\n'                        | line 2: {{/each}} without {{#each}}",
            "'{{#each dwp}}\n{{/if}}'                | line 2: {{/if}} closes {{#each dwp}} of line 1; close it with {{/each}}",
            "'{{#if}}\n{{/if}}'                      | line 1: {{#if}} needs a name such as list, order.lines or @root.list",
            "'{{#each 1x}}\n{{/each}}'               | line 1: {{#each 1x}} needs a name such as list, order.lines or @root.list",
            "'a,{{#each dwp}}'                       | line 1: a block marker such as {{#each list}} or {{/each}} must be on a line of its own",
            "'a,x{{REGION}}'                         | line 1: 'x{{REGION}}': a placeholder must be the whole field, without other text or quotes around it; values are quoted when they need it",
            "'a,\"{{REGION}}\"'                      | line 1: '\"{{REGION}}\"': a placeholder must be the whole field, without other text or quotes around it; values are quoted when they need it",
            "'a,{{1A}}'                              | line 1: '{{1A}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "'a,{{x:}}'                              | line 1: '{{x:}}' is not a placeholder; write {{name}}, {{list.field}} or {{name:format}}",
            "'a,\"open'                              | line 1: a quote is not closed; a field can't go over several lines",
            "'\"a\"b,c'                              | line 1: text after a closing quote; write \"\" for a quote inside quotes",
            "'{{totals.X:qqqqqqq}}'                  | line 1: {{totals.X:qqqqqqq}}: 'qqqqqqq' is neither a number format such as 0.00 nor a date format such as yyyy-MM-dd",
            "''                                      | the template is empty"})
    void eachMistakeIsNamedWithItsLine(String template, String problem) {
        assertEquals(List.of(problem), problems(template));
    }

    private static List<String> problems(String template) {
        return CsvTemplate.parse(template, ',').problems();
    }
}
