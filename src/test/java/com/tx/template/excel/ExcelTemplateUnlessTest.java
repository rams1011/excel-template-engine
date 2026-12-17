package com.tx.template.excel;

import com.tx.template.All7;
import com.tx.template.exception.TemplateException;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Test;

import java.util.List;
import java.util.Map;

import static com.tx.template.All7.listColumn;
import static com.tx.template.All7.surcharge;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** {@code {{#unless}}}: rows shown only when a value is false, empty or missing. */
class ExcelTemplateUnlessTest {

    @Test
    void theMessageShowsOnlyWhenThereAreNoSurcharges() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("surcharge", List.of());
        try (Workbook out = All7.render(All7.workbook(), data)) {
            assertEquals(List.of("DWP", "DWP", "No surcharges for YTD through 10/2026"), listColumn(out.getSheetAt(0), 1));
        }
        try (Workbook out = All7.render(All7.workbook(), All7.data())) {
            assertEquals(List.of("DWP", "DWP", "SURCHARGE", "SURCHARGE"), listColumn(out.getSheetAt(0), 1));
        }
    }

    @Test
    void unlessWorksPerItemInsideEach() throws Exception {
        Map<String, Object> data = All7.data();
        data.put("surcharge", List.of(surcharge("01", "1011.00", "Late filing surcharge"), surcharge("02", "595.50", "")));
        try (Workbook out = All7.render(All7.listRows(
                new String[] {"{{#each surcharge}}"},
                new String[] {"{{CO_CODE}}", "SURCHARGE", "{{SURCHARGE_AMT}}", "", "{{SURCHARGE_TEXT}}"},
                new String[] {"{{#unless surcharge.SURCHARGE_TEXT}}"},
                new String[] {"", "(no surcharge text on file)"},
                new String[] {"{{/unless}}"},
                new String[] {"{{/each}}"}), data)) {
            assertEquals(List.of("01", "02", ""), listColumn(out.getSheetAt(0), 0));
            assertEquals(List.of("SURCHARGE", "SURCHARGE", "(no surcharge text on file)"), listColumn(out.getSheetAt(0), 1));
        }
    }

    @Test
    void unlessMustBeClosedByUnless() {
        TemplateException error = assertThrows(TemplateException.class,
                () -> All7.render(All7.workbook("A15", "{{/if}}"), All7.data()));
        assertTrue(error.getMessage().contains("{{#unless}}") && error.getMessage().contains("{{/if}}"),
                error.getMessage());
    }
}
