package com.tx.template;

import ch.qos.logback.classic.Level;
import ch.qos.logback.classic.Logger;
import ch.qos.logback.classic.spi.ILoggingEvent;
import ch.qos.logback.core.read.ListAppender;
import com.tx.template.csv.CsvTable;
import com.tx.template.csv.CsvTemplateEngine;
import com.tx.template.csv.CsvTemplateOptions;
import com.tx.template.excel.ExcelTemplateEngine;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.slf4j.LoggerFactory;

import java.io.ByteArrayOutputStream;
import java.nio.file.Path;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

/** Checks the library's log lines: one summary per render, detail at debug level, and never a data value. */
class LoggingTest {

    /** Text from the All7 data that must never appear in a log line. */
    private static final List<String> DATA_VALUES = List.of("150000.5", "80000", "2.36", "2.38", "1011", "595.5",
            "230000.5", "Late filing", "Audit surcharge");

    private final Logger library = (Logger) LoggerFactory.getLogger("com.tx.template");
    private final ListAppender<ILoggingEvent> lines = new ListAppender<>();
    private Level levelBefore;

    @TempDir
    Path folder;

    @BeforeEach
    void listen() {
        levelBefore = library.getLevel();
        library.setLevel(Level.DEBUG);
        lines.start();
        library.addAppender(lines);
    }

    @AfterEach
    void stopListening() {
        library.detachAppender(lines);
        library.setLevel(levelBefore);
    }

    @Test
    void anExcelRenderLogsOneSummaryAndALinePerSheet() throws Exception {
        Path output = folder.resolve("all7.xlsx");

        ExcelTemplateEngine.render(All7.templatePath(), output, All7.data());

        List<String> info = messages(Level.INFO);
        assertEquals(1, info.size(), info.toString());
        assertTrue(info.get(0).startsWith("Excel template quicksolver-all7-ytd.xlsx rendered to all7.xlsx: "), info.get(0));
        assertTrue(info.get(0).matches(".*: \\d+ sheets?, \\d+ rows in \\d+ ms"), info.get(0));
        assertTrue(messages(Level.DEBUG).stream().anyMatch(line -> line.startsWith("Sheet ") && line.contains("dwp")),
                messages(Level.DEBUG).toString());
        assertNoDataValues();
    }

    @Test
    void aCsvRenderLogsOneSummary() throws Exception {
        Path output = folder.resolve("all7.csv");

        CsvTemplateEngine.render(All7.csvTemplatePath(), output, All7.data(), CsvTemplateOptions.defaults());

        List<String> info = messages(Level.INFO);
        assertEquals(List.of(info.get(0)), info);
        assertTrue(info.get(0).matches("CSV template quicksolver-all7-ytd.csv.tmpl rendered to all7.csv: 5 lines in \\d+ ms"),
                info.get(0));
        assertTrue(messages(Level.DEBUG).get(0).startsWith("Rendering a CSV template: delimiter ','"));
        assertNoDataValues();
    }

    @Test
    void aCsvTableLogsItsSize() {
        List<Map<String, Object>> rows = All7.dwp();

        CsvTable.write(List.of("COMPANY_CD", "WRITTEN_PREMIUM", "DIA_RATE"), rows, new ByteArrayOutputStream(),
                CsvTemplateOptions.defaults());

        List<String> info = messages(Level.INFO);
        assertEquals(1, info.size(), info.toString());
        assertTrue(info.get(0).matches("CSV table written: 3 columns, 2 rows in \\d+ ms \\(UTF-8\\)"), info.get(0));
        assertNoDataValues();
    }

    @Test
    void nothingIsLoggedAtInfoWhenTheLevelIsWarn() {
        library.setLevel(Level.WARN);

        CsvTemplateEngine.render(All7.csvTemplate(), All7.data(), CsvTemplateOptions.defaults());

        assertTrue(lines.list.isEmpty(), lines.list.toString());
    }

    private List<String> messages(Level level) {
        return lines.list.stream().filter(event -> event.getLevel() == level).map(ILoggingEvent::getFormattedMessage)
                .toList();
    }

    private void assertNoDataValues() {
        for (ILoggingEvent event : lines.list) {
            for (String value : DATA_VALUES) {
                assertFalse(event.getFormattedMessage().contains(value), "data in the log: " + event.getFormattedMessage());
            }
        }
    }
}
