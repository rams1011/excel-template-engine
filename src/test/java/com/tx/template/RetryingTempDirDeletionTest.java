package com.tx.template;

import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.condition.EnabledOnOs;
import org.junit.jupiter.api.condition.OS;
import org.junit.jupiter.api.io.TempDirDeletionStrategy;

import java.io.FileInputStream;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

/**
 * A rendered file held open for a moment no longer fails the test that wrote it. It is opened as some virus scanners
 * open what they check: without letting others delete it (java.io, not java.nio).
 */
@EnabledOnOs(value = OS.WINDOWS, disabledReason = "only Windows keeps a folder whose file another program has open")
class RetryingTempDirDeletionTest {

    @Test
    void waitsUntilTheFileIsLetGo() throws Exception {
        Path folder = Files.createTempDirectory("retrying-deletion");
        Path report = folder.resolve("quicksolver_all7_ytd_202610.xlsx");
        Files.write(report, All7.bytes(All7.workbook()));
        InputStream scanner = new FileInputStream(report.toFile());
        new Thread(() -> {
            try {
                Thread.sleep(500);
                scanner.close();
            } catch (Exception ignored) {
                // The test only needs the handle closed.
            }
        }).start();

        assertFalse(TempDirDeletionStrategy.Standard.INSTANCE.delete(folder, null, null).isSuccessful(),
                "JUnit's own deletion fails while the file is open");
        assertTrue(new RetryingTempDirDeletion().delete(folder, null, null).isSuccessful());
        assertTrue(Files.notExists(folder));
    }
}
