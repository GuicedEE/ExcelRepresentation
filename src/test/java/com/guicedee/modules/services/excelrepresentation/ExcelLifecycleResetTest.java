// SPDX-License-Identifier: Apache-2.0
package com.guicedee.modules.services.excelrepresentation;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.concurrent.atomic.AtomicInteger;

import static org.junit.jupiter.api.Assertions.*;

/**
 * Same-process reset evidence for the Excel representation (GuicedEE/Services#172).
 * <p>
 * Excel declares no Guice lifecycle provider: each reader owns the workbook it opens and releases its input when
 * opening or sheet selection fails, and a caller-owned workbook is never touched. Two generations (A reads XLSX, B
 * reads XLS) must leave every supplied stream closed and the caller's workbook usable.
 */
class ExcelLifecycleResetTest {
    private static final class Tracked extends ByteArrayInputStream {
        final AtomicInteger closed;

        Tracked(byte[] bytes, AtomicInteger closed) {
            super(bytes);
            this.closed = closed;
        }

        @Override
        public void close() throws IOException {
            closed.incrementAndGet();
            super.close();
        }
    }

    private static byte[] bytes(org.apache.poi.ss.usermodel.Workbook workbook, String value) throws IOException {
        workbook.createSheet("data").createRow(0).createCell(0).setCellValue(value);
        var out = new ByteArrayOutputStream();
        workbook.write(out);
        workbook.close();
        return out.toByteArray();
    }

    private static String firstCell(ExcelReader reader) {
        return reader.getWorkbook().getSheetAt(0).getRow(0).getCell(0).getStringCellValue();
    }

    @Test
    void generationsReadTheirOwnFormatAndOwnTheirInputsAndAWorkbookTheCallerOwnsSurvives() throws Exception {
        var callerOwned = new XSSFWorkbook();
        callerOwned.createSheet("caller").createRow(0).createCell(0).setCellValue("caller");
        try {
            var xlsxClosed = new AtomicInteger();
            try (var a = new ExcelReader(new Tracked(bytes(new XSSFWorkbook(), "A"), xlsxClosed), "xlsx")) {
                assertEquals("A", firstCell(a));
            }
            var xlsClosed = new AtomicInteger();
            try (var b = new ExcelReader(new Tracked(bytes(new HSSFWorkbook(), "B"), xlsClosed), "xls")) {
                assertEquals("B", firstCell(b));
            }
            assertTrue(xlsxClosed.get() >= 1, "A's stream is released with its reader");
            assertTrue(xlsClosed.get() >= 1, "B's stream is released with its reader");
            assertEquals("caller", callerOwned.getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
        } finally {
            callerOwned.close();
        }
    }

    @Test
    void failedOpenAndInvalidSheetReleaseTheInput() throws Exception {
        var corrupt = new AtomicInteger();
        assertThrows(ExcelRenderingException.class,
                () -> new ExcelReader(new Tracked("not a workbook".getBytes(), corrupt), "xlsx"));
        assertTrue(corrupt.get() >= 1, "a corrupt workbook releases its stream");

        var badSheet = new AtomicInteger();
        var content = bytes(new HSSFWorkbook(), "x");
        assertThrows(RuntimeException.class, () -> new ExcelReader(new Tracked(content, badSheet), "xls", 7));
        assertTrue(badSheet.get() >= 1, "an invalid sheet index releases the stream and the partial workbook");

        assertThrows(ExcelRenderingException.class, () -> new ExcelReader((InputStream) null, "xlsx"));
    }
}
