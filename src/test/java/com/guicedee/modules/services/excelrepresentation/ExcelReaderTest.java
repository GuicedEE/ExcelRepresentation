// SPDX-License-Identifier: Apache-2.0
package com.guicedee.modules.services.excelrepresentation;

import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.time.Instant;
import java.util.Date;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotSame;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

class ExcelReaderTest {
    @Test
    void fetchRowsReturnsOnlyTheRequestedRangeAndPreservesCellTypes() throws Exception {
        try (var workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("data");
            sheet.createRow(0).createCell(5).setCellValue("last header");
            var data = sheet.createRow(1);
            data.createCell(0).setCellValue(0.0);
            data.createCell(1).setCellValue(-0.0);
            data.createCell(2).setCellValue(0.125);
            data.createCell(3).setCellFormula("C2*2");
            data.createCell(5).setCellValue(true);
            sheet.createRow(2).createCell(0).setCellValue("last row");

            try (var reader = open(workbook)) {
                Object[][] rows = reader.fetchRows(0, 1, 2);

                assertEquals(1, rows.length);
                assertArrayEquals(new Object[]{0, 0, 0.125, 0.25, "", true}, rows[0]);
                assertEquals(3, reader.fetchRows(0, 0, 10).length);
                assertEquals(0, reader.fetchRows(0, 2, 2).length);
                assertEquals(0, reader.fetchRows(0, 4, 10).length);
            }
        }
    }

    @Test
    void getRecordsMapsRowsByHeaderAndReturnsNoRecordsForAnEmptySheet() throws Exception {
        try (var workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("data");
            var header = sheet.createRow(0);
            header.createCell(0).setCellValue("name");
            header.createCell(1).setCellValue("count");
            var data = sheet.createRow(1);
            data.createCell(0).setCellValue("apples");
            data.createCell(1).setCellValue(0.0);
            workbook.createSheet("empty");

            try (var reader = open(workbook)) {
                var records = reader.getRecords("data", Map.class);

                assertEquals(1, records.size());
                assertEquals(Map.of("name", "apples", "count", 0), records.getFirst());
                assertTrue(reader.getRecords("empty", Map.class).isEmpty());
                assertTrue(reader.getRecords("data", Integer.class).isEmpty());
            }
        }
    }

    @Test
    void fetchRowsClampsNegativeStartAndReturnsNullForErrorsAndUnfilledRows() throws Exception {
        try (var workbook = new XSSFWorkbook()) {
            var sheet = workbook.createSheet("data");
            sheet.createRow(0).createCell(0).setCellErrorValue(FormulaError.NA.getCode());
            sheet.createRow(2).createCell(0).setCellValue("last physical row");

            try (var reader = open(workbook)) {
                Object[][] rows = reader.fetchRows(0, -1, 10);
                assertEquals(3, rows.length);
                assertArrayEquals(new Object[]{null}, rows[0]);
                assertArrayEquals(new Object[]{"last physical row"}, rows[1]);
                assertArrayEquals(new Object[]{null}, rows[2]);
            }
        }
    }

    @Test
    void writesBothRowOverloadsToTheSelectedSheetAndSerializesTheWorkbook() throws Exception {
        var date = Date.from(Instant.parse("2024-01-15T12:00:00Z"));
        byte[] saved;
        try (var workbook = new XSSFWorkbook()) {
            workbook.createSheet("original").createRow(0).createCell(0).setCellValue("keep me");
            workbook.createSheet("output");

            try (var writer = new ExcelReader(serialize(workbook), "xlsx", 1)) {
                writer.writeHeader(List.of("label", "enabled", "date", "count", "total", "price", "ratio", "empty"));
                writer.writeRow(1, List.of("written as text"));
                writer.writeRow(2, new Object[]{"item", true, date, 4, 5L, new BigDecimal("1.25"), 0.5, null});
                assertNull(writer.getRow(3));
                saved = writer.get();
            }
        }

        try (var reader = new ExcelReader(new ByteArrayInputStream(saved), "xlsx", 1)) {
            assertEquals("keep me", reader.getWorkbook().getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
            assertEquals("label", reader.getCell(0, 0).getStringCellValue());
            assertEquals("empty", reader.getCell(0, 7).getStringCellValue());
            assertEquals("written as text", reader.getCell(1, 0).getStringCellValue());
            assertEquals("item", reader.getCell(2, 0).getStringCellValue());
            assertTrue(reader.getCell(2, 1).getBooleanCellValue());
            assertEquals(date, reader.getCell(2, 2).getDateCellValue());
            assertEquals(4.0, reader.getCell(2, 3).getNumericCellValue());
            assertEquals(5.0, reader.getCell(2, 4).getNumericCellValue());
            assertEquals(1.25, reader.getCell(2, 5).getNumericCellValue());
            assertEquals(0.5, reader.getCell(2, 6).getNumericCellValue());
            assertEquals("", reader.getCell(2, 7).getStringCellValue());
        }
    }

    @Test
    void failedLegacyOpenRetainsTheParseFailureAndSuppressesTheCleanupFailure() {
        var cleanupFailure = new IOException("input release failed");
        var walker = StackWalker.getInstance(StackWalker.Option.RETAIN_CLASS_REFERENCE);
        var input = new ByteArrayInputStream(new byte[0]) {
            @Override
            public void close() throws IOException {
                // Inject the failure when the reader releases its input after the parse error.
                if (walker.getCallerClass() == ExcelReader.class) {
                    throw cleanupFailure;
                }
            }
        };

        var failure = assertThrows(ExcelRenderingException.class, () -> new ExcelReader(input, "XLS"));
        assertEquals("Cannot open xls workbook", failure.getMessage());
        assertNotSame(cleanupFailure, failure.getCause());
        assertArrayEquals(new Throwable[]{cleanupFailure}, failure.getCause().getSuppressed());
    }

    private static ExcelReader open(XSSFWorkbook workbook) throws IOException {
        return new ExcelReader(serialize(workbook), "xlsx");
    }

    private static ByteArrayInputStream serialize(XSSFWorkbook workbook) throws IOException {
        var output = new ByteArrayOutputStream();
        workbook.write(output);
        return new ByteArrayInputStream(output.toByteArray());
    }
}
