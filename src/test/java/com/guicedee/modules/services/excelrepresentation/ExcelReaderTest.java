package com.guicedee.modules.services.excelrepresentation;

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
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
            }
        }
    }

    private static ExcelReader open(XSSFWorkbook workbook) throws IOException {
        var output = new ByteArrayOutputStream();
        workbook.write(output);
        return new ExcelReader(new ByteArrayInputStream(output.toByteArray()), "xlsx");
    }
}
