// SPDX-License-Identifier: Apache-2.0
package com.guicedee.modules.services.excelrepresentation;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;

class ExcelRepresentationTest {
    private final IExcelRepresentation representation = new IExcelRepresentation() {};

    @Test
    void fromExcelMapsTheNamedSheetAndToExcelUsesTheDefault() throws IOException {
        var stream = new ByteArrayInputStream(workbookBytes());

        assertEquals(List.of(Map.of("name", "apple")), representation.fromExcel(stream, Map.class, "data"));
        assertNull(representation.toExcel());
    }

    @Test
    void fromExcelWrapsInvalidWorkbookFailuresWithTheirCause() {
        var stream = new ByteArrayInputStream(new byte[0]);

        var failure = assertThrows(ExcelRenderingException.class,
                () -> representation.fromExcel(stream, Map.class, "data"));
        assertEquals("General error with the excel file", failure.getMessage());
        var openFailure = assertInstanceOf(ExcelRenderingException.class, failure.getCause());
        assertEquals("Cannot open xlsx workbook", openFailure.getMessage());
    }

    @Test
    void exceptionConstructorsPreserveDiagnosticsAndRespectSuppressionAndStackTraceFlags() {
        var cause = new IOException("invalid workbook");
        var noDetails = new ExcelRenderingException();
        assertNull(noDetails.getMessage());
        assertNull(noDetails.getCause());

        var withCause = new ExcelRenderingException(cause);
        assertEquals(cause.toString(), withCause.getMessage());
        assertSame(cause, withCause.getCause());

        var withFlags = new ExcelRenderingException("cannot render", cause, false, false);
        withFlags.addSuppressed(new IOException("cleanup failed"));
        assertEquals("cannot render", withFlags.getMessage());
        assertSame(cause, withFlags.getCause());
        assertEquals(0, withFlags.getSuppressed().length);
        assertEquals(0, withFlags.getStackTrace().length);
    }

    private static byte[] workbookBytes() throws IOException {
        try (var workbook = new XSSFWorkbook(); var output = new ByteArrayOutputStream()) {
            workbook.createSheet("other");
            var sheet = workbook.createSheet("data");
            sheet.createRow(0).createCell(0).setCellValue("name");
            sheet.createRow(1).createCell(0).setCellValue("apple");
            workbook.write(output);
            return output.toByteArray();
        }
    }
}
