// SPDX-License-Identifier: Apache-2.0
package com.guicedee.modules.services.excelrepresentation;

import com.guicedee.modules.services.jsonrepresentation.IJsonRepresentation;
import lombok.extern.java.Log;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.json.JSONObject;
import tools.jackson.databind.ObjectMapper;

import java.io.ByteArrayOutputStream;
import java.io.Closeable;
import java.io.InputStream;
import java.math.BigDecimal;
import java.util.ArrayList;
import java.util.Date;
import java.util.Iterator;
import java.util.List;
import java.util.logging.Level;

/**
 * Reader and simple writer for Excel workbooks backed by Apache POI.
 * Supports legacy {@code .xls} and modern {@code .xlsx} formats via the
 * appropriate workbook implementation and exposes convenience methods for
 * row/column access and object mapping.
 *
 * @author Ernst
 * 		Created:23 Oct 2013
 */
@SuppressWarnings({"WeakerAccess", "unused"})
@Log
public class ExcelReader implements AutoCloseable {
    private final InputStream inputStream;
    private final Workbook workbook;
    private final Sheet currentSheet;

    /**
     * Creates a reader for the first sheet in the provided input stream.
     *
     * @param inputStream
     * 		the Excel file input stream
     * @param extension
     * 		the file extension, {@code xls} or {@code xlsx}
     *
     * @throws ExcelRenderingException
     * 		if the stream is null or the workbook cannot be opened
     */
    public ExcelReader(InputStream inputStream, String extension) throws ExcelRenderingException {
        this(inputStream, extension, 0);
    }

    /**
     * Creates a reader for the given sheet index in the provided input stream.
     *
     * @param inputStream
     * 		the Excel file input stream
     * @param extension
     * 		the file extension, {@code xls} or {@code xlsx}
     * @param sheet
     * 		the zero-based sheet index to use as the current sheet
     *
     * @throws ExcelRenderingException
     * 		if the stream is null or the workbook cannot be opened
     */
    public ExcelReader(InputStream inputStream, String extension, int sheet) throws ExcelRenderingException {
        if (inputStream == null) {
            throw new ExcelRenderingException("Inputstream for document is null");
        }
        this.inputStream = inputStream;
        boolean legacy = "xls".equalsIgnoreCase(extension);
        try {
            workbook = legacy ? new HSSFWorkbook(inputStream) : new XSSFWorkbook(inputStream);
        } catch (Exception failure) {
            closeAfterFailure(inputStream, failure);
            throw new ExcelRenderingException("Cannot open " + (legacy ? "xls" : "xlsx") + " workbook", failure);
        }
        try {
            currentSheet = workbook.getSheetAt(sheet);
        } catch (RuntimeException failure) {
            closeAfterFailure(workbook, failure);
            closeAfterFailure(inputStream, failure);
            throw failure;
        }
    }

    private static void closeAfterFailure(Closeable resource, Exception failure) {
        try {
            resource.close();
        } catch (Exception closeFailure) {
            if (failure != closeFailure) {
                failure.addSuppressed(closeFailure);
            }
        }
    }

    /**
     * Returns the underlying workbook instance.
     *
     * @return the Apache POI workbook
     */
    public Workbook getWorkbook() {
        return workbook;
    }

    /**
     * Writes a header row at index {@code 0} in the current sheet.
     *
     * @param headers
     * 		the header values to write
     */
    public void writeHeader(List<String> headers) {
        Row row = currentSheet.createRow(0);
        int counter = 0;
        for (String item : headers) {
            Cell cell = row.createCell(counter);
            cell.setCellValue(item);
            counter++;
        }
    }

    /**
     * Fetches a sheet's data into a rectangular table.
     *
     * @param sheetNumber
     * 		the sheet number, starting at 0
     * @param start
     * 		how many rows to skip before collecting
     * @param records
     * 		the exclusive row limit before skipping, capped at the sheet's row count
     *
     * @return a 2D array of values, with row and column counts derived from the sheet
     */
    public Object[][] fetchRows(int sheetNumber, int start, int records) {
        int firstRow = Math.max(0, start);
        int end = Math.min(records, getRowCount(sheetNumber));
        if (firstRow >= end) {
            return new Object[0][];
        }

        int columnCount = getColCount(sheetNumber);
        Object[][] table = new Object[end - firstRow][columnCount];
        Iterator<Row> rows = workbook.getSheetAt(sheetNumber).rowIterator();
        try {
            for (int skipped = 0; skipped < firstRow && rows.hasNext(); skipped++) {
                rows.next();
            }
            FormulaEvaluator evaluator = workbook.getCreationHelper().createFormulaEvaluator();
            for (int rowIndex = 0; rowIndex < table.length && rows.hasNext(); rowIndex++) {
                Row row = rows.next();
                for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
                    Cell cell = row.getCell(columnIndex, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
                    table[rowIndex][columnIndex] = readCell(cell, evaluator);
                }
            }
        } catch (Exception e) {
            log.log(Level.WARNING, "Couldn't go through the whole excel file", e);
        }
        return table;
    }

    private static Object readCell(Cell cell, FormulaEvaluator evaluator) {
        return switch (cell.getCellType()) {
            case BLANK -> "";
            case NUMERIC -> readNumber(cell.getNumericCellValue());
            case STRING -> cell.getStringCellValue();
            case FORMULA -> evaluator.evaluate(cell).getNumberValue();
            case BOOLEAN -> cell.getBooleanCellValue();
            default -> null;
        };
    }

    private static Number readNumber(double value) {
        if (Double.compare(Math.abs(value), 0.0) == 0) {
            return 0;
        }
        return value;
    }

    /**
     * Returns the number of columns in a sheet based on the row at the same index.
     *
     * @param sheetNo
     * 		the sheet index
     *
     * @return the number of cells in the row at {@code sheetNo}
     */
    public int getColCount(int sheetNo) {
        Sheet sheet = workbook.getSheetAt(sheetNo);

        Row row = sheet.getRow(sheetNo);
        return row.getLastCellNum();
    }

    /**
     * Returns the number of rows in the given sheet.
     *
     * @param sheetNo
     * 		the sheet index
     *
     * @return the number of rows in the sheet
     */
    public int getRowCount(int sheetNo) {
        return workbook.getSheetAt(sheetNo).getLastRowNum() + 1;
    }

    /**
     * Writes a row of strings to the given row index in the current sheet.
     *
     * @param rowNumber
     * 		the row index to create
     * @param headers
     * 		the values to write
     */
    public void writeRow(int rowNumber, List<String> headers) {
        Row row = currentSheet.createRow(rowNumber);
        int counter = 0;
        for (String item : headers) {
            Cell cell = row.createCell(counter);
            cell.setCellValue(item);
            counter++;
        }
    }

    /**
     * Writes a row of values to the given row index in the current sheet.
     * Values are coerced based on their runtime type.
     *
     * @param rowNumber
     * 		the row index to create
     * @param rowData
     * 		the values to write
     */
    @SuppressWarnings("ConstantConditions")
    public void writeRow(int rowNumber, Object[] rowData) {
        Row row = currentSheet.createRow(rowNumber);
        int counter = 0;
        for (Object item : rowData) {
            Cell cell = row.createCell(counter);
            if (item == null) {
                item = "";
            }
            String ftype = item.getClass().getName();
            if (ftype.equals("java.lang.String")) {
                cell.setCellValue((String) item);
            } else if (ftype.equals("java.lang.Boolean") || ftype.equals("boolean")) {
                cell.setCellValue((Boolean) item);
            } else if (ftype.equals("java.util.Date")) {
                cell.setCellValue((Date) item);
            } else if (ftype.equals("int") || ftype.equals("java.lang.Integer")) {
                cell.setCellValue((Integer) item);
            } else if (ftype.equals("long") || ftype.equals("java.lang.Long") || ftype.equals("java.math.BigInteger")) {
                cell.setCellValue((Long) item);
            } else if (ftype.equals("java.math.BigDecimal")) {
                cell.setCellValue(((BigDecimal) item).doubleValue());
            } else {
                cell.setCellValue((Double) item);
            }
            counter++;
        }
    }

    /**
     * Returns a row from the current sheet.
     *
     * @param rowNumber
     * 		the row index
     *
     * @return the row, or {@code null} if not present
     */
    public Row getRow(int rowNumber) {
        return currentSheet.getRow(rowNumber);
    }

    /**
     * Returns a cell from the current sheet.
     *
     * @param rowNumber
     * 		the row index
     * @param cellNumber
     * 		the cell index within the row
     *
     * @return the cell, or {@code null} if not present
     */
    public Cell getCell(int rowNumber, int cellNumber) {
        return currentSheet.getRow(rowNumber).getCell(cellNumber);
    }

    /**
     * Serializes the workbook into a byte array.
     *
     * @return the workbook bytes, or {@code null} if an error occurs
     */
    public byte[] get() {
        byte[] output = null;
        try (ByteArrayOutputStream baos = new ByteArrayOutputStream()) {
            workbook.write(baos);
            output = baos.toByteArray();
        } catch (Exception e) {
            log.log(Level.SEVERE, "Unable to get the byte array for the excel file", e);
        }
        return output;
    }

    /**
     * Reads rows from the named sheet and maps them into objects using Jackson.
     * The first row is treated as a header row and used as JSON field names.
     *
     * @param sheetName
     * 		the sheet name to read
     * @param type
     * 		the target type to deserialize into
     * @param <T>
     * 		the target type
     *
     * @return a list of mapped objects
     */
    public <T> List<T> getRecords(String sheetName, Class<T> type) {
        int sheetLocation = getWorkbook().getSheetIndex(sheetName);
        Object[][] rows = this.fetchRows(sheetLocation, 0, getRowCount(sheetLocation));
        List<T> output = new ArrayList<>();
        if (rows.length == 0) {
            return output;
        }
        Object[] headerRow = rows[0];
        for (int i = 1; i < rows.length; i++) {
            JSONObject rowData = new JSONObject();
            for (int j = 0; j < headerRow.length; j++) {
                Object value = rows[i][j];
                rowData.put(headerRow[j].toString(), value instanceof BigDecimal decimal ? decimal.toPlainString() : value);
            }
            String outcome = rowData.toString();
            try {
                ObjectMapper om = IJsonRepresentation.getObjectMapper();
                T typed = om.readValue(outcome, type);
                output.add(typed);
            } catch (Exception e) {
                log.log(Level.SEVERE, "Unable to build an object from the references - " + outcome, e);
            }
        }
        return output;
    }

    /**
     * Closes the underlying workbook and input stream.
     *
     * @throws Exception
     * 		if closing fails
     */
    @Override
    public void close() throws Exception {
        try {
            workbook.close();
        } catch (Exception e) {
            log.log(Level.SEVERE, "Unable to write the excel file out", e);
        }
        inputStream.close();
    }
}
