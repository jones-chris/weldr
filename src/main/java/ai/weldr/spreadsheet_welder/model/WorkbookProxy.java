package ai.weldr.spreadsheet_welder.model;

import ai.weldr.spreadsheet_welder.Constants;
import lombok.Getter;
import lombok.extern.slf4j.Slf4j;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.IOException;
import java.io.InputStream;
import java.util.*;

import static ai.weldr.spreadsheet_welder.Constants.assertIsNotError;

@Slf4j
public class WorkbookProxy implements AutoCloseable {

    @Getter
    private final Workbook workbook;

    private final DataFormatter dataFormatter = new DataFormatter();

    public WorkbookProxy(Workbook workbook) {
        this.workbook = workbook;
    }

    public WorkbookProxy(InputStream inputStream) {
        try {
            this.workbook = new XSSFWorkbook(inputStream);
        } catch (IOException e) {
            log.error("Error occurred while creating workbook from input stream", e);

            throw new RuntimeException(e);
        }
    }

    /**
     * Extracts the output data from the workbook.  The output data is expected to be in sheets that start with "output_"
     * in their name. The first row of the output sheet is expected to contain the column names, and the first column of
     * each row is expected to contain a boolean value indicating whether the row should be included in the output or not.
     *
     * @return {@link WorkbookOutput}
     */
    // todo:  Try reducing the cognitive complexity of this method.
    public WorkbookOutput getOutputs() {
        Map<String, List<String>> headers = new HashMap<>();
        Map<String, Object[][]> outputData = new HashMap<>();

        for (int sheetIdx = 0; sheetIdx < workbook.getNumberOfSheets(); sheetIdx++) {
            Sheet sheet = workbook.getSheetAt(sheetIdx);
            if (sheet.getSheetName().toLowerCase().startsWith("output")) {
                // First, check if the column should be included in the workbook output.
                Set<Integer> columnIndicesToSkip = new HashSet<>();
                for (int cellIdx = 0; cellIdx < sheet.getRow(0).getLastCellNum(); cellIdx++) {
                    Cell cell = sheet.getRow(0).getCell(cellIdx);
                    String cellValue = dataFormatter.formatCellValue(cell);

                    if (Constants.IGNORED_COLUMN_NAMES.contains(cellValue.toLowerCase())) {
                        columnIndicesToSkip.add(cellIdx);
                        continue;
                    }

                    if (Constants.IGNORED_COLUMN_NAME_PREFIXES.stream().anyMatch(prefix -> cellValue.toLowerCase().startsWith(prefix.toLowerCase()))) {
                        columnIndicesToSkip.add(cellIdx);
                    }
                }

                // Second, extract the headers from the first row.
                Row headerRow = sheet.getRow(0);
                List<String> headerValues = new ArrayList<>();
                for (int cellIdx = 0; cellIdx < headerRow.getLastCellNum(); cellIdx++) {
                    if (! columnIndicesToSkip.contains(cellIdx)) {
                        headerValues.add(headerRow.getCell(cellIdx).getStringCellValue());
                    }
                }
                headers.put(sheet.getSheetName(), headerValues);

                // Third, get the non-header data from the output sheet.
                List<Object[]> sheetDataBlock = new ArrayList<>();
                for (int rowIdx = 1; rowIdx < sheet.getLastRowNum() + 1; rowIdx++) {
                    // Get row
                    Row row = sheet.getRow(rowIdx);
                    List<Object> rowDataBlock = new ArrayList<>();

                    // ...otherwise extract the data from the row and add it to the output data block.
                    for (int cellIdx = 1; cellIdx < row.getLastCellNum(); cellIdx++) {

                        // Check if the cell is in a column that should be skipped.  If it is, we skip the cell entirely.
                        // This is how errors in ignored columns do not throw an exception and stop the workbook processing,
                        // because we check if their ignored first.
                        if (columnIndicesToSkip.contains(cellIdx)) {
                            log.debug("Skipping cell at address {} because it is in the ignored column names list", Constants.getCellAddress(row.getCell(cellIdx)));
                            continue;
                        }

                        // Check if the cell contains an error.  If it does, we throw an exception.  This is a hard-stop
                        // because we don't want to continue processing the workbook if there are errors in the output data.
                        assertIsNotError(row.getCell(cellIdx));

                        Object cellValue = Constants.getCellValue(row.getCell(cellIdx));

                        if (cellValue != null && cellValue.toString().trim().isEmpty()) {
                            cellValue = null;
                        }

                        rowDataBlock.add(cellValue);
                    }

                    // Check the include_in_output column.  If the value is false, then we skip the
                    // row entirely.  Unfortunately, we can't do this before we check if the row's cells contain errors
                    // because an error in a row may be silently eaten by the include_in_output column returning false.
                    if (! extractRow(row)) {
                        continue;
                    }

                    // We don't add empty rows to the output.
                    if (hasAllEmptyElements(rowDataBlock)) {
                        continue;
                    }

                    sheetDataBlock.add(rowDataBlock.toArray());
                }

                outputData.put(sheet.getSheetName(), sheetDataBlock.toArray(new Object[0][]));
            }
        }

        return new WorkbookOutput(outputData, headers);
    }

    /**
     * Close the underlying workbook resource.  This method is called automatically when using a try-with-resources.
     *
     * @throws IOException if an I/O error occurs while closing the workbook.
     */
    @Override
    public void close() throws IOException {
        this.workbook.close();
    }

    /**
     * Check if all elements in the list are empty based on different data types.  For example, data type values that
     * are considered empty are 1) null for all data types, empty string for the string data type, and zero for the numeric
     * data type).
     *
     * @param list The {@link List<Object>} to check for empty elements.
     * @return true if all elements in the list are empty, false otherwise.
     */
    private static boolean hasAllEmptyElements(List<Object> list) {
        return list.stream()
                .allMatch(
                        obj -> obj == null
                                || (obj instanceof String && ((String) obj).trim().isEmpty())
                                || (obj instanceof Number && ((Number) obj).doubleValue() == 0)
                );
    }

    private static boolean extractRow(Row row) {
        Object value = Constants.getCellValue(row.getCell(0));

        try {
            if (!(value instanceof Boolean)) {
                throw new IllegalStateException("Expected a boolean value in the first column of the output sheet, " + row.getSheet().getSheetName() + ", but found: " + value);
            }

            // If the value is false, we skip the row entirely.
            if (! Boolean.parseBoolean(value.toString())) {
                return false;
            }
        } catch (Throwable t) {
            log.error("Error encountered when checking the include_in_output column for row at address {} in sheet {}.  Value found: {}", Constants.getCellAddress(row.getCell(0)), row.getSheet().getSheetName(), value);
            throw t;
        }

        return true;
    }
}
