package com.example;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.*;

import java.io.*;
import java.util.*;

/**
 * Reads selected columns from the "Order Payments" sheet (rows 4+) of an input *.xlsm/*.xlsx file
 * and appends new rows (by Sub Order No) into the "Payment_Tracker" sheet of a tracker *.xlsx.
 *
 * Usage: java -cp "lib/*" com.example.Main <input.xlsm> <tracker.xlsx>
 */
public class Main {

    // Columns to extract from "Order Payments" (header names as they appear in row 2)
    private static final List<String> COLUMNS_TO_COPY = Arrays.asList(
            "Sub Order No",
            "Order Date",
            "Dispatch Date",
            "Product Name",
            "Live Order Status",
            "Quantity",
            "Payment Date",
            "Final Settlement Amount"
    );

    private static final String INPUT_SHEET = "Order Payments";
    private static final String TRACKER_SHEET = "Payment_Tracker";
    private static final int HEADER_ROW_INDEX = 1; // 0-based: row 2 in Excel is index 1
    private static final int DATA_START_ROW_INDEX = 3; // 0-based: row 4 in Excel (skip rows 1,2,3)

    public static void main(String[] args) throws Exception {
        if (args.length < 2) {
            System.err.println("Usage: java -cp \"lib/*\" com.example.Main <input.xlsm|xlsx> <tracker.xlsx>");
            System.exit(1);
        }

        File inputFile = new File(args[0]);
        File trackerFile = new File(args[1]);

        if (!inputFile.exists()) {
            System.err.println("Input file not found: " + inputFile.getAbsolutePath());
            System.exit(1);
        }
        if (!trackerFile.exists()) {
            System.err.println("Tracker file not found: " + trackerFile.getAbsolutePath());
            System.exit(1);
        }

        // --- Read input file ---
        System.out.println("Reading input: " + inputFile.getName());
        List<List<String>> newRows;
        try (InputStream is = new FileInputStream(inputFile);
             Workbook inputWb = WorkbookFactory.create(is)) {

            Sheet sheet = inputWb.getSheet(INPUT_SHEET);
            if (sheet == null) {
                System.err.println("Sheet '" + INPUT_SHEET + "' not found in input file.");
                System.exit(1);
            }

            // Map column name -> column index from the header row
            Row headerRow = sheet.getRow(HEADER_ROW_INDEX);
            if (headerRow == null) {
                System.err.println("Header row not found at row index " + (HEADER_ROW_INDEX + 1));
                System.exit(1);
            }

            Map<String, Integer> colIndex = new LinkedHashMap<>();
            for (Cell cell : headerRow) {
                String val = getCellString(cell).trim();
                if (COLUMNS_TO_COPY.contains(val)) {
                    colIndex.put(val, cell.getColumnIndex());
                }
            }

            List<String> missing = new ArrayList<>(COLUMNS_TO_COPY);
            missing.removeAll(colIndex.keySet());
            if (!missing.isEmpty()) {
                System.err.println("WARNING: columns not found in header: " + missing);
            }

            // Read data rows (skip rows 1,2,3 i.e. index 0,1,2)
            newRows = new ArrayList<>();
            int lastRow = sheet.getLastRowNum();
            for (int r = DATA_START_ROW_INDEX; r <= lastRow; r++) {
                Row row = sheet.getRow(r);
                if (row == null) continue;

                // Check if the row has any data at all
                boolean hasData = false;
                for (String col : COLUMNS_TO_COPY) {
                    Integer idx = colIndex.get(col);
                    if (idx != null) {
                        Cell c = row.getCell(idx);
                        if (c != null && c.getCellType() != CellType.BLANK && !getCellString(c).trim().isEmpty()) {
                            hasData = true;
                            break;
                        }
                    }
                }
                if (!hasData) continue;

                List<String> rowData = new ArrayList<>();
                for (String col : COLUMNS_TO_COPY) {
                    Integer idx = colIndex.get(col);
                    String val = "";
                    if (idx != null) {
                        Cell c = row.getCell(idx);
                        if (c != null) val = getCellString(c).trim();
                    }
                    rowData.add(val);
                }
                newRows.add(rowData);
            }
            System.out.println("Found " + newRows.size() + " data rows in input.");
        }

        // --- Update tracker file ---
        System.out.println("Updating tracker: " + trackerFile.getName());
        try (InputStream is = new FileInputStream(trackerFile);
             Workbook trackerWb = WorkbookFactory.create(is)) {

            Sheet tracker = trackerWb.getSheet(TRACKER_SHEET);
            if (tracker == null) {
                System.err.println("Sheet '" + TRACKER_SHEET + "' not found in tracker file.");
                System.exit(1);
            }

            // Find the index of "Sub Order No" column in tracker (from its header row)
            int trackerSubOrderColIdx = findSubOrderColIndex(tracker);
            if (trackerSubOrderColIdx < 0) {
                System.err.println("'Sub Order No' column not found in tracker sheet.");
                System.exit(1);
            }

            // Collect existing Sub Order Nos from tracker to avoid duplicates
            Set<String> existingSubOrders = new HashSet<>();
            int lastTrackerRow = tracker.getLastRowNum();
            for (int r = 0; r <= lastTrackerRow; r++) {
                Row row = tracker.getRow(r);
                if (row == null) continue;
                Cell c = row.getCell(trackerSubOrderColIdx);
                if (c != null) {
                    String val = getCellString(c).trim();
                    if (!val.isEmpty()) existingSubOrders.add(val);
                }
            }

            // Find the first fully empty row to start appending
            int appendRow = findFirstEmptyRow(tracker, lastTrackerRow);
            System.out.println("Appending from tracker row " + (appendRow + 1) + " (1-based).");

            // Sub Order No is first in our COLUMNS_TO_COPY list (index 0)
            int subOrderIdxInNewRow = 0;
            int added = 0, skipped = 0;

            for (List<String> rowData : newRows) {
                String subOrderNo = rowData.get(subOrderIdxInNewRow);
                if (existingSubOrders.contains(subOrderNo)) {
                    skipped++;
                    continue;
                }
                // Write row
                Row newRow = tracker.createRow(appendRow++);
                for (int col = 0; col < rowData.size(); col++) {
                    Cell cell = newRow.createCell(col);
                    String val = rowData.get(col);
                    // Try to store numerics as numeric cells
                    try {
                        double d = Double.parseDouble(val);
                        cell.setCellValue(d);
                    } catch (NumberFormatException e) {
                        cell.setCellValue(val);
                    }
                }
                // Column L (index 11) = H - I - J - K formula
                int rowNum = newRow.getRowNum() + 1; // 1-based Excel row number
                Cell formulaCell = newRow.createCell(11);
                formulaCell.setCellFormula("H" + rowNum + "-I" + rowNum + "-J" + rowNum + "-K" + rowNum);
                existingSubOrders.add(subOrderNo);
                added++;
            }

            // Save tracker
            try (OutputStream os = new FileOutputStream(trackerFile)) {
                trackerWb.write(os);
            }
            System.out.println("Done. Added: " + added + " rows, Skipped (duplicates): " + skipped + " rows.");
        }
    }

    /** Finds the column index of "Sub Order No" in the tracker sheet header row. */
    private static int findSubOrderColIndex(Sheet sheet) {
        for (int r = 0; r <= Math.min(5, sheet.getLastRowNum()); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            for (Cell cell : row) {
                if ("Sub Order No".equalsIgnoreCase(getCellString(cell).trim())) {
                    return cell.getColumnIndex();
                }
            }
        }
        return -1;
    }

    /** Finds the first row index where all cells in the row are empty/blank. */
    private static int findFirstEmptyRow(Sheet sheet, int lastRowNum) {
        for (int r = 0; r <= lastRowNum; r++) {
            Row row = sheet.getRow(r);
            if (row == null) return r;
            boolean rowEmpty = true;
            for (Cell cell : row) {
                if (cell.getCellType() != CellType.BLANK && !getCellString(cell).trim().isEmpty()) {
                    rowEmpty = false;
                    break;
                }
            }
            if (rowEmpty) return r;
        }
        return lastRowNum + 1;
    }

    /** Returns the cell value as a String regardless of cell type. */
    private static String getCellString(Cell cell) {
        if (cell == null) return "";
        switch (cell.getCellType()) {
            case STRING:  return cell.getStringCellValue();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    // Format date as yyyy-MM-dd
                    java.time.LocalDate ld = cell.getLocalDateTimeCellValue().toLocalDate();
                    return ld.toString();
                }
                double d = cell.getNumericCellValue();
                // Return as integer string if it's a whole number, otherwise decimal
                if (d == Math.floor(d) && !Double.isInfinite(d)) {
                    return String.valueOf((long) d);
                }
                return String.valueOf(d);
            case BOOLEAN: return String.valueOf(cell.getBooleanCellValue());
            case FORMULA:
                try { return String.valueOf(cell.getNumericCellValue()); }
                catch (Exception e) {
                    try { return cell.getStringCellValue(); }
                    catch (Exception e2) { return ""; }
                }
            default: return "";
        }
    }
}
