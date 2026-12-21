package com.nemsa.gridextractor;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.TreeSet;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;

@Service
public class ExcelWorkbookService {
    private static final String GENERATION = "Generation Data";
    private static final String TRANSMISSION = "Transmission Data";
    private static final String FEEDERS = "Bilateral Feeders";
    private static final String[] DATE_FORMATS = {
        "yyyy-MM-dd", "dd/MM/yyyy", "dd-MM-yyyy", "d/M/yyyy", "d-M-yyyy",
        "d-MMM-yy", "dd-MMM-yy", "d-MMM-yyyy", "dd-MMM-yyyy", "yyyy/MM/dd"
    };

    private final PdfReportParser parser = new PdfReportParser();

    public ProcessResult updateWorkbook(byte[] workbookBytes, List<UploadedPdf> pdfs) throws IOException {
        List<String> warnings = new ArrayList<>();
        int updated = 0;
        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(workbookBytes))) {
            XSSFSheet generation = findSheet(workbook, GENERATION);
            XSSFSheet transmission = findSheet(workbook, TRANSMISSION);
            XSSFSheet feeders = findSheet(workbook, FEEDERS);
            CellStyle[] generationStyles = captureStyles(generation, 19);
            CellStyle[] transmissionStyles = captureStyles(transmission, 10);
            CellStyle[] feederStyles = captureStyles(feeders, 20);

            List<UploadedPdf> sortedPdfs = new ArrayList<>(pdfs);
            sortedPdfs.sort((left, right) -> left.filename().compareToIgnoreCase(right.filename()));
            for (UploadedPdf uploadedPdf : sortedPdfs) {
                GridReport report;
                try {
                    report = parser.parse(uploadedPdf.filename(), uploadedPdf.bytes());
                } catch (Exception ex) {
                    warnings.add(uploadedPdf.filename() + ": could not parse PDF (" + safeMessage(ex) + ").");
                    continue;
                }
                if (report.reportDate == null) {
                    warnings.add(uploadedPdf.filename() + ": report date was not found; skipped.");
                    continue;
                }

                Row generationRow = findOrCreateDateRow(generation, report.reportDate, generationStyles[0]);
                setNumber(generationRow, 1, report.peakGen, generationStyles);
                setNumber(generationRow, 2, report.energyGenMwh, generationStyles);
                setNumber(generationRow, 4, report.energySentMwh, generationStyles);
                setNumber(generationRow, 6, report.totalCollapse, generationStyles);
                setNumber(generationRow, 7, report.partialCollapse, generationStyles);
                setNumber(generationRow, 8, report.gasMw, generationStyles);
                setNumber(generationRow, 9, report.gasStations, generationStyles);
                setNumber(generationRow, 10, report.lineMw, generationStyles);
                setNumber(generationRow, 11, report.lineStations, generationStyles);
                setNumber(generationRow, 12, report.discoMw, generationStyles);
                setNumber(generationRow, 13, report.discoStations, generationStyles);
                setNumber(generationRow, 14, report.waterMw, generationStyles);
                setNumber(generationRow, 15, report.waterStations, generationStyles);
                int excelRow = generationRow.getRowNum() + 1;
                setFormula(generationRow, 3, "C" + excelRow + "/24", generationStyles);
                setFormula(generationRow, 5, "E" + excelRow + "/24", generationStyles);
                setFormula(generationRow, 16, "SUM(I" + excelRow + ",K" + excelRow + ",M" + excelRow + ",O" + excelRow + ")", generationStyles);
                removeCell(generationRow, 17);
                removeCell(generationRow, 18);

                Row transmissionRow = findOrCreateDateRow(transmission, report.reportDate, transmissionStyles[0]);
                setNumber(transmissionRow, 1, report.highestFreq, transmissionStyles);
                setNumber(transmissionRow, 2, report.lowestFreq, transmissionStyles);
                setNumber(transmissionRow, 3, report.highestVolt, transmissionStyles);
                setNumber(transmissionRow, 4, report.lowestVolt, transmissionStyles);

                Row feederRow = findOrCreateDateRow(feeders, report.reportDate, feederStyles[0]);
                int column = 1;
                for (String feederName : report.feeders.keySet()) {
                    GridReport.Feeder feeder = report.feeders.get(feederName);
                    setNumber(feederRow, column++, feeder.allocatedMw, feederStyles);
                    setNumber(feederRow, column++, feeder.hours, feederStyles);
                }
                setText(feederRow, 17, report.bilateralRemarks, feederStyles);
                updated++;
            }

            workbook.setForceFormulaRecalculation(true);
            try (ByteArrayOutputStream output = new ByteArrayOutputStream()) {
                workbook.write(output);
                return new ProcessResult(output.toByteArray(), updated, warnings);
            }
        }
    }

    public GapScanResult scanGaps(byte[] workbookBytes, LocalDate requestedStart, LocalDate requestedEnd) throws IOException {
        TreeSet<LocalDate> loggedDates = new TreeSet<>();
        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(workbookBytes))) {
            XSSFSheet sheet = findSheet(workbook, GENERATION);
            for (int index = 1; index <= sheet.getLastRowNum(); index++) {
                Row row = sheet.getRow(index);
                if (row == null || !hasValue(row.getCell(1))) continue;
                LocalDate date = readDate(row.getCell(0));
                if (date != null) loggedDates.add(date);
            }
        }

        if (loggedDates.isEmpty()) return new GapScanResult(null, null, 0, List.of());
        LocalDate start = requestedStart != null ? requestedStart : loggedDates.first();
        LocalDate end = requestedEnd != null ? requestedEnd : loggedDates.last();
        if (end.isBefore(start)) throw new IllegalArgumentException("End date must be on or after start date.");

        List<LocalDate> missing = new ArrayList<>();
        for (LocalDate date = start; !date.isAfter(end); date = date.plusDays(1)) {
            if (!loggedDates.contains(date)) missing.add(date);
        }
        return new GapScanResult(start, end, loggedDates.size(), missing);
    }

    private static XSSFSheet findSheet(XSSFWorkbook workbook, String target) throws IOException {
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            String name = workbook.getSheetName(i).trim().replaceAll("[\\s_-]+", "");
            if (name.equalsIgnoreCase(target.replaceAll("[\\s_-]+", ""))) return workbook.getSheetAt(i);
        }
        throw new IOException("Required sheet '" + target + "' is missing.");
    }

    private static CellStyle[] captureStyles(XSSFSheet sheet, int count) {
        CellStyle[] styles = new CellStyle[count];
        for (int index = 1; index <= sheet.getLastRowNum(); index++) {
            Row row = sheet.getRow(index);
            if (row == null) continue;
            Cell date = row.getCell(0);
            Cell value = row.getCell(1);
            if (date == null || date.getCellType() != CellType.NUMERIC || !DateUtil.isCellDateFormatted(date)
                || value == null || value.getCellType() != CellType.NUMERIC) continue;
            for (int column = 0; column < count; column++) {
                Cell cell = row.getCell(column);
                if (cell != null) styles[column] = cell.getCellStyle();
            }
            break;
        }
        return styles;
    }

    private static Row findOrCreateDateRow(XSSFSheet sheet, LocalDate date, CellStyle dateStyle) {
        for (int index = 1; index <= sheet.getLastRowNum(); index++) {
            Row row = sheet.getRow(index);
            if (row != null && date.equals(readDate(row.getCell(0)))) return row;
        }
        Row row = sheet.createRow(sheet.getLastRowNum() + 1);
        Cell cell = row.createCell(0);
        cell.setCellValue(date);
        if (dateStyle != null) {
            cell.setCellStyle(dateStyle);
        } else {
            CellStyle style = sheet.getWorkbook().createCellStyle();
            style.setDataFormat(sheet.getWorkbook().getCreationHelper().createDataFormat().getFormat("d-mmm-yy"));
            cell.setCellStyle(style);
        }
        return row;
    }

    private static LocalDate readDate(Cell cell) {
        if (cell == null) return null;
        if (cell.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(cell)) {
            return cell.getLocalDateTimeCellValue().toLocalDate();
        }
        if (cell.getCellType() != CellType.STRING) return null;
        String value = cell.getStringCellValue().trim();
        for (String format : DATE_FORMATS) {
            try {
                return LocalDate.parse(value, DateTimeFormatter.ofPattern(format, Locale.ENGLISH));
            } catch (RuntimeException ignored) { }
        }
        return null;
    }

    private static boolean hasValue(Cell cell) {
        if (cell == null || cell.getCellType() == CellType.BLANK) return false;
        if (cell.getCellType() == CellType.STRING) return !cell.getStringCellValue().isBlank();
        return true;
    }

    private static void setNumber(Row row, int column, double value, CellStyle[] styles) {
        Cell cell = row.getCell(column);
        if (cell == null) cell = row.createCell(column);
        cell.setCellValue(value);
        applyStyle(cell, column, styles);
    }

    private static void setText(Row row, int column, String value, CellStyle[] styles) {
        Cell cell = row.getCell(column);
        if (cell == null) cell = row.createCell(column);
        cell.setCellValue(value == null ? "" : value);
        applyStyle(cell, column, styles);
    }

    private static void setFormula(Row row, int column, String formula, CellStyle[] styles) {
        Cell cell = row.getCell(column);
        if (cell == null) cell = row.createCell(column);
        cell.setCellFormula(formula);
        applyStyle(cell, column, styles);
    }

    private static void applyStyle(Cell cell, int column, CellStyle[] styles) {
        if (column < styles.length && styles[column] != null) cell.setCellStyle(styles[column]);
    }

    private static void removeCell(Row row, int column) {
        Cell cell = row.getCell(column);
        if (cell != null) row.removeCell(cell);
    }

    private static String safeMessage(Exception exception) {
        return exception.getMessage() == null ? exception.getClass().getSimpleName() : exception.getMessage();
    }

    public record UploadedPdf(String filename, byte[] bytes) { }
    public record ProcessResult(byte[] workbook, int updatedReports, List<String> warnings) { }
    public record GapScanResult(LocalDate startDate, LocalDate endDate, int loggedDates, List<LocalDate> missingDates) { }
}