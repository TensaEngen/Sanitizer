package com.nemsa.gridextractor;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.ByteArrayOutputStream;
import java.time.LocalDate;
import java.util.List;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

class ExcelWorkbookServiceTests {
    private final ExcelWorkbookService service = new ExcelWorkbookService();

    @Test
    void gapScanTreatsDateOnlyRowsAsMissingAndHonorsRequestedRange() throws Exception {
        byte[] workbookBytes;
        try (XSSFWorkbook workbook = new XSSFWorkbook(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            var sheet = workbook.createSheet("Generation Data");
            var dateStyle = workbook.createCellStyle();
            dateStyle.setDataFormat(workbook.getCreationHelper().createDataFormat().getFormat("yyyy-mm-dd"));
            sheet.createRow(0).createCell(1).setCellValue("Peak Generation");
            var first = sheet.createRow(1);
            var firstDate = first.createCell(0);
            firstDate.setCellValue(LocalDate.of(2026, 1, 1));
            firstDate.setCellStyle(dateStyle);
            first.createCell(1).setCellValue(5100.0);
            var emptyDate = sheet.createRow(2).createCell(0);
            emptyDate.setCellValue(LocalDate.of(2026, 1, 2));
            emptyDate.setCellStyle(dateStyle);
            var third = sheet.createRow(3);
            var thirdDate = third.createCell(0);
            thirdDate.setCellValue(LocalDate.of(2026, 1, 3));
            thirdDate.setCellStyle(dateStyle);
            third.createCell(1).setCellValue(5200.0);
            workbook.write(output);
            workbookBytes = output.toByteArray();
        }

        ExcelWorkbookService.GapScanResult result = service.scanGaps(
            workbookBytes,
            LocalDate.of(2026, 1, 1),
            LocalDate.of(2026, 1, 4)
        );

        assertEquals(2, result.loggedDates());
        assertEquals(List.of(LocalDate.of(2026, 1, 2), LocalDate.of(2026, 1, 4)), result.missingDates());
    }
}