package com.nemsa.gridextractor;

import java.io.IOException;
import java.time.LocalDate;
import java.util.List;
import java.util.Map;

import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

@RestController
@RequestMapping("/api")
public class GridExtractorController {
    private static final MediaType XLSX = MediaType.parseMediaType(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");

    private final ExcelWorkbookService workbookService;

    public GridExtractorController(ExcelWorkbookService workbookService) {
        this.workbookService = workbookService;
    }

    @GetMapping("/health")
    public Map<String, String> health() {
        return Map.of("status", "ready");
    }

    @PostMapping(value = "/process", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<byte[]> process(
        @RequestParam("workbook") MultipartFile workbook,
        @RequestParam("pdfs") List<MultipartFile> pdfs
    ) throws IOException {
        validateWorkbook(workbook);
        if (pdfs == null || pdfs.isEmpty()) throw new IllegalArgumentException("Upload at least one daily PDF report.");

        List<ExcelWorkbookService.UploadedPdf> uploads = pdfs.stream().map(file -> {
            String filename = file.getOriginalFilename() == null ? "report.pdf" : file.getOriginalFilename();
            if (!filename.toLowerCase().endsWith(".pdf")) throw new IllegalArgumentException(filename + " is not a PDF.");
            try {
                return new ExcelWorkbookService.UploadedPdf(filename, file.getBytes());
            } catch (IOException ex) {
                throw new IllegalArgumentException("Could not read " + filename + ".", ex);
            }
        }).toList();

        ExcelWorkbookService.ProcessResult result = workbookService.updateWorkbook(workbook.getBytes(), uploads);
        String originalName = workbook.getOriginalFilename() == null ? "master.xlsx" : workbook.getOriginalFilename();
        String downloadName = originalName.replaceFirst("(?i)\\.xlsx$", "") + "_updated.xlsx";
        return ResponseEntity.ok()
            .contentType(XLSX)
            .header(HttpHeaders.CONTENT_DISPOSITION, ContentDisposition.attachment().filename(downloadName).build().toString())
            .header("X-Updated-Reports", Integer.toString(result.updatedReports()))
            .header("X-Warning-Count", Integer.toString(result.warnings().size()))
            .header("X-Processing-Warnings", String.join(" | ", result.warnings()))
            .body(result.workbook());
    }

    @PostMapping(value = "/scan-gaps", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ExcelWorkbookService.GapScanResult scanGaps(
        @RequestParam("workbook") MultipartFile workbook,
        @RequestParam(value = "startDate", required = false) LocalDate startDate,
        @RequestParam(value = "endDate", required = false) LocalDate endDate
    ) throws IOException {
        validateWorkbook(workbook);
        return workbookService.scanGaps(workbook.getBytes(), startDate, endDate);
    }

    private static void validateWorkbook(MultipartFile workbook) {
        if (workbook == null || workbook.isEmpty()) throw new IllegalArgumentException("Upload a master .xlsx workbook.");
        String name = workbook.getOriginalFilename();
        if (name == null || !name.toLowerCase().endsWith(".xlsx")) {
            throw new IllegalArgumentException("The master workbook must be an .xlsx file.");
        }
    }
}