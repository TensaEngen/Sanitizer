package com.nemsa.gridextractor;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;

final class PdfReportParser {
    private static final String[] FEEDER_NAMES = {
        "PTCEXPRESS", "SANKYO", "PULK IT", "INDUSTRIAL", "ALAUSA", "CHIKI CHIKI", "AGO II", "ASWANI"
    };
    private static final Pattern FILE_DATE = Pattern.compile("(?:DB)?(\\d{2})[-_.]?(\\d{2})[-_.]?(\\d{4})");
    private static final Pattern HEADER_DATE = Pattern.compile(
        "DAILY OPERATIONAL REPORT(?:\\s+OF\\s+[A-Z]+)?\\s+(\\d{1,2})[/.-](\\d{1,2})[/.-](\\d{4})",
        Pattern.CASE_INSENSITIVE
    );
    private static final Pattern NUMBER = Pattern.compile("[\\d,]+(?:\\.\\d+)?");

    GridReport parse(String filename, byte[] pdfBytes) throws IOException {
        GridReport report = new GridReport();
        report.reportDate = dateFromFilename(filename);

        try (PDDocument document = PDDocument.load(new ByteArrayInputStream(pdfBytes))) {
            if (document.getNumberOfPages() == 0) throw new IOException("The PDF has no pages.");
            PDFTextStripper stripper = new PDFTextStripper();
            List<String> pages = new ArrayList<>(document.getNumberOfPages());
            for (int page = 1; page <= document.getNumberOfPages(); page++) {
                stripper.setStartPage(page);
                stripper.setEndPage(page);
                stripper.setSortByPosition(true);
                pages.add(stripper.getText(document));
            }

            String firstPage = pages.get(0);
            if (report.reportDate == null) report.reportDate = dateFromText(firstPage);
            report.peakGen = metric(firstPage, "PEAK GENERATION");
            report.highestVolt = metric(firstPage, "HIGHEST VOLTAGE FOR THE DAY");
            report.lowestVolt = metric(firstPage, "LOWEST VOLTAGE FOR THE DAY");
            report.highestFreq = metric(firstPage, "HIGHEST FREQUENCY");
            report.lowestFreq = metric(firstPage, "LOWEST FREQUENCY");

            if (pages.size() > 1) {
                Matcher totals = Pattern.compile("TOTAL\\s+(" + NUMBER + ")\\s+(" + NUMBER + ")\\s+(" + NUMBER + ")\\s+(" + NUMBER + ")")
                    .matcher(pages.get(1));
                if (totals.find()) {
                    report.energyGenMwh = number(totals.group(1));
                    report.energySentMwh = number(totals.group(3));
                }
            }

            int feederPage = -1;
            int constraintsPage = -1;
            for (int index = 0; index < pages.size(); index++) {
                String upper = pages.get(index).toUpperCase(Locale.ROOT);
                if (upper.contains("PTCEXPRESS") || upper.contains("TABLE 17B")) feederPage = index + 1;
                if (upper.contains("4.0") && upper.contains("GAS")) constraintsPage = index + 1;
            }
            if (feederPage > 0) {
                stripper.setStartPage(feederPage);
                stripper.setEndPage(feederPage);
                stripper.setSortByPosition(true);
                parseFeeders(stripper.getText(document), report);
            } else {
                initializeFeeders(report);
            }
            if (constraintsPage > 0) {
                stripper.setStartPage(constraintsPage);
                stripper.setEndPage(constraintsPage);
                stripper.setSortByPosition(false);
                parseConstraints(stripper.getText(document), report);
            }
        }
        return report;
    }

    private static LocalDate dateFromFilename(String filename) {
        Matcher match = FILE_DATE.matcher(filename.toUpperCase(Locale.ROOT));
        if (!match.find()) return null;
        try {
            return LocalDate.of(Integer.parseInt(match.group(3)), Integer.parseInt(match.group(2)), Integer.parseInt(match.group(1)));
        } catch (RuntimeException ignored) {
            return null;
        }
    }

    private static LocalDate dateFromText(String text) {
        Matcher match = HEADER_DATE.matcher(text);
        if (!match.find()) return null;
        try {
            return LocalDate.of(Integer.parseInt(match.group(3)), Integer.parseInt(match.group(2)), Integer.parseInt(match.group(1)));
        } catch (RuntimeException ignored) {
            return null;
        }
    }

    private static double metric(String text, String label) {
        Matcher match = Pattern.compile(Pattern.quote(label) + "\\s+(" + NUMBER + ")", Pattern.CASE_INSENSITIVE).matcher(text);
        return match.find() ? number(match.group(1)) : 0.0;
    }

    private static double number(String value) {
        return Double.parseDouble(value.replace(",", ""));
    }

    private static void initializeFeeders(GridReport report) {
        for (String name : FEEDER_NAMES) report.feeders.put(name, new GridReport.Feeder());
    }

    private static void parseFeeders(String text, GridReport report) {
        initializeFeeders(report);
        List<String> remarks = new ArrayList<>();
        for (String name : FEEDER_NAMES) {
            Pattern pattern = Pattern.compile(Pattern.quote(name)
                + "\\s+([\\d.]+)\\s*MW\\s+([\\d.]+)\\s+([\\d:]+)\\s+(\\d+)(?:\\s+([A-Za-z0-9 /-]+))?",
                Pattern.CASE_INSENSITIVE);
            for (String line : text.split("\\r?\\n")) {
                Matcher match = pattern.matcher(line);
                if (!match.find()) continue;
                GridReport.Feeder feeder = report.feeders.get(name);
                feeder.allocatedMw = number(match.group(1));
                feeder.hours = number(match.group(4));
                String remark = match.group(5);
                if (remark != null && !remark.isBlank() && !remark.equalsIgnoreCase("NIL") && !remark.equalsIgnoreCase("NILL")) {
                    remarks.add(name + ": " + remark.trim());
                }
                break;
            }
        }
        report.bilateralRemarks = String.join("; ", remarks);
    }

    private static void parseConstraints(String text, GridReport report) {
        String section = "";
        Pattern rowPattern = Pattern.compile("^(?:MW\\s+)?(\\d+)\\s+([\\d.]+)\\s+([\\d.]+)\\s+([\\d.]+)");
        for (String line : text.split("\\r?\\n")) {
            String trimmed = line.trim().toUpperCase(Locale.ROOT);
            if (trimmed.equals("4.0") || trimmed.equals("4.1") || trimmed.startsWith("4.0 DUE TO GAS")) {
                section = "4.0";
                continue;
            } else if (trimmed.equals("4.2") || trimmed.startsWith("4.2 DUE TO LINE")) {
                section = "4.2";
                continue;
            } else if (trimmed.equals("4.3") || trimmed.startsWith("4.3 DUE TO LOW")) {
                section = "4.3";
                continue;
            } else if (trimmed.equals("4.4") || trimmed.startsWith("4.4 DUE TO WATER")) {
                section = "4.4";
                continue;
            } else if (trimmed.startsWith("5.0") || trimmed.contains("UN-UTILIZED GENERATION CAPABILITY") || trimmed.contains("DIFFERENCE (MW)")) {
                section = "";
            }

            Matcher match = rowPattern.matcher(line.trim());
            if (!match.find()) continue;
            int station = Integer.parseInt(match.group(1));
            double mw = number(match.group(4));
            if (mw <= 0) continue;
            switch (section) {
                case "4.0" -> { report.gasMw += mw; report.gasStations = Math.max(report.gasStations, station); }
                case "4.2" -> { report.lineMw += mw; report.lineStations = Math.max(report.lineStations, station); }
                case "4.3" -> { report.discoMw += mw; report.discoStations = Math.max(report.discoStations, station); }
                case "4.4" -> { report.waterMw += mw; report.waterStations = Math.max(report.waterStations, station); }
                default -> { }
            }
        }
        report.gasMw = round(report.gasMw);
        report.lineMw = round(report.lineMw);
        report.discoMw = round(report.discoMw);
        report.waterMw = round(report.waterMw);
    }

    private static double round(double value) {
        return Math.round(value * 100.0) / 100.0;
    }
}