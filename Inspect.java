import java.io.File;
import java.io.FileInputStream;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.text.SimpleDateFormat;
import java.util.Date;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.regex.*;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.*;

public class Inspect {
    public static class DailyReport {
        public LocalDate reportDate;
        public double peakGen;
        public double energyGenMwh;
        public double energyGenMw;
        public double energySentMwh;
        public double energySentMw;
        
        public double totalCollapse = 0.0;
        public double partialCollapse = 0.0;
        
        public double gasMW;
        public int gasStations;
        public double lineMW;
        public int lineStations;
        public double discoMW;
        public int discoStations;
        public double waterMW;
        public int waterStations;
        
        public double highestFreq;
        public double lowestFreq;
        public double highestVolt;
        public double lowestVolt;
        
        public Map<String, FeederData> feeders = new LinkedHashMap<>();
        public String bilateralRemarks = "";
    }
    
    public static class FeederData {
        public double allocatedMW;
        public double hours;
        public String remark = "";
    }
    
    public static DailyReport parsePdf(File pdfFile) throws Exception {
        DailyReport rep = new DailyReport();
        
        String name = pdfFile.getName().toUpperCase();
        Matcher mDateFile = Pattern.compile("DB(\\d{2})(\\d{2})(\\d{4})").matcher(name);
        if (mDateFile.find()) {
            int d = Integer.parseInt(mDateFile.group(1));
            int m = Integer.parseInt(mDateFile.group(2));
            int y = Integer.parseInt(mDateFile.group(3));
            rep.reportDate = LocalDate.of(y, m, d);
        }
        
        PDDocument doc = PDDocument.load(pdfFile);
        PDFTextStripper stripper = new PDFTextStripper();
        
        // 1. PAGE 1
        stripper.setStartPage(1);
        stripper.setEndPage(1);
        stripper.setSortByPosition(true);
        String p1 = stripper.getText(doc);
        
        if (rep.reportDate == null) {
            Matcher mDateText = Pattern.compile("DAILY OPERATIONAL REPORT OF\\s+[A-Z]+\\s+(\\d{2})/(\\d{2})/(\\d{4})").matcher(p1);
            if (mDateText.find()) {
                int d = Integer.parseInt(mDateText.group(1));
                int m = Integer.parseInt(mDateText.group(2));
                int y = Integer.parseInt(mDateText.group(3));
                rep.reportDate = LocalDate.of(y, m, d);
            }
        }
        
        // Peak Gen
        Matcher mPeak = Pattern.compile("PEAK GENERATION\\s+([\\d,]+\\.\\d{2})").matcher(p1);
        if (mPeak.find()) {
            rep.peakGen = Double.parseDouble(mPeak.group(1).replace(",", ""));
        }
        
        // Voltages
        Matcher mVoltH = Pattern.compile("HIGHEST VOLTAGE FOR THE DAY\\s+([\\d,]+(?:\\.\\d+)?)").matcher(p1);
        if (mVoltH.find()) {
            rep.highestVolt = Double.parseDouble(mVoltH.group(1).replace(",", ""));
        }
        Matcher mVoltL = Pattern.compile("LOWEST VOLTAGE FOR THE DAY\\s+([\\d,]+(?:\\.\\d+)?)").matcher(p1);
        if (mVoltL.find()) {
            rep.lowestVolt = Double.parseDouble(mVoltL.group(1).replace(",", ""));
        }
        
        // Frequencies
        Matcher mFreqH = Pattern.compile("HIGHEST FREQUENCY\\s+([\\d,]+\\.\\d{2})").matcher(p1);
        if (mFreqH.find()) {
            rep.highestFreq = Double.parseDouble(mFreqH.group(1).replace(",", ""));
        }
        Matcher mFreqL = Pattern.compile("LOWEST FREQUENCY\\s+([\\d,]+\\.\\d{2})").matcher(p1);
        if (mFreqL.find()) {
            rep.lowestFreq = Double.parseDouble(mFreqL.group(1).replace(",", ""));
        }
        
        // 2. PAGE 2
        stripper.setStartPage(2);
        stripper.setEndPage(2);
        stripper.setSortByPosition(true);
        String p2 = stripper.getText(doc);
        
        Matcher mTot = Pattern.compile("TOTAL\\s+([\\d,]+\\.\\d{2})\\s+([\\d,]+\\.\\d{2})\\s+([\\d,]+\\.\\d{2})\\s+([\\d,]+\\.\\d{2})").matcher(p2);
        if (mTot.find()) {
            rep.energyGenMwh = Double.parseDouble(mTot.group(1).replace(",", ""));
            rep.energyGenMw = Double.parseDouble(mTot.group(2).replace(",", ""));
            rep.energySentMwh = Double.parseDouble(mTot.group(3).replace(",", ""));
            rep.energySentMw = Double.parseDouble(mTot.group(4).replace(",", ""));
        }
        
        // 3. PAGE 4 (Bilateral Feeders)
        stripper.setStartPage(4);
        stripper.setEndPage(4);
        stripper.setSortByPosition(true);
        String p4 = stripper.getText(doc);
        
        parseTable17B(p4, rep);
        
        // 4. PAGE 5 (Section 4 Constraints)
        stripper.setStartPage(5);
        stripper.setEndPage(5);
        stripper.setSortByPosition(false);
        String p5 = stripper.getText(doc);
        
        parseSection4(p5, rep);
        
        doc.close();
        return rep;
    }
    
    private static void parseTable17B(String text, DailyReport rep) {
        String[] feederNames = {
            "PTCEXPRESS", "SANKYO", "PULK IT", "INDUSTRIAL", "ALAUSA", "CHIKI CHIKI", "AGO II", "ASWANI"
        };
        for (String name : feederNames) {
            rep.feeders.put(name, new FeederData());
        }
        
        List<String> remarks = new ArrayList<>();
        
        // Pattern: [FEEDER_NAME]\s+([0-9.]+)MW\s+([0-9.]+)\s+([0-9:]+)\s+([0-9]+)(?:\s+([A-Za-z0-9 /-]+))?
        // Let's search line by line in text
        for (String line : text.split("\r?\n")) {
            for (String name : feederNames) {
                if (line.toUpperCase().contains(name)) {
                    Pattern p = Pattern.compile(Pattern.quote(name) + "\\s+([\\d.]+)\\s*MW\\s+([\\d.]+)\\s+([\\d:]+)\\s+(\\d+)(?:\\s+([A-Za-z0-9 /-]+))?", Pattern.CASE_INSENSITIVE);
                    Matcher m = p.matcher(line);
                    if (m.find()) {
                        FeederData fd = rep.feeders.get(name);
                        fd.allocatedMW = Double.parseDouble(m.group(1));
                        fd.hours = Double.parseDouble(m.group(4));
                        String rem = m.group(5);
                        if (rem != null) {
                            rem = rem.trim();
                            // Clean up trailing table parts if any
                            if (rem.contains("1.7D") || rem.contains("FEEDERS") || rem.contains("NIGELEC") || rem.contains("KAM") || rem.contains("INNER") || rem.contains("NDHPC") || rem.contains("line 2")) {
                                rem = rem.replaceAll("(1\\.7D.*|FEEDERS.*|NIGELEC.*|KAM.*|INNER.*|NDHPC.*|line 2.*)", "").trim();
                            }
                            if (!rem.isEmpty() && !rem.equalsIgnoreCase("NIL") && !rem.equalsIgnoreCase("NILL")) {
                                fd.remark = rem;
                                remarks.add(name + ": " + rem);
                            }
                        }
                    }
                }
            }
        }
        rep.bilateralRemarks = String.join("; ", remarks);
    }
    
    private static void parseSection4(String text, DailyReport rep) {
        // In sortByPosition(false), the top of Page 5 has the raw constraint tables:
        // 4.0
        // ...
        // 4.2
        // ...
        // 4.3
        // ...
        // 4.4
        // ...
        // Let's parse each section block by splitting or looking at lines
        String[] lines = text.split("\r?\n");
        String currentSection = "";
        
        for (String line : lines) {
            String trimmed = line.trim();
            if (trimmed.equals("4.0") || trimmed.equals("4.1") || trimmed.startsWith("4.0 DUE TO GAS")) {
                currentSection = "4.0";
                continue;
            } else if (trimmed.equals("4.2") || trimmed.startsWith("4.2 DUE TO LINE")) {
                currentSection = "4.2";
                continue;
            } else if (trimmed.equals("4.3") || trimmed.startsWith("4.3 DUE TO LOW")) {
                currentSection = "4.3";
                continue;
            } else if (trimmed.equals("4.4") || trimmed.startsWith("4.4 DUE TO WATER")) {
                currentSection = "4.4";
                continue;
            } else if (trimmed.startsWith("5.0") || trimmed.contains("UN-UTILIZED GENERATION CAPABILITY") || trimmed.contains("DIFFERENCE (MW)")) {
                if (currentSection.equals("4.4") || currentSection.equals("4.3") || currentSection.equals("4.2") || currentSection.equals("4.0")) {
                    currentSection = "";
                }
            }
            
            // If line is a row: e.g. "1 360.0 0.0 360.0" or "MW 2 20.0 0.0 20.0"
            Matcher mRow = Pattern.compile("^(?:MW\\s+)?(\\d+)\\s+([\\d.]+)\\s+([\\d.]+)\\s+([\\d.]+)").matcher(trimmed);
            if (mRow.find()) {
                int stationNum = Integer.parseInt(mRow.group(1));
                double diffMw = Double.parseDouble(mRow.group(4));
                if (diffMw > 0) {
                    if ("4.0".equals(currentSection)) {
                        rep.gasMW += diffMw;
                        if (stationNum > rep.gasStations) rep.gasStations = stationNum;
                    } else if ("4.2".equals(currentSection)) {
                        rep.lineMW += diffMw;
                        if (stationNum > rep.lineStations) rep.lineStations = stationNum;
                    } else if ("4.3".equals(currentSection)) {
                        rep.discoMW += diffMw;
                        if (stationNum > rep.discoStations) rep.discoStations = stationNum;
                    } else if ("4.4".equals(currentSection)) {
                        rep.waterMW += diffMw;
                        if (stationNum > rep.waterStations) rep.waterStations = stationNum;
                    }
                }
            }
        }
        
        // Round to 2 decimal places to avoid IEEE 754 precision issues
        rep.gasMW = Math.round(rep.gasMW * 100.0) / 100.0;
        rep.lineMW = Math.round(rep.lineMW * 100.0) / 100.0;
        rep.discoMW = Math.round(rep.discoMW * 100.0) / 100.0;
        rep.waterMW = Math.round(rep.waterMW * 100.0) / 100.0;
    }
    
    public static void main(String[] args) throws Exception {
        File dir = new File("C:/Users/HomePC/Downloads/January 2026 Data");
        File[] pdfs = dir.listFiles((d, name) -> name.toLowerCase().endsWith(".pdf"));
        Arrays.sort(pdfs, Comparator.comparing(File::getName));
        
        for (File pdf : pdfs) {
            DailyReport r = parsePdf(pdf);
            System.out.println(String.format("[%s] %s | Peak=%.2f | GenMwh=%.2f | SentMwh=%.2f | Freq=%.2f/%.2f | Volt=%.1f/%.1f | Gas=%.1f(%d) | Line=%.1f(%d) | Disco=%.1f(%d) | Water=%.1f(%d)",
                pdf.getName(), r.reportDate, r.peakGen, r.energyGenMwh, r.energySentMwh, r.highestFreq, r.lowestFreq, r.highestVolt, r.lowestVolt,
                r.gasMW, r.gasStations, r.lineMW, r.lineStations, r.discoMW, r.discoStations, r.waterMW, r.waterStations));
        }
    }
}

