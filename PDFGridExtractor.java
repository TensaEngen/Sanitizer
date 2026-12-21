/*
 * PDFGridExtractor.java
 * Desktop utility to extract NEMSA grid operational reports from PDFs into Excel.
 */

import javax.swing.*;
import javax.swing.border.EmptyBorder;
import javax.swing.filechooser.FileNameExtensionFilter;
import java.awt.*;
import java.awt.datatransfer.DataFlavor;
import java.awt.dnd.*;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;
import java.beans.PropertyChangeEvent;
import java.beans.PropertyChangeListener;
import java.io.*;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.List;
import java.util.concurrent.ExecutionException;
import java.util.regex.*;
import javax.crypto.Mac;
import javax.crypto.spec.SecretKeySpec;
import java.security.InvalidKeyException;
import java.security.NoSuchAlgorithmException;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CreationHelper;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;

public class PDFGridExtractor extends JFrame {

    // UI elements
    private JButton browsePdfButton;
    private JButton browseFolderButton;
    private JButton browseExcelButton;
    private JButton openExcelButton;
    private JButton extractButton;
    private JButton cancelButton;
    private JButton scanGapsButton;
    private JLabel pdfFileLabel;
    private JLabel excelFileLabel;
    private JLabel licenseStatusLabel;
    private JButton activateLicenseButton;
    private JTextArea logArea;
    private JProgressBar progressBar;
    private JLabel statusLabel;

    // Active worker for cancellation support
    private ExtractionWorker activeWorker;

    // Selected files
    private File selectedPdfFile;
    private File selectedFolder;
    private File selectedExcelFile;

    private static final String APP_TITLE = "NEMSA PDF to Excel Extractor";
    private static final String DEFAULT_EXCEL_FILENAME = "EIMS NESI Data Capturing_January to 22.12.25_012043.xlsx";

    private static final String SHEET_GENERATION   = "Generation Data";
    private static final String SHEET_TRANSMISSION = "Transmission Data";
    private static final String SHEET_FEEDERS      = "Bilateral Feeders";

    private static final String[] FEEDER_NAMES = {
        "PTCEXPRESS", "SANKYO", "PULK IT", "INDUSTRIAL", "ALAUSA", "CHIKI CHIKI", "AGO II", "ASWANI"
    };

    private static final DateTimeFormatter[] DATE_PARSERS = {
        DateTimeFormatter.ofPattern("yyyy-MM-dd"),
        DateTimeFormatter.ofPattern("dd/MM/yyyy"),
        DateTimeFormatter.ofPattern("dd-MM-yyyy"),
        DateTimeFormatter.ofPattern("d/M/yyyy"),
        DateTimeFormatter.ofPattern("d-M-yyyy"),
        DateTimeFormatter.ofPattern("d-MMM-yy", Locale.ENGLISH),
        DateTimeFormatter.ofPattern("dd-MMM-yy", Locale.ENGLISH),
        DateTimeFormatter.ofPattern("d-MMM-yyyy", Locale.ENGLISH),
        DateTimeFormatter.ofPattern("dd-MMM-yyyy", Locale.ENGLISH),
        DateTimeFormatter.ofPattern("yyyy/MM/dd")
    };

    public static class DailyReport {
        public LocalDate reportDate;
        public double peakGen, energyGenMwh, energyGenMw, energySentMwh, energySentMw;
        public double totalCollapse, partialCollapse;
        public double gasMW, lineMW, discoMW, waterMW;
        public int gasStations, lineStations, discoStations, waterStations;
        public double highestFreq, lowestFreq, highestVolt, lowestVolt;
        public Map<String, FeederData> feeders = new LinkedHashMap<>();
        public String bilateralRemarks = "";
    }

    public static class FeederData {
        public double allocatedMW, hours;
        public String remark = "";
    }

    // --- LICENSE MANAGEMENT ---
    private static final String LICENSE_FILE = System.getProperty("user.home") + File.separator + ".nemsa_license.dat";
    private static final String SECRET_SALT = "NEMSA_2026_SECURE_SALT";
    private static String licensedTo = null;

    private static boolean isActivated() {
        if (licensedTo != null) return true;
        try {
            if (!new File(LICENSE_FILE).exists()) return false;
            Properties props = new Properties();
            try (FileInputStream fis = new FileInputStream(LICENSE_FILE)) {
                props.load(fis);
            }
            String name = props.getProperty("name");
            String key = props.getProperty("key");
            if (verifyKey(name, key)) {
                licensedTo = name;
                return true;
            }
        } catch (Exception e) {
            e.printStackTrace();
        }
        return false;
    }

    private static int getDaysRemaining() {
        try {
            File licenseFile = new File(LICENSE_FILE);
            if (!licenseFile.exists()) {
                // First run: create trial file
                Properties props = new Properties();
                props.setProperty("installDate", String.valueOf(System.currentTimeMillis()));
                try (FileOutputStream fos = new FileOutputStream(LICENSE_FILE)) {
                    props.store(fos, "NEMSA Trial");
                }
                return 7;
            }
            Properties props = new Properties();
            try (FileInputStream fis = new FileInputStream(LICENSE_FILE)) {
                props.load(fis);
            }
            if (props.containsKey("key")) return 999; // Activated

            long installDate = Long.parseLong(props.getProperty("installDate"));
            long daysElapsed = (System.currentTimeMillis() - installDate) / (1000 * 60 * 60 * 24);
            return (int) Math.max(0, 7 - daysElapsed);
        } catch (Exception e) {
            return 0; // Lock if trial file corrupted
        }
    }

    private static boolean verifyKey(String name, String key) {
        try {
            Mac sha256_HMAC = Mac.getInstance("HmacSHA256");
            SecretKeySpec secret_key = new SecretKeySpec(SECRET_SALT.getBytes(), "HmacSHA256");
            sha256_HMAC.init(secret_key);
            String hash = Base64.getEncoder().encodeToString(sha256_HMAC.doFinal(name.getBytes()));
            return hash.equals(key);
        } catch (NoSuchAlgorithmException | InvalidKeyException e) {
            return false;
        }
    }

    private static void activate(String name, String key) throws IOException {
        Properties props = new Properties();
        props.setProperty("name", name);
        props.setProperty("key", key);
        try (FileOutputStream fos = new FileOutputStream(LICENSE_FILE)) {
            props.store(fos, "NEMSA License");
        }
        licensedTo = name;
    }

    public PDFGridExtractor() {
        super(APP_TITLE);
        initializeUI();
        autoDetectMasterExcel(null);
        updateLicenseStatus();
    }

    private void initializeUI() {
        setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        setSize(860, 680);
        setMinimumSize(new Dimension(700, 520));
        setLocationRelativeTo(null);
        setLayout(new BorderLayout(10, 10));

        // File selection controls
        JPanel topContainer = new JPanel(new GridLayout(4, 1, 6, 6));
        topContainer.setBorder(BorderFactory.createCompoundBorder(
            new EmptyBorder(8, 8, 4, 8),
            BorderFactory.createTitledBorder("Input / Output File Selection")
        ));

        // PDF file/folder picker
        JPanel pdfRow = new JPanel(new FlowLayout(FlowLayout.LEFT, 10, 3));
        browsePdfButton = new JButton("1a. Browse PDF...");
        browsePdfButton.setPreferredSize(new Dimension(140, 28));
        browsePdfButton.setToolTipText("Select a single daily PDF report");
        browsePdfButton.setCursor(new Cursor(Cursor.HAND_CURSOR));

        browseFolderButton = new JButton("1b. Batch Folder...");
        browseFolderButton.setPreferredSize(new Dimension(140, 28));
        browseFolderButton.setToolTipText("Select a folder containing multiple daily PDF reports");
        browseFolderButton.setCursor(new Cursor(Cursor.HAND_CURSOR));

        pdfFileLabel = new JLabel("No PDF or Folder selected");
        pdfFileLabel.setPreferredSize(new Dimension(530, 25));
        pdfFileLabel.setForeground(Color.GRAY);

        pdfRow.add(browsePdfButton);
        pdfRow.add(browseFolderButton);
        pdfRow.add(pdfFileLabel);

        // Excel file picker
        JPanel excelRow = new JPanel(new FlowLayout(FlowLayout.LEFT, 10, 3));
        browseExcelButton = new JButton("2. Master Excel...");
        browseExcelButton.setPreferredSize(new Dimension(140, 28));
        browseExcelButton.setToolTipText("Select the master Excel database (.xlsx)");
        browseExcelButton.setCursor(new Cursor(Cursor.HAND_CURSOR));

        excelFileLabel = new JLabel("Searching for master Excel file...");
        excelFileLabel.setPreferredSize(new Dimension(680, 25));
        excelFileLabel.setForeground(Color.GRAY);

        excelRow.add(browseExcelButton);
        excelRow.add(excelFileLabel);

        // Action buttons
        JPanel actionRow = new JPanel(new FlowLayout(FlowLayout.LEFT, 10, 3));
        extractButton = new JButton("Extract & Update Excel");
        extractButton.setFont(new Font("SansSerif", Font.BOLD, 12));
        extractButton.setPreferredSize(new Dimension(220, 30));
        extractButton.setToolTipText("Parse the PDF(s) and update matching date rows in master Excel");
        extractButton.setCursor(new Cursor(Cursor.HAND_CURSOR));
        extractButton.setEnabled(false);

        cancelButton = new JButton("Cancel");
        cancelButton.setPreferredSize(new Dimension(100, 30));
        cancelButton.setToolTipText("Stop the currently running extraction");
        cancelButton.setCursor(new Cursor(Cursor.HAND_CURSOR));
        cancelButton.setEnabled(false);

        openExcelButton = new JButton("Open Master Excel");
        openExcelButton.setPreferredSize(new Dimension(160, 30));
        openExcelButton.setToolTipText("Open the modified master Excel file in Microsoft Excel");
        openExcelButton.setCursor(new Cursor(Cursor.HAND_CURSOR));
        openExcelButton.setEnabled(false);

        scanGapsButton = new JButton("Scan Excel Gaps");
        scanGapsButton.setPreferredSize(new Dimension(140, 30));
        scanGapsButton.setToolTipText("Scan the historical master Excel file for missing dates");
        scanGapsButton.setCursor(new Cursor(Cursor.HAND_CURSOR));
        scanGapsButton.setEnabled(false);

        actionRow.add(extractButton);
        actionRow.add(cancelButton);
        actionRow.add(openExcelButton);
        actionRow.add(scanGapsButton);

        JPanel licenseRow = new JPanel(new FlowLayout(FlowLayout.RIGHT, 8, 2));
        licenseStatusLabel = new JLabel("Checking license...");
        activateLicenseButton = new JButton("Activate License");
        activateLicenseButton.addActionListener(e -> showActivationDialog());
        licenseRow.add(licenseStatusLabel);
        licenseRow.add(activateLicenseButton);

        topContainer.add(pdfRow);
        topContainer.add(excelRow);
        topContainer.add(actionRow);
        topContainer.add(licenseRow);

        // Log console
        logArea = new JTextArea();
        logArea.setEditable(false);
        logArea.setFont(new Font("Consolas", Font.PLAIN, 12));
        logArea.setBackground(new Color(22, 24, 28));
        logArea.setForeground(new Color(210, 255, 210));
        logArea.setCaretColor(new Color(210, 255, 210));
        logArea.setMargin(new Insets(8, 8, 8, 8));
        logArea.setLineWrap(true);
        logArea.setWrapStyleWord(true);

        JScrollPane scrollPane = new JScrollPane(logArea);
        scrollPane.setBorder(BorderFactory.createTitledBorder("Real-Time Execution Log"));

        // Progress bar & status
        JPanel bottomPanel = new JPanel(new BorderLayout(8, 6));
        bottomPanel.setBorder(new EmptyBorder(4, 10, 10, 10));

        progressBar = new JProgressBar(0, 100);
        progressBar.setValue(0);
        progressBar.setStringPainted(true);
        progressBar.setString("Ready (0%)");
        progressBar.setPreferredSize(new Dimension(progressBar.getPreferredSize().width, 22));

        statusLabel = new JLabel("Ready. Select a PDF file or folder to begin extraction.");
        statusLabel.setFont(new Font("SansSerif", Font.PLAIN, 12));
        statusLabel.setForeground(new Color(50, 50, 50));

        bottomPanel.add(progressBar, BorderLayout.NORTH);
        bottomPanel.add(statusLabel, BorderLayout.SOUTH);

        add(topContainer, BorderLayout.NORTH);
        add(scrollPane, BorderLayout.CENTER);
        add(bottomPanel, BorderLayout.SOUTH);

        registerListeners();
        setupDragAndDrop();

        appendLog("=== NEMSA Grid Operational Report Extractor ===");
        appendLog("Target Sheets: '" + SHEET_GENERATION + "', '" + SHEET_TRANSMISSION + "', '" + SHEET_FEEDERS + "'");
        appendLog("Tip: You can drag and drop PDF files, folders, or Excel workbooks directly into the window.");
        appendLog("");
    }

    // ====================================================================
    //  DRAG AND DROP SUPPORT
    // ====================================================================

    private void setupDragAndDrop() {
        DropTargetListener dtl = new DropTargetAdapter() {
            @Override
            public void drop(DropTargetDropEvent dtde) {
                try {
                    dtde.acceptDrop(DnDConstants.ACTION_COPY_OR_MOVE);
                    @SuppressWarnings("unchecked")
                    List<File> droppedFiles = (List<File>) dtde.getTransferable().getTransferData(DataFlavor.javaFileListFlavor);
                    if (droppedFiles != null && !droppedFiles.isEmpty()) {
                        handleDroppedFiles(droppedFiles);
                    }
                    dtde.dropComplete(true);
                } catch (Exception ex) {
                    appendLog("[ERROR] Drag & Drop processing failed: " + ex.getMessage());
                    dtde.dropComplete(false);
                }
            }
        };

        new DropTarget(this, dtl);
        new DropTarget(logArea, dtl);
    }

    private void handleDroppedFiles(List<File> files) {
        for (File f : files) {
            if (f.isDirectory()) {
                selectedFolder = f;
                selectedPdfFile = null;

                File[] pdfs = selectedFolder.listFiles((d, name) -> name.toLowerCase().endsWith(".pdf"));
                int count = (pdfs != null) ? pdfs.length : 0;

                pdfFileLabel.setText("Folder: " + selectedFolder.getName() + " (" + count + " PDFs found)");
                pdfFileLabel.setForeground(new Color(0, 130, 0));
                pdfFileLabel.setToolTipText(selectedFolder.getAbsolutePath());

                appendLog("Dropped Folder: " + selectedFolder.getAbsolutePath() + " (" + count + " PDFs found)");

                if (selectedExcelFile == null || !selectedExcelFile.exists()) {
                    autoDetectMasterExcel(selectedFolder);
                }
                updateExtractButtonState();
                break;
            } else if (f.getName().toLowerCase().endsWith(".pdf")) {
                selectedPdfFile = f;
                selectedFolder = null;

                pdfFileLabel.setText("File: " + selectedPdfFile.getName() + " (" + formatFileSize(selectedPdfFile.length()) + ")");
                pdfFileLabel.setForeground(new Color(0, 130, 0));
                pdfFileLabel.setToolTipText(selectedPdfFile.getAbsolutePath());

                appendLog("Dropped PDF: " + selectedPdfFile.getAbsolutePath());

                if (selectedExcelFile == null || !selectedExcelFile.exists()) {
                    autoDetectMasterExcel(selectedPdfFile);
                }
                updateExtractButtonState();
                break;
            } else if (f.getName().toLowerCase().endsWith(".xlsx")) {
                selectedExcelFile = f;
                excelFileLabel.setText(selectedExcelFile.getName() + " (" + selectedExcelFile.getParent() + ")");
                excelFileLabel.setForeground(new Color(0, 130, 0));
                excelFileLabel.setToolTipText(selectedExcelFile.getAbsolutePath());
                openExcelButton.setEnabled(true);

                appendLog("Dropped Master Excel: " + selectedExcelFile.getAbsolutePath());
                updateExtractButtonState();
            }
        }
    }

    private void registerListeners() {
        browsePdfButton.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                handleBrowsePdf();
            }
        });

        browseFolderButton.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                handleBrowseFolder();
            }
        });

        browseExcelButton.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                handleBrowseExcel();
            }
        });

        openExcelButton.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                handleOpenExcel();
            }
        });

        extractButton.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                handleExtract();
            }
        });

        cancelButton.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                handleCancel();
            }
        });

        scanGapsButton.addActionListener(new ActionListener() {
            @Override
            public void actionPerformed(ActionEvent e) {
                handleScanExcelGaps();
            }
        });
    }

    private void handleCancel() {
        if (activeWorker != null && !activeWorker.isDone()) {
            int confirm = JOptionPane.showConfirmDialog(
                this,
                "Are you sure you want to cancel the extraction?",
                "Cancel Extraction",
                JOptionPane.YES_NO_OPTION,
                JOptionPane.QUESTION_MESSAGE
            );
            if (confirm == JOptionPane.YES_OPTION) {
                activeWorker.cancel(true);
                statusLabel.setText("Cancelling extraction...");
                appendLog("[USER] Cancellation requested. Stopping after current operation...");
                cancelButton.setEnabled(false);
            }
        }
    }

    // ====================================================================
    //  FILE BROWSING & AUTO-DETECTION
    // ====================================================================

    private void handleBrowsePdf() {
        JFileChooser fileChooser = new JFileChooser();
        fileChooser.setDialogTitle("Select a Daily PDF Grid Report");
        fileChooser.setFileSelectionMode(JFileChooser.FILES_ONLY);
        fileChooser.setAcceptAllFileFilterUsed(false);
        fileChooser.setFileFilter(new FileNameExtensionFilter("PDF Files (*.pdf)", "pdf"));

        File defaultDir = new File(System.getProperty("user.home"), "Downloads");
        if (defaultDir.exists()) fileChooser.setCurrentDirectory(defaultDir);

        int result = fileChooser.showOpenDialog(this);
        if (result == JFileChooser.APPROVE_OPTION) {
            selectedPdfFile = fileChooser.getSelectedFile();
            selectedFolder = null;
            pdfFileLabel.setText("File: " + selectedPdfFile.getName() + " (" + formatFileSize(selectedPdfFile.length()) + ")");
            pdfFileLabel.setForeground(new Color(0, 130, 0));
            pdfFileLabel.setToolTipText(selectedPdfFile.getAbsolutePath());

            appendLog("Single PDF Selected: " + selectedPdfFile.getAbsolutePath());

            if (selectedExcelFile == null || !selectedExcelFile.exists()) {
                autoDetectMasterExcel(selectedPdfFile);
            }
            updateExtractButtonState();
        }
    }

    private void handleBrowseFolder() {
        JFileChooser fileChooser = new JFileChooser();
        fileChooser.setDialogTitle("Select Folder with PDF Reports");
        fileChooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);
        fileChooser.setAcceptAllFileFilterUsed(false);

        File defaultDir = new File(System.getProperty("user.home"), "Downloads");
        if (defaultDir.exists()) fileChooser.setCurrentDirectory(defaultDir);

        int result = fileChooser.showOpenDialog(this);
        if (result == JFileChooser.APPROVE_OPTION) {
            selectedFolder = fileChooser.getSelectedFile();
            selectedPdfFile = null;

            File[] pdfs = selectedFolder.listFiles((d, name) -> name.toLowerCase().endsWith(".pdf"));
            int count = (pdfs != null) ? pdfs.length : 0;

            pdfFileLabel.setText("Folder: " + selectedFolder.getName() + " (" + count + " PDFs found)");
            pdfFileLabel.setForeground(new Color(0, 130, 0));
            pdfFileLabel.setToolTipText(selectedFolder.getAbsolutePath());

            appendLog("Batch Folder Selected: " + selectedFolder.getAbsolutePath() + " (" + count + " PDFs found)");

            if (selectedExcelFile == null || !selectedExcelFile.exists()) {
                autoDetectMasterExcel(selectedFolder);
            }
            updateExtractButtonState();
        }
    }

    private void handleBrowseExcel() {
        JFileChooser fileChooser = new JFileChooser();
        fileChooser.setDialogTitle("Select Master Excel Database");
        fileChooser.setFileSelectionMode(JFileChooser.FILES_ONLY);
        fileChooser.setAcceptAllFileFilterUsed(false);
        fileChooser.setFileFilter(new FileNameExtensionFilter("Excel Workbook (*.xlsx)", "xlsx"));

        File defaultDir = new File(System.getProperty("user.home"), "Downloads");
        if (defaultDir.exists()) fileChooser.setCurrentDirectory(defaultDir);

        int result = fileChooser.showOpenDialog(this);
        if (result == JFileChooser.APPROVE_OPTION) {
            selectedExcelFile = fileChooser.getSelectedFile();
            excelFileLabel.setText(selectedExcelFile.getName() + " (" + selectedExcelFile.getParent() + ")");
            excelFileLabel.setForeground(new Color(0, 130, 0));
            excelFileLabel.setToolTipText(selectedExcelFile.getAbsolutePath());
            openExcelButton.setEnabled(true);

            appendLog("Master Excel Selected: " + selectedExcelFile.getAbsolutePath());
            updateExtractButtonState();
        }
    }

    private void handleOpenExcel() {
        if (selectedExcelFile == null || !selectedExcelFile.exists()) {
            JOptionPane.showMessageDialog(this, "Master Excel file does not exist.", "File Error", JOptionPane.ERROR_MESSAGE);
            return;
        }
        try {
            if (Desktop.isDesktopSupported()) {
                Desktop.getDesktop().open(selectedExcelFile);
            } else {
                appendLog("[INFO] Desktop opening not supported on this platform.");
            }
        } catch (IOException ex) {
            appendLog("[ERROR] Failed to open Excel file: " + ex.getMessage());
            JOptionPane.showMessageDialog(this, "Could not open Excel file:\n" + ex.getMessage(), "Error", JOptionPane.ERROR_MESSAGE);
        }
    }

    private void autoDetectMasterExcel(File relativeTo) {
        File found = null;

        // Check same directory
        if (relativeTo != null) {
            File parent = relativeTo.isDirectory() ? relativeTo : relativeTo.getParentFile();
            if (parent != null) {
                File f = new File(parent, DEFAULT_EXCEL_FILENAME);
                if (f.exists()) found = f;
            }
        }

        // Check Downloads
        if (found == null) {
            File f = new File(System.getProperty("user.home") + "/Downloads", DEFAULT_EXCEL_FILENAME);
            if (f.exists()) found = f;
        }

        // Check Desktop
        if (found == null) {
            File f = new File(System.getProperty("user.home") + "/Desktop", DEFAULT_EXCEL_FILENAME);
            if (f.exists()) found = f;
        }

        // Check current working directory
        if (found == null) {
            File f = new File(DEFAULT_EXCEL_FILENAME);
            if (f.exists()) found = f;
        }

        if (found != null) {
            selectedExcelFile = found;
            excelFileLabel.setText("Auto-detected: " + found.getName() + " (" + found.getParent() + ")");
            excelFileLabel.setForeground(new Color(0, 130, 0));
            excelFileLabel.setToolTipText(found.getAbsolutePath());
            openExcelButton.setEnabled(true);
            appendLog("Auto-detected Master Excel: " + found.getAbsolutePath());
        } else {
            excelFileLabel.setText("Not found. Click '2. Master Excel...' to locate '" + DEFAULT_EXCEL_FILENAME + "'");
            excelFileLabel.setForeground(new Color(180, 50, 0));
        }
        updateExtractButtonState();
    }

    private void updateExtractButtonState() {
        boolean hasSource = (selectedPdfFile != null && selectedPdfFile.exists()) ||
                            (selectedFolder != null && selectedFolder.isDirectory());
        boolean hasExcel = (selectedExcelFile != null && selectedExcelFile.exists());
        boolean canExtract = hasSource && hasExcel && isLicensedOrTrial();
        extractButton.setEnabled(canExtract);
        if (scanGapsButton != null) scanGapsButton.setEnabled(hasExcel && isLicensedOrTrial());

        if (!isLicensedOrTrial()) {
            statusLabel.setText("Trial expired. Activate a license to continue.");
        } else if (canExtract) {
            statusLabel.setText("Ready to extract. Click 'Extract & Update Excel'.");
        } else if (hasExcel) {
            statusLabel.setText("Master Excel loaded. Ready to scan gaps.");
        } else {
            statusLabel.setText("Ready. Select a PDF file or folder to begin extraction.");
        }
        updateLicenseStatus();
    }

    private boolean isLicensedOrTrial() {
        return isActivated() || getDaysRemaining() > 0;
    }

    private boolean ensureLicensed() {
        if (isLicensedOrTrial()) return true;
        showActivationDialog();
        return isLicensedOrTrial();
    }

    private void handleScanExcelGaps() {
        if (!ensureLicensed()) return;
        if (selectedExcelFile == null || !selectedExcelFile.exists()) {
            JOptionPane.showMessageDialog(this, "Please select the master Excel file.", "Missing Excel File", JOptionPane.WARNING_MESSAGE);
            return;
        }

        browsePdfButton.setEnabled(false);
        browseFolderButton.setEnabled(false);
        browseExcelButton.setEnabled(false);
        extractButton.setEnabled(false);
        cancelButton.setEnabled(false);
        activateLicenseButton.setEnabled(false);
        scanGapsButton.setEnabled(false);
        openExcelButton.setEnabled(false);
        progressBar.setIndeterminate(true);
        progressBar.setString("Scanning...");
        statusLabel.setText("Scanning database for missing dates...");

        new ExcelGapScannerWorker(selectedExcelFile).execute();
    }

    // Runs extraction in background thread
    private void handleExtract() {
        if (!ensureLicensed()) return;
        List<File> filesToProcess = new ArrayList<>();
        if (selectedPdfFile != null && selectedPdfFile.exists()) {
            filesToProcess.add(selectedPdfFile);
        } else if (selectedFolder != null && selectedFolder.isDirectory()) {
            File[] pdfs = selectedFolder.listFiles((d, name) -> name.toLowerCase().endsWith(".pdf"));
            if (pdfs != null) {
                Arrays.sort(pdfs, Comparator.comparing(File::getName));
                filesToProcess.addAll(Arrays.asList(pdfs));
            }
        }

        if (filesToProcess.isEmpty()) {
            JOptionPane.showMessageDialog(this, "No PDF files found to process.", "No PDF Found", JOptionPane.WARNING_MESSAGE);
            return;
        }
        if (selectedExcelFile == null || !selectedExcelFile.exists()) {
            JOptionPane.showMessageDialog(this, "Please select the master Excel file.", "Missing Excel File", JOptionPane.WARNING_MESSAGE);
            return;
        }

        browsePdfButton.setEnabled(false);
        browseFolderButton.setEnabled(false);
        browseExcelButton.setEnabled(false);
        extractButton.setEnabled(false);
        activateLicenseButton.setEnabled(false);
        cancelButton.setEnabled(true);
        openExcelButton.setEnabled(false);
        progressBar.setIndeterminate(false);
        progressBar.setValue(0);
        progressBar.setString("Initializing...");
        statusLabel.setText("Processing " + filesToProcess.size() + " PDF(s) in background...");

        activeWorker = new ExtractionWorker(filesToProcess, selectedExcelFile);
        activeWorker.addPropertyChangeListener(new PropertyChangeListener() {
            @Override
            public void propertyChange(PropertyChangeEvent evt) {
                if ("progress".equals(evt.getPropertyName())) {
                    int progress = (Integer) evt.getNewValue();
                    progressBar.setValue(progress);
                    progressBar.setString(progress + "%");
                }
            }
        });
        activeWorker.execute();
    }

    // PDF extraction logic
    public static DailyReport parsePdfReport(File pdfFile) throws Exception {
        DailyReport rep = new DailyReport();
        
        // 1. Check date in filename first (e.g. DB01012026A.pdf, 01012026.pdf)
        String name = pdfFile.getName().toUpperCase();
        Matcher mDateFile = Pattern.compile("(?:DB)?(\\d{2})[-_.]?(\\d{2})[-_.]?(\\d{4})").matcher(name);
        if (mDateFile.find()) {
            int d = Integer.parseInt(mDateFile.group(1));
            int m = Integer.parseInt(mDateFile.group(2));
            int y = Integer.parseInt(mDateFile.group(3));
            if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
                rep.reportDate = LocalDate.of(y, m, d);
            }
        }
        
        try (PDDocument doc = PDDocument.load(pdfFile)) {
            PDFTextStripper stripper = new PDFTextStripper();
            int totalPages = doc.getNumberOfPages();
            
            // Page 1: Peak generation, voltage, frequency, date fallback
            stripper.setStartPage(1);
            stripper.setEndPage(1);
            stripper.setSortByPosition(true);
            String p1 = stripper.getText(doc);
            
            if (rep.reportDate == null) {
                Matcher mDateText = Pattern.compile("DAILY OPERATIONAL REPORT(?:\\s+OF\\s+[A-Z]+)?\\s+(\\d{1,2})[/.-](\\d{1,2})[/.-](\\d{4})").matcher(p1);
                if (mDateText.find()) {
                    int d = Integer.parseInt(mDateText.group(1));
                    int m = Integer.parseInt(mDateText.group(2));
                    int y = Integer.parseInt(mDateText.group(3));
                    rep.reportDate = LocalDate.of(y, m, d);
                }
            }
            
            Matcher mPeak = Pattern.compile("PEAK GENERATION\\s+([\\d,]+(?:\\.\\d+)?)").matcher(p1);
            if (mPeak.find()) {
                rep.peakGen = Double.parseDouble(mPeak.group(1).replace(",", ""));
            }
            
            Matcher mVoltH = Pattern.compile("HIGHEST VOLTAGE FOR THE DAY\\s+([\\d,]+(?:\\.\\d+)?)").matcher(p1);
            if (mVoltH.find()) {
                rep.highestVolt = Double.parseDouble(mVoltH.group(1).replace(",", ""));
            }
            Matcher mVoltL = Pattern.compile("LOWEST VOLTAGE FOR THE DAY\\s+([\\d,]+(?:\\.\\d+)?)").matcher(p1);
            if (mVoltL.find()) {
                rep.lowestVolt = Double.parseDouble(mVoltL.group(1).replace(",", ""));
            }
            
            Matcher mFreqH = Pattern.compile("HIGHEST FREQUENCY\\s+([\\d,]+(?:\\.\\d+)?)").matcher(p1);
            if (mFreqH.find()) {
                rep.highestFreq = Double.parseDouble(mFreqH.group(1).replace(",", ""));
            }
            Matcher mFreqL = Pattern.compile("LOWEST FREQUENCY\\s+([\\d,]+(?:\\.\\d+)?)").matcher(p1);
            if (mFreqL.find()) {
                rep.lowestFreq = Double.parseDouble(mFreqL.group(1).replace(",", ""));
            }
            
            // Page 2: Energy generation & sent out totals
            int genPage = Math.min(2, totalPages);
            stripper.setStartPage(genPage);
            stripper.setEndPage(genPage);
            stripper.setSortByPosition(true);
            String p2 = stripper.getText(doc);
            
            Matcher mTot = Pattern.compile("TOTAL\\s+([\\d,]+(?:\\.\\d+)?)\\s+([\\d,]+(?:\\.\\d+)?)\\s+([\\d,]+(?:\\.\\d+)?)\\s+([\\d,]+(?:\\.\\d+)?)").matcher(p2);
            if (mTot.find()) {
                rep.energyGenMwh = Double.parseDouble(mTot.group(1).replace(",", ""));
                rep.energyGenMw = Double.parseDouble(mTot.group(2).replace(",", ""));
                rep.energySentMwh = Double.parseDouble(mTot.group(3).replace(",", ""));
                rep.energySentMw = Double.parseDouble(mTot.group(4).replace(",", ""));
            }
            
            // Dynamic detection of Feeder (Table 17B) and Constraints (Section 4) pages
            int feederPage = (totalPages >= 4) ? 4 : totalPages;
            int constraintPage = (totalPages >= 5) ? 5 : totalPages;

            for (int p = 1; p <= totalPages; p++) {
                stripper.setStartPage(p);
                stripper.setEndPage(p);
                stripper.setSortByPosition(true);
                String pText = stripper.getText(doc);
                if (pText.toUpperCase().contains("PTCEXPRESS") || pText.contains("17B")) {
                    feederPage = p;
                }
                if (pText.contains("4.0") && pText.toUpperCase().contains("GAS")) {
                    constraintPage = p;
                }
            }

            // Bilateral Feeders
            stripper.setStartPage(feederPage);
            stripper.setEndPage(feederPage);
            stripper.setSortByPosition(true);
            String p4 = stripper.getText(doc);
            parseTable17B(p4, rep);
            
            // Section 4 Constraints
            stripper.setStartPage(constraintPage);
            stripper.setEndPage(constraintPage);
            stripper.setSortByPosition(false);
            String p5 = stripper.getText(doc);
            parseSection4(p5, rep);
        }
        
        return rep;
    }

    // Table 17B (Bilateral Feeders)
    private static void parseTable17B(String text, DailyReport rep) {
        for (String name : FEEDER_NAMES) {
            rep.feeders.put(name, new FeederData());
        }
        
        List<String> remarks = new ArrayList<>();
        
        for (String line : text.split("\r?\n")) {
            for (String name : FEEDER_NAMES) {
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

    // Section 4 generation constraints (Gas, Line, Disco, Water)
    private static void parseSection4(String text, DailyReport rep) {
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
        
        rep.gasMW = Math.round(rep.gasMW * 100.0) / 100.0;
        rep.lineMW = Math.round(rep.lineMW * 100.0) / 100.0;
        rep.discoMW = Math.round(rep.discoMW * 100.0) / 100.0;
        rep.waterMW = Math.round(rep.waterMW * 100.0) / 100.0;
    }

    // Capture CellStyles from the first real data row to reuse as a formatting template
    private static CellStyle[] captureStyles(XSSFSheet sheet, int maxCols) {
        CellStyle[] styles = new CellStyle[maxCols];
        for (int r = 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            Cell c0 = row.getCell(0);
            Cell c1 = row.getCell(1);
            if (c0 != null && c0.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(c0)
                && c1 != null && c1.getCellType() == CellType.NUMERIC) {
                for (int c = 0; c < maxCols; c++) {
                    Cell cell = row.getCell(c);
                    if (cell != null && cell.getCellStyle() != null) {
                        styles[c] = cell.getCellStyle();
                    }
                }
                break;
            }
        }
        return styles;
    }

    // Find row by matching date in column A, or create a new row at the bottom
    private static Row findOrCreateDateRow(XSSFSheet sheet, LocalDate targetDate, CellStyle templateDateStyle) {
        int dateCol = 0;
        
        for (int r = 1; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;
            Cell c = row.getCell(dateCol);
            if (c == null) continue;
            
            LocalDate cellDate = null;
            if (c.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(c)) {
                Date d = c.getDateCellValue();
                if (d != null) {
                    cellDate = d.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
                }
            } else if (c.getCellType() == CellType.STRING) {
                String val = c.getStringCellValue().trim();
                for (DateTimeFormatter dtf : DATE_PARSERS) {
                    try {
                        cellDate = LocalDate.parse(val, dtf);
                        break;
                    } catch (Exception ignored) {}
                }
            }
            
            if (cellDate != null && cellDate.equals(targetDate)) {
                return row;
            }
        }
        
        // Append new row if date was not found
        int nextRow = sheet.getLastRowNum() + 1;
        Row newRow = sheet.createRow(nextRow);
        Cell dateCell = newRow.createCell(0);
        dateCell.setCellValue(java.sql.Date.valueOf(targetDate));
        
        if (templateDateStyle != null) {
            dateCell.setCellStyle(templateDateStyle);
        } else {
            CellStyle dateStyle = sheet.getWorkbook().createCellStyle();
            CreationHelper createHelper = sheet.getWorkbook().getCreationHelper();
            dateStyle.setDataFormat(createHelper.createDataFormat().getFormat("yyyy-mm-dd"));
            dateCell.setCellStyle(dateStyle);
        }
        
        return newRow;
    }

    private static void setDoubleCell(Row row, int col, double val, CellStyle[] templateStyles) {
        Cell cell = row.getCell(col);
        if (cell != null && cell.getCellType() == CellType.FORMULA) {
            return;
        }
        if (cell == null) {
            cell = row.createCell(col);
        }
        cell.setCellValue(val);
        if (templateStyles != null && col < templateStyles.length && templateStyles[col] != null) {
            cell.setCellStyle(templateStyles[col]);
        }
    }

    private static void setIntCell(Row row, int col, int val, CellStyle[] templateStyles) {
        Cell cell = row.getCell(col);
        if (cell != null && cell.getCellType() == CellType.FORMULA) {
            return;
        }
        if (cell == null) {
            cell = row.createCell(col);
        }
        cell.setCellValue(val);
        if (templateStyles != null && col < templateStyles.length && templateStyles[col] != null) {
            cell.setCellStyle(templateStyles[col]);
        }
    }

    private static void setStringCell(Row row, int col, String val, CellStyle[] templateStyles) {
        Cell cell = row.getCell(col);
        if (cell != null && cell.getCellType() == CellType.FORMULA) {
            return;
        }
        if (cell == null) {
            cell = row.createCell(col);
        }
        cell.setCellValue(val != null ? val : "");
        if (templateStyles != null && col < templateStyles.length && templateStyles[col] != null) {
            cell.setCellStyle(templateStyles[col]);
        }
    }

    // Set required formulas for Generation Data (D: C/24, F: E/24, Q: SUM(I,K,M,O))
    private static void ensureGenerationFormulas(Row row, CellStyle[] templateStyles) {
        int rNum = row.getRowNum() + 1;

        setFormulaCell(row, 3,  "C" + rNum + "/24", templateStyles);
        setFormulaCell(row, 5,  "E" + rNum + "/24", templateStyles);
        setFormulaCell(row, 16, "SUM(I" + rNum + ",K" + rNum + ",M" + rNum + ",O" + rNum + ")", templateStyles);

        // Remove trailing R and S formula cells if they exist
        Cell cellR = row.getCell(17);
        if (cellR != null) {
            row.removeCell(cellR);
        }
        Cell cellS = row.getCell(18);
        if (cellS != null) {
            row.removeCell(cellS);
        }
    }

    private static void setFormulaCell(Row row, int col, String formula, CellStyle[] templateStyles) {
        Cell cell = row.getCell(col);
        if (cell == null) {
            cell = row.createCell(col);
        }
        cell.setCellFormula(formula);
        if (templateStyles != null && col < templateStyles.length && templateStyles[col] != null) {
            cell.setCellStyle(templateStyles[col]);
        }
    }

    private void updateLicenseStatus() {
        if (isActivated()) {
            licenseStatusLabel.setText("Licensed to: " + licensedTo);
            licenseStatusLabel.setForeground(new Color(0, 130, 0));
            activateLicenseButton.setVisible(false);
        } else {
            int daysRemaining = getDaysRemaining();
            activateLicenseButton.setVisible(true);
            if (daysRemaining > 0) {
                licenseStatusLabel.setText("Trial: " + daysRemaining + " day(s) remaining");
                licenseStatusLabel.setForeground(new Color(0, 90, 180));
            } else {
                licenseStatusLabel.setText("Trial expired — activation required");
                licenseStatusLabel.setForeground(Color.RED);
            }
        }
    }

    private void showActivationDialog() {
        JTextField nameField = new JTextField();
        JTextField keyField = new JTextField();
        Object[] message = {"Organization Name:", nameField, "License Key:", keyField};
        int option = JOptionPane.showConfirmDialog(this, message, "Activate License", JOptionPane.OK_CANCEL_OPTION);
        if (option != JOptionPane.OK_OPTION) return;

        String name = nameField.getText().trim();
        String key = keyField.getText().trim();
        if (name.isEmpty() || !verifyKey(name, key)) {
            JOptionPane.showMessageDialog(this, "Invalid license name or key.", "Activation Failed", JOptionPane.ERROR_MESSAGE);
            return;
        }
        try {
            activate(name, key);
            updateExtractButtonState();
            JOptionPane.showMessageDialog(this, "License activated for " + name + ".");
        } catch (IOException e) {
            JOptionPane.showMessageDialog(this, "Could not save license: " + e.getMessage(), "Activation Error", JOptionPane.ERROR_MESSAGE);
        }
    }

    // Background worker for processing PDFs and updating Excel
    private class ExtractionWorker extends SwingWorker<Void, String> {

        private final List<File> pdfFiles;
        private final File excelFile;
        private int processedCount = 0;

        public ExtractionWorker(List<File> pdfFiles, File excelFile) {
            this.pdfFiles = pdfFiles;
            this.excelFile = excelFile;
        }

        @Override
        protected Void doInBackground() throws Exception {
            XSSFWorkbook workbook = null;
            FileInputStream fis = null;
            FileOutputStream fos = null;

            try {
                publish("Opening master Excel workbook...");
                publish("  Path: " + excelFile.getAbsolutePath());

                fis = new FileInputStream(excelFile);
                workbook = new XSSFWorkbook(fis);
                fis.close();
                fis = null;

                XSSFSheet genSheet = getOrCreateSheetCaseInsensitive(workbook, SHEET_GENERATION);
                XSSFSheet transSheet = getOrCreateSheetCaseInsensitive(workbook, SHEET_TRANSMISSION);
                XSSFSheet feederSheet = getOrCreateSheetCaseInsensitive(workbook, SHEET_FEEDERS);

                publish("Target sheets verified:");
                publish("  - " + genSheet.getSheetName());
                publish("  - " + transSheet.getSheetName());
                publish("  - " + feederSheet.getSheetName());
                publish("");

                CellStyle[] genStyles    = captureStyles(genSheet, 20);
                CellStyle[] transStyles  = captureStyles(transSheet, 10);
                CellStyle[] feederStyles = captureStyles(feederSheet, 20);
                publish("Template cell styles captured for formatting preservation.");

                int totalPdfs = pdfFiles.size();
                TreeSet<LocalDate> processedDates = new TreeSet<>();

                for (int i = 0; i < totalPdfs; i++) {
                    if (isCancelled()) {
                        publish("Extraction cancelled by user.");
                        break;
                    }

                    File pdf = pdfFiles.get(i);
                    publish(String.format("[%d/%d] Processing %s ...", (i + 1), totalPdfs, pdf.getName()));

                    DailyReport r = parsePdfReport(pdf);
                    if (r.reportDate == null) {
                        publish("  [WARN] Could not determine date for " + pdf.getName() + ". Skipping.");
                        continue;
                    }

                    processedDates.add(r.reportDate);

                    // Generation Data
                    Row gRow = findOrCreateDateRow(genSheet, r.reportDate, genStyles[0]);
                    setDoubleCell(gRow, 1, r.peakGen, genStyles);
                    setDoubleCell(gRow, 2, r.energyGenMwh, genStyles);
                    setDoubleCell(gRow, 4, r.energySentMwh, genStyles);
                    setDoubleCell(gRow, 6, r.totalCollapse, genStyles);
                    setDoubleCell(gRow, 7, r.partialCollapse, genStyles);
                    setDoubleCell(gRow, 8, r.gasMW, genStyles);
                    setIntCell(gRow, 9, r.gasStations, genStyles);
                    setDoubleCell(gRow, 10, r.lineMW, genStyles);
                    setIntCell(gRow, 11, r.lineStations, genStyles);
                    setDoubleCell(gRow, 12, r.discoMW, genStyles);
                    setIntCell(gRow, 13, r.discoStations, genStyles);
                    setDoubleCell(gRow, 14, r.waterMW, genStyles);
                    setIntCell(gRow, 15, r.waterStations, genStyles);

                    ensureGenerationFormulas(gRow, genStyles);

                    // Transmission Data
                    Row tRow = findOrCreateDateRow(transSheet, r.reportDate, transStyles[0]);
                    setDoubleCell(tRow, 1, r.highestFreq, transStyles);
                    setDoubleCell(tRow, 2, r.lowestFreq, transStyles);
                    setDoubleCell(tRow, 3, r.highestVolt, transStyles);
                    setDoubleCell(tRow, 4, r.lowestVolt, transStyles);

                    // Bilateral Feeders
                    Row fRow = findOrCreateDateRow(feederSheet, r.reportDate, feederStyles[0]);
                    int col = 1;
                    for (String fname : FEEDER_NAMES) {
                        FeederData fd = r.feeders.get(fname);
                        if (fd != null) {
                            setDoubleCell(fRow, col, fd.allocatedMW, feederStyles);
                            setDoubleCell(fRow, col + 1, fd.hours, feederStyles);
                        } else {
                            setDoubleCell(fRow, col, 0.0, feederStyles);
                            setDoubleCell(fRow, col + 1, 0.0, feederStyles);
                        }
                        col += 2;
                    }
                    setStringCell(fRow, 17, r.bilateralRemarks, feederStyles);

                    processedCount++;
                    publish(String.format("  -> Date: %s | Peak: %.2f MW | Gen: %.2f MWh | Sent: %.2f MWh | Freq: %.2f/%.2f | Gas: %.1f MW",
                        r.reportDate, r.peakGen, r.energyGenMwh, r.energySentMwh, r.highestFreq, r.lowestFreq, r.gasMW));

                    int pct = (int) (((double) (i + 1) / totalPdfs) * 100);
                    setProgress(pct);
                }

                if (isCancelled()) {
                    publish("");
                    publish("[INFO] Operation cancelled. Master Excel file was not overwritten.");
                    return null;
                }

                // Check for missing dates in the batch sequence
                if (processedDates.size() > 1) {
                    LocalDate minDate = processedDates.first();
                    LocalDate maxDate = processedDates.last();
                    List<LocalDate> missingDates = new ArrayList<>();

                    LocalDate curr = minDate.plusDays(1);
                    while (curr.isBefore(maxDate)) {
                        if (!processedDates.contains(curr)) {
                            missingDates.add(curr);
                        }
                        curr = curr.plusDays(1);
                    }

                    publish("");
                    publish("=== CALENDAR SEQUENCE AUDIT ===");
                    publish(String.format("  Date Range: %s to %s (%d daily records processed)", minDate, maxDate, processedDates.size()));
                    if (missingDates.isEmpty()) {
                        publish("  [AUDIT: OK] Complete sequence: No missing days detected in batch range.");
                    } else {
                        publish(String.format("  [AUDIT: ALERT] Found %d missing date(s) in sequence:", missingDates.size()));
                        for (LocalDate md : missingDates) {
                            publish("    * " + md + " (" + md.getDayOfWeek() + ")");
                        }
                    }
                }

                workbook.setForceFormulaRecalculation(true);

                // Create a timestamped backup before writing
                try {
                    File backupDir = new File(excelFile.getParentFile(), "backups");
                    if (!backupDir.exists()) {
                        backupDir.mkdirs();
                    }
                    String timeStamp = DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss").format(LocalDateTime.now());
                    String baseName = excelFile.getName();
                    int dotIdx = baseName.lastIndexOf('.');
                    String nameWithoutExt = (dotIdx > 0) ? baseName.substring(0, dotIdx) : baseName;
                    String ext = (dotIdx > 0) ? baseName.substring(dotIdx) : ".xlsx";
                    File backupFile = new File(backupDir, nameWithoutExt + "_backup_" + timeStamp + ext);

                    Files.copy(excelFile.toPath(), backupFile.toPath(), StandardCopyOption.REPLACE_EXISTING);
                    publish("");
                    publish("[BACKUP] Created safety backup copy before modification:");
                    publish("  -> " + backupFile.getAbsolutePath());
                } catch (Exception bex) {
                    publish("  [WARN] Could not create safety backup copy: " + bex.getMessage());
                }

                publish("");
                publish("Writing updates to disk: " + excelFile.getName() + " ...");
                fos = new FileOutputStream(excelFile);
                workbook.write(fos);
                fos.flush();
                fos.close();
                fos = null;

                publish("SUCCESS: All reports saved to master Excel file!");

            } catch (FileNotFoundException e) {
                publish("");
                publish("[ERROR] File is locked: " + e.getMessage());
                publish("Please CLOSE Microsoft Excel if the file is open, then try again.");
                throw new IOException("The master Excel file is open in another program. Please close it and retry.", e);
            } finally {
                if (workbook != null) {
                    try { workbook.close(); } catch (IOException ignored) {}
                }
                if (fis != null) {
                    try { fis.close(); } catch (IOException ignored) {}
                }
                if (fos != null) {
                    try { fos.close(); } catch (IOException ignored) {}
                }
            }
            return null;
        }

        @Override
        protected void process(List<String> chunks) {
            for (String msg : chunks) {
                appendLog(msg);
            }
        }

        @Override
        protected void done() {
            browsePdfButton.setEnabled(true);
            browseFolderButton.setEnabled(true);
            browseExcelButton.setEnabled(true);
            cancelButton.setEnabled(false);
            activateLicenseButton.setEnabled(true);
            openExcelButton.setEnabled(true);
            updateExtractButtonState();

            if (isCancelled()) {
                progressBar.setValue(0);
                progressBar.setString("Cancelled");
                statusLabel.setText("Extraction was cancelled by user.");
                appendLog("[INFO] Extraction cancelled. No modifications were written to Excel.");
                return;
            }

            progressBar.setValue(100);
            progressBar.setString("100% - Complete");

            try {
                get();

                statusLabel.setText("Extraction completed. Updated " + processedCount + " daily records.");
                appendLog("==========================================");
                appendLog("COMPLETED SUCCESSFULLY!");
                appendLog("  • Daily Reports Extracted: " + processedCount);
                appendLog("  • Master Excel:            " + excelFile.getAbsolutePath());
                appendLog("==========================================");

                int userChoice = JOptionPane.showOptionDialog(
                    PDFGridExtractor.this,
                    "Data extraction completed successfully!\n\n" +
                    " • Extracted & updated " + processedCount + " daily reports.\n" +
                    " • Master Excel updated: " + excelFile.getName() + "\n\n" +
                    "Would you like to open the Excel file now?",
                    "Extraction Successful",
                    JOptionPane.YES_NO_OPTION,
                    JOptionPane.INFORMATION_MESSAGE,
                    null,
                    new Object[]{"Open Master Excel", "Close"},
                    "Open Master Excel"
                );

                if (userChoice == JOptionPane.YES_OPTION) {
                    handleOpenExcel();
                }

            } catch (InterruptedException e) {
                statusLabel.setText("Extraction was interrupted.");
                appendLog("[ERROR] Extraction interrupted: " + e.getMessage());
                Thread.currentThread().interrupt();
            } catch (ExecutionException e) {
                Throwable cause = e.getCause();
                statusLabel.setText("Extraction failed.");
                appendLog("");
                appendLog("[ERROR] " + cause.getMessage());
                cause.printStackTrace();

                JOptionPane.showMessageDialog(
                    PDFGridExtractor.this,
                    "Extraction failed:\n" + cause.getMessage(),
                    "Extraction Error",
                    JOptionPane.ERROR_MESSAGE
                );
            }
        }
    }

    // Background worker for scanning historical Excel date gaps
    private class ExcelGapScannerWorker extends SwingWorker<Void, String> {
        private final File targetExcelFile;
        private final List<String> errorMessages = new ArrayList<>();

        public ExcelGapScannerWorker(File excelFile) {
            this.targetExcelFile = excelFile;
        }

        @Override
        protected Void doInBackground() throws Exception {
            publish("Starting Excel database scan...");
            publish("  Path: " + targetExcelFile.getAbsolutePath());

            TreeSet<LocalDate> dbDates = new TreeSet<>();
            try (FileInputStream fis = new FileInputStream(targetExcelFile);
                 XSSFWorkbook wb = new XSSFWorkbook(fis)) {
                
                XSSFSheet genSheet = getOrCreateSheetCaseInsensitive(wb, SHEET_GENERATION);
                
                for (int r = 1; r <= genSheet.getLastRowNum(); r++) {
                    Row row = genSheet.getRow(r);
                    if (row == null) continue;
                    Cell cDate = row.getCell(0);     // Col A: Date
                    Cell cData = row.getCell(1);     // Col B: Peak Generation
                    
                    // A record only counts as "logged" if the date exists AND actual data is present
                    if (cDate == null || cDate.getCellType() == CellType.BLANK) continue;
                    if (cData == null || cData.getCellType() == CellType.BLANK) continue;
                    
                    // Ignore empty string placeholders 
                    if (cData.getCellType() == CellType.STRING && cData.getStringCellValue().trim().isEmpty()) continue;
                    // Ignore zeros if that implies 'empty' for this specific log, though usually blank is used
                    // We'll trust that non-blank implies real data.
                    
                    LocalDate cellDate = null;
                    if (cDate.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(cDate)) {
                        Date d = cDate.getDateCellValue();
                        if (d != null) {
                            cellDate = d.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
                        }
                    } else if (cDate.getCellType() == CellType.STRING) {
                        String val = cDate.getStringCellValue().trim();
                        for (DateTimeFormatter dtf : DATE_PARSERS) {
                            try {
                                cellDate = LocalDate.parse(val, dtf);
                                break;
                            } catch (Exception ignored) {}
                        }
                    }
                    if (cellDate != null) {
                        dbDates.add(cellDate);
                    }
                }
            } catch (Exception e) {
                errorMessages.add("Error reading workbook: " + e.getMessage());
                return null;
            }

            publish("Found " + dbDates.size() + " valid date records in 'Generation Data'.");

            if (dbDates.size() < 2) {
                publish("Not enough data to scan for sequential gaps.");
                return null;
            }

            LocalDate minDate = dbDates.first();
            LocalDate maxDate = dbDates.last();
            List<LocalDate> missing = new ArrayList<>();

            LocalDate curr = minDate.plusDays(1);
            while (curr.isBefore(maxDate)) {
                if (!dbDates.contains(curr)) {
                    missing.add(curr);
                }
                curr = curr.plusDays(1);
            }

            publish("");
            publish("=== DATABASE GAP AUDIT ===");
            publish(String.format("  Sequence Range: %s to %s", minDate, maxDate));
            if (missing.isEmpty()) {
                publish("  [STATUS] Clean Database. No missing records detected!");
            } else {
                publish(String.format("  [WARNING] Found %d total missing day(s) missing from the master sheet:", missing.size()));
                
                List<String> groups = new ArrayList<>();
                LocalDate blockStart = missing.get(0);
                LocalDate prev = missing.get(0);
                
                for (int i = 1; i <= missing.size(); i++) {
                    if (i < missing.size() && missing.get(i).equals(prev.plusDays(1))) {
                        prev = missing.get(i);
                    } else {
                        if (blockStart.equals(prev)) {
                            groups.add("    * " + blockStart + " (" + blockStart.getDayOfWeek() + ")");
                        } else {
                            long days = java.time.temporal.ChronoUnit.DAYS.between(blockStart, prev) + 1;
                            groups.add("    * " + blockStart + " to " + prev + " (" + days + " consecutive missing days)");
                        }
                        if (i < missing.size()) {
                            blockStart = missing.get(i);
                            prev = missing.get(i);
                        }
                    }
                }
                
                for (String g : groups) {
                    publish(g);
                }
                
                try {
                    String baseName = targetExcelFile.getName();
                    int dotIdx = baseName.lastIndexOf('.');
                    String nameWithoutExt = (dotIdx > 0) ? baseName.substring(0, dotIdx) : baseName;
                    File txtFile = new File(targetExcelFile.getParentFile(), nameWithoutExt + "_Missing_Dates.txt");
                    
                    try (PrintWriter pw = new PrintWriter(new FileWriter(txtFile))) {
                        pw.println("NEMSA MASTER EXCEL GAP AUDIT");
                        pw.println("Target Database: " + targetExcelFile.getAbsolutePath());
                        pw.println("Date Scan Range: " + minDate + " to " + maxDate);
                        pw.println("Total Missing Days: " + missing.size());
                        pw.println("=========================================\n");
                        for (String g : groups) {
                            pw.println(g.replace("    * ", ""));
                        }
                    }
                    publish("");
                    publish("  -> Missing dates log saved to: " + txtFile.getName());
                    
                } catch (IOException e) {
                    publish("  [WARN] Could not write missing dates TXT file: " + e.getMessage());
                }
            }

            return null;
        }

        @Override
        protected void process(List<String> chunks) {
            for (String msg : chunks) {
                appendLog(msg);
            }
        }

        @Override
        protected void done() {
            browsePdfButton.setEnabled(true);
            browseFolderButton.setEnabled(true);
            browseExcelButton.setEnabled(true);
            activateLicenseButton.setEnabled(true);
            updateExtractButtonState();
            progressBar.setIndeterminate(false);
            
            try {
                get();
                if (!errorMessages.isEmpty()) {
                    progressBar.setString("Scan Failed");
                    statusLabel.setText("Scan failed.");
                    JOptionPane.showMessageDialog(PDFGridExtractor.this, String.join("\n", errorMessages), "Scan Error", JOptionPane.ERROR_MESSAGE);
                } else {
                    progressBar.setValue(100);
                    progressBar.setString("Scan Complete");
                    statusLabel.setText("Database scan complete.");
                }
            } catch (Exception e) {
                statusLabel.setText("Scan encountered an error.");
                appendLog("[ERROR] " + e.getMessage());
            }
        }
    }

    // Helpers
    private static XSSFSheet getOrCreateSheetCaseInsensitive(XSSFWorkbook workbook, String targetName) {
        String cleanTarget = targetName.replaceAll("[\\s_-]+", "").toLowerCase();
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            String sheetName = workbook.getSheetName(i).trim();
            String cleanSheet = sheetName.replaceAll("[\\s_-]+", "").toLowerCase();
            if (sheetName.equalsIgnoreCase(targetName.trim()) || cleanSheet.equals(cleanTarget)) {
                return workbook.getSheetAt(i);
            }
        }
        return workbook.createSheet(targetName);
    }

    private void appendLog(String message) {
        logArea.append(message + "\n");
        logArea.setCaretPosition(logArea.getDocument().getLength());
    }

    private String formatFileSize(long bytes) {
        if (bytes < 1024) {
            return bytes + " B";
        } else if (bytes < 1024 * 1024) {
            return String.format("%.1f KB", bytes / 1024.0);
        } else {
            return String.format("%.1f MB", bytes / (1024.0 * 1024.0));
        }
    }

    public static void main(String[] args) {
        if (args.length == 2 && args[0].equals("--keygen")) {
            try {
                Mac sha256_HMAC = Mac.getInstance("HmacSHA256");
                SecretKeySpec secret_key = new SecretKeySpec(SECRET_SALT.getBytes(), "HmacSHA256");
                sha256_HMAC.init(secret_key);
                String hash = Base64.getEncoder().encodeToString(sha256_HMAC.doFinal(args[1].getBytes()));
                System.out.println("Key for " + args[1] + ": " + hash);
            } catch (Exception e) {
                e.printStackTrace();
            }
            return;
        }

        try {
            UIManager.setLookAndFeel(UIManager.getSystemLookAndFeelClassName());
        } catch (Exception ignored) {}

        SwingUtilities.invokeLater(new Runnable() {
            @Override
            public void run() {
                PDFGridExtractor app = new PDFGridExtractor();
                app.setVisible(true);
            }
        });
    }
}
