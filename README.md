# PDFGridExtractor

A Java desktop application for extracting operational electricity-grid data from NEMSA-style daily PDF reports and updating an existing Excel master workbook.

## Overview

PDFGridExtractor provides a graphical workflow for:

- Selecting one PDF or a folder of PDFs
- Selecting a master `.xlsx` workbook
- Extracting report dates and operational metrics
- Updating matching date rows in-place
- Preserving workbook styles and formulas
- Creating timestamped workbook backups
- Auditing missing logged dates
- Dragging PDF folders/files or workbooks into the application

The implemented desktop application uses Java Swing, Apache PDFBox, and Apache POI.

## Main features

### PDF extraction
- Reads PDF text with Apache PDFBox
- Derives report dates from filenames or report text
- Extracts generation, transmission, feeder, and constraint values using report-specific patterns
- Scans pages for feeder and constraint sections instead of relying completely on fixed page numbers

### Excel updates
- Targets:
  - `Generation Data`
  - `Transmission Data`
  - `Bilateral Feeders`
- Searches Column A for matching dates
- Updates existing date rows or creates a new row
- Applies styles captured from existing workbook data
- Protects formula cells while setting required formula outputs
- Requests formula recalculation on workbook open
- Creates a timestamped backup before saving changes

### Batch processing
- Processes one PDF or a sorted folder of PDFs in the background
- Reports progress and processing logs
- Supports cooperative cancellation
- Reports missing dates in a selected batch sequence

### Missing-date scan
- Scans `Generation Data`
- Treats a date as logged only when both a date and Peak Generation value exist
- Finds missing calendar dates between the earliest and latest recorded dates
- Prints the audit to the application log
- Writes a companion `_Missing_Dates.txt` report when gaps are found

## Screenshots

Screenshots are not included in the repository yet. Suggested images:

- Main application window
- Successful extraction log
- Updated workbook row
- Missing-date audit output
- SaaS MVP interface, if included and publicly documented

## Technology

- Java
- Java Swing
- Apache PDFBox
- Apache POI / POI-OOXML
- `SwingWorker`
- Regular expressions
- `LocalDate` and date formatters

## Repository structure

```text
PDFGridExtractor.java       Main desktop application
lib/                        Desktop runtime dependencies
run.bat                     Windows launcher
build_jar.bat               JAR build script
build_standalone.ps1        PowerShell standalone-JAR build script
SAAASSS/                    Separate Spring Boot MVP
licensing-functions/        Separate Azure Functions licensing/payment prototype

