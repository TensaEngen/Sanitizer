@echo off
title NEMSA PDF to Excel Extractor
cd /d "%~dp0"

:: Prefer the installed Java 25 JDK, then JAVA_HOME, then PATH.
set "JAVA_BIN=C:\Users\HomePC\AppData\Local\jdks\jdk-25.0.2\bin\javaw.exe"
if not exist "%JAVA_BIN%" if defined JAVA_HOME set "JAVA_BIN=%JAVA_HOME%\bin\javaw.exe"
if not exist "%JAVA_BIN%" set "JAVA_BIN=javaw.exe"

:: Launch the application with GUI and classpath
start "" "%JAVA_BIN%" -cp "lib/*;." PDFGridExtractor
