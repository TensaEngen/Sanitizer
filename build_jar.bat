@echo off
title Building PDFGridExtractor JAR...
color 0B

echo 1/5 Cleaning up old build folders...
if exist build rmdir /s /q build
mkdir build

echo.
echo 2/5 Compiling source code...
set "JDK25=C:\Users\HomePC\AppData\Local\jdks\jdk-25.0.2"
if exist "%JDK25%\bin\javac.exe" (
    set "JAVA_TOOL_HOME=%JDK25%"
) else if defined JAVA_HOME (
    set "JAVA_TOOL_HOME=%JAVA_HOME%"
) else (
    echo [ERROR] Java 25 JDK not found. Set JAVA_HOME to a JDK 25 installation.
    exit /b 1
)
"%JAVA_TOOL_HOME%\bin\javac.exe" -d build -cp "lib/*;." PDFGridExtractor.java
if %ERRORLEVEL% neq 0 (
    echo [ERROR] Compilation failed.
    pause
    exit /b
)

echo.
echo 3/5 Merging external ZIP/JAR libraries...
cd build
for %%f in (..\lib\*.jar) do (
    "%JAVA_TOOL_HOME%\bin\jar.exe" xf "%%f"
)

echo.
echo 4/5 Removing digital signatures and module-info (fixes unnamed package error)...
if exist META-INF (
    del /q META-INF\*.SF 2>nul
    del /q META-INF\*.DSA 2>nul
    del /q META-INF\*.RSA 2>nul
)
:: Delete module-info files from the root and META-INF so Java doesn't get confused
del /s /q module-info.class >nul 2>&1

echo.
echo 5/5 Packaging final PDFGridExtractor.jar...
"%JAVA_TOOL_HOME%\bin\jar.exe" cfe ..\PDFGridExtractor.jar PDFGridExtractor .

cd ..
rmdir /s /q build

echo.
echo ========================================================
echo SUCCESS! PDFGridExtractor.jar is ready in your folder.
echo ========================================================
pause