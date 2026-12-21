Write-Host "Building PDFGridExtractor Standalone JAR..." -ForegroundColor Cyan

# 1. Clean previous builds
if (Test-Path "build") { Remove-Item -Recurse -Force "build" }
New-Item -ItemType Directory -Path "build" | Out-Null

# 2. Compile latest Java code
Write-Host "Compiling source code..."
$jdk25 = "C:\Users\HomePC\AppData\Local\jdks\jdk-25.0.2"
$javaToolHome = if (Test-Path "$jdk25\bin\javac.exe") { $jdk25 } elseif ($env:JAVA_HOME) { $env:JAVA_HOME } else { $null }
if (-not $javaToolHome) { throw "Java 25 JDK not found. Set JAVA_HOME to a JDK 25 installation." }
& "$javaToolHome\bin\javac.exe" -d build -cp "lib/*;." PDFGridExtractor.java
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

# 3. Extract all external libraries (PDFBox, POI, etc.) into the build folder
Write-Host "Merging external libraries (this takes a few seconds)..."
Set-Location build
Get-ChildItem -Path "..\lib" -Filter "*.jar" | ForEach-Object {
    & "$javaToolHome\bin\jar.exe" xf $_.FullName
}

# 4. Remove signing signatures (Prevents security errors when repackaging external JARs)
if (Test-Path "META-INF") { Remove-Item -Path "META-INF\*.SF", "META-INF\*.DSA", "META-INF\*.RSA" -Force -ErrorAction SilentlyContinue }

# 5. Create the Master Standalone Executable JAR
Write-Host "Packaging PDFGridExtractor.jar..."
& "$javaToolHome\bin\jar.exe" cfe ..\PDFGridExtractor.jar PDFGridExtractor .

# 6. Clean up temp files
Set-Location ..
Remove-Item -Recurse -Force "build"

Write-Host "Done! Successfully created PDFGridExtractor.jar" -ForegroundColor Green
Write-Host "You can now safely move PDFGridExtractor.jar anywhere and double-click it to run."