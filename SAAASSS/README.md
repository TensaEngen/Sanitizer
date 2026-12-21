# Grid Extractor SaaS (MVP)

A Spring Boot web application for uploading a master `.xlsx` workbook and daily NEMSA PDF reports. It can update the workbook, return it as a download, and audit date coverage in the Generation Data sheet.

## Run locally

From this folder, use the Maven wrapper:

```powershell
./mvnw.cmd test
./mvnw.cmd spring-boot:run
```

Open `http://localhost:8080`. Java 21 or later is required. The wrapper downloads the Maven distribution and dependencies the first time it runs.

## Current scope

- Upload one `.xlsx` master workbook and one or more `.pdf` daily reports.
- Match reports to dates and update the Generation Data, Transmission Data, and Bilateral Feeders sheets.
- Preserve workbook styles and set the expected Generation Data formulas.
- Download the updated workbook after processing.
- Scan logged Generation Data dates for missing days, with optional start and end dates.
- No accounts, billing, or persistent application database are included yet.

The API is available at `POST /api/process`, `POST /api/scan-gaps`, and `GET /api/health`.

## Important before deployment

This is a local development MVP, not a production service. It has no authentication, authorization, rate limiting, or tenant isolation. Do not expose it to the public internet or upload sensitive organizational workbooks until those controls, HTTPS, hosting access controls, privacy/retention policies, and operational monitoring are in place. Spring may use temporary files while handling multipart uploads; configure and secure the host's temporary storage accordingly.

Uploads are limited to 250 MB per request. Processing is performed for the active request and the returned workbook is sent to the browser; the application does not write a permanent copy of uploaded files.