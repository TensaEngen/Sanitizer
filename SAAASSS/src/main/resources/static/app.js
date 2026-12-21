const workbookInput = document.querySelector("#workbook-input");
const pdfInput = document.querySelector("#pdf-input");
const processForm = document.querySelector("#process-form");
const processButton = document.querySelector("#process-button");
const scanButton = document.querySelector("#scan-button");
const logBox = document.querySelector("#activity-log");
const processState = document.querySelector("#process-state");

function log(message, kind = "INFO") {
  const row = document.createElement("p");
  row.className = "log-entry";
  const time = document.createElement("time");
  time.textContent = `${new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" })} ${kind}`;
  const text = document.createElement("span");
  text.textContent = message;
  row.append(time, text);
  logBox.append(row);
  logBox.scrollTop = logBox.scrollHeight;
}

function setFiles(input, files) {
  const transfer = new DataTransfer();
  [...files].forEach((file) => transfer.items.add(file));
  input.files = transfer.files;
  input.dispatchEvent(new Event("change", { bubbles: true }));
}

function attachDropzone(zoneId, input) {
  const zone = document.querySelector(zoneId);
  zone.addEventListener("dragover", (event) => {
    event.preventDefault();
    zone.classList.add("is-over");
  });
  zone.addEventListener("dragleave", () => zone.classList.remove("is-over"));
  zone.addEventListener("drop", (event) => {
    event.preventDefault();
    zone.classList.remove("is-over");
    const files = [...(event.dataTransfer?.files ?? [])];
    if (files.length) setFiles(input, input.multiple ? files : files.slice(0, 1));
  });
}

attachDropzone("#workbook-zone", workbookInput);
attachDropzone("#pdf-zone", pdfInput);

workbookInput.addEventListener("change", () => {
  const file = workbookInput.files[0];
  document.querySelector("#workbook-name").textContent = file?.name ?? "Drop .xlsx file here";
  document.querySelector("#workbook-meta").textContent = file ? formatSize(file.size) : "Generation Data · Transmission Data · Bilateral Feeders";
  scanButton.disabled = !file;
});

pdfInput.addEventListener("change", () => {
  const files = [...pdfInput.files];
  document.querySelector("#pdf-name").textContent = files.length
    ? `${files.length} report${files.length === 1 ? "" : "s"} selected`
    : "Drop PDF reports here";
  document.querySelector("#pdf-meta").textContent = files.length
    ? files.map((file) => file.name).join(" · ")
    : "Single report or a batch of daily reports";
});

function formatSize(bytes) {
  if (bytes < 1024 * 1024) return `${Math.ceil(bytes / 1024)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function setBusy(busy) {
  processButton.disabled = busy;
  scanButton.disabled = busy || !workbookInput.files.length;
  processButton.querySelector("span:first-child").textContent = busy ? "Processing…" : "Process reports";
}

function showErrors(target, messages) {
  target.hidden = messages.length === 0;
  target.replaceChildren();
  messages.forEach((message) => {
    const line = document.createElement("div");
    line.textContent = message;
    target.append(line);
  });
}

processForm.addEventListener("submit", async (event) => {
  event.preventDefault();
  if (!workbookInput.files[0] || !pdfInput.files.length) return;
  const body = new FormData();
  body.append("workbook", workbookInput.files[0]);
  [...pdfInput.files].forEach((file) => body.append("pdfs", file));
  processState.hidden = false;
  document.querySelector("#process-message").textContent = "Uploading and processing reports…";
  document.querySelector("#process-count").textContent = "This may take a minute";
  document.querySelector("#progress-fill").style.width = "35%";
  showErrors(document.querySelector("#process-errors"), []);
  setBusy(true);
  log(`Submitted ${pdfInput.files.length} PDF report(s) and ${workbookInput.files[0].name}.`, "RUN");
  try {
    const response = await fetch("/api/process", { method: "POST", body });
    if (!response.ok) {
      const error = await response.json().catch(() => ({ error: "Request failed." }));
      throw new Error(error.error ?? "Request failed.");
    }
    document.querySelector("#progress-fill").style.width = "100%";
    const blob = await response.blob();
    const filename = response.headers.get("Content-Disposition")?.match(/filename="?([^";]+)"?/i)?.[1] ?? "updated-workbook.xlsx";
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = filename;
    anchor.click();
    URL.revokeObjectURL(url);
    const count = response.headers.get("X-Updated-Reports") ?? "0";
    const warnings = (response.headers.get("X-Processing-Warnings") ?? "").split(" | ").filter(Boolean);
    document.querySelector("#process-message").textContent = "Workbook ready for download.";
    document.querySelector("#process-count").textContent = `${count} report(s) updated`;
    showErrors(document.querySelector("#process-errors"), warnings);
    log(`Updated workbook downloaded. ${count} report(s) processed; ${warnings.length} warning(s).`, "DONE");
  } catch (error) {
    document.querySelector("#process-message").textContent = "Processing could not be completed.";
    document.querySelector("#process-count").textContent = "Review the message below";
    document.querySelector("#progress-fill").style.width = "0%";
    showErrors(document.querySelector("#process-errors"), [error.message]);
    log(error.message, "ERROR");
  } finally {
    setBusy(false);
  }
});

scanButton.addEventListener("click", async () => {
  if (!workbookInput.files[0]) return;
  const body = new FormData();
  body.append("workbook", workbookInput.files[0]);
  const startDate = document.querySelector("#start-date").value;
  const endDate = document.querySelector("#end-date").value;
  if (startDate) body.append("startDate", startDate);
  if (endDate) body.append("endDate", endDate);
  scanButton.disabled = true;
  log("Scanning Generation Data date coverage…", "SCAN");
  try {
    const response = await fetch("/api/scan-gaps", { method: "POST", body });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error ?? "Date scan failed.");
    renderGapResult(result);
    log(`Date audit finished with ${result.missingDates.length} missing day(s).`, "DONE");
  } catch (error) {
    const panel = document.querySelector("#audit-result");
    panel.hidden = false;
    panel.replaceChildren();
    const message = document.createElement("p");
    message.textContent = error.message;
    panel.append(message);
    log(error.message, "ERROR");
  } finally {
    scanButton.disabled = !workbookInput.files.length;
  }
});

function renderGapResult(result) {
  const panel = document.querySelector("#audit-result");
  panel.hidden = false;
  panel.replaceChildren();
  const heading = document.createElement("h3");
  const missing = result.missingDates ?? [];
  heading.textContent = missing.length ? `${missing.length} missing date(s) found` : "No missing dates in this range";
  const range = document.createElement("p");
  range.textContent = result.startDate
    ? `Checked ${result.startDate} to ${result.endDate} · ${result.loggedDates} logged date(s) in workbook`
    : "No dated records with data were found in Generation Data.";
  panel.append(heading, range);
  if (missing.length) {
    const list = document.createElement("div");
    list.className = "missing-list";
    missing.forEach((date) => {
      const chip = document.createElement("span");
      chip.className = "missing-date";
      chip.textContent = date;
      list.append(chip);
    });
    panel.append(list);
  }
}

document.querySelector("#clear-log").addEventListener("click", () => {
  logBox.replaceChildren();
  log("Activity log cleared.");
});

fetch("/api/health").then((response) => {
  if (!response.ok) throw new Error("API is unavailable");
  log("Service connection ready.");
}).catch(() => log("Service connection could not be verified.", "WARN"));