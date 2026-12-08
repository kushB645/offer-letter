import archiver from "archiver";
import ExcelJS from "exceljs";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { createWriteStream } from "node:fs";
import { promisify } from "node:util";
import { execFile } from "node:child_process";
import { fileURLToPath, pathToFileURL } from "node:url";
import { prepareOfferTemplate, renderOfferDocx } from "./documents.js";

const execFileAsync = promisify(execFile);
const serverDir = path.dirname(fileURLToPath(import.meta.url));
const fieldLabels = {
  job_role: "Job role",
  joining_date: "Joining date",
  package_range: "Package range",
  probation_months: "Probation period",
  probation_salary_range: "Probation salary or stipend",
  work_location: "Work location",
  employment_type: "Employment type"
};

function indiaDate() {
  return new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Kolkata" }).format(new Date());
}

function numberText(value) {
  const number = Number(value);
  return Number.isFinite(number)
    ? new Intl.NumberFormat("en-IN", { maximumFractionDigits: 2 }).format(number)
    : "";
}

function rangeText(low, high) {
  if (low === "" || high === "" || low == null || high == null) return "";
  return numberText(low) + "–" + numberText(high);
}

function amountText(value) {
  if (value === "" || value == null) return "";
  const number = Number(value);
  return Number.isFinite(number) ? numberText(number) : String(value).trim();
}

function filePiece(value) {
  return String(value || "file")
    .normalize("NFKD")
    .replace(/[^\w.-]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 80) || "file";
}

function cellText(value) {
  if (value == null) return "";
  if (value instanceof Date) return new Intl.DateTimeFormat("en-IN").format(value);
  if (typeof value === "object") {
    if (Array.isArray(value.richText)) return value.richText.map((part) => part.text || "").join("");
    if (value.text) return String(value.text);
    if (value.result != null) return String(value.result);
  }
  return String(value).trim();
}

function normalizeHeader(value) {
  return String(value || "").trim().toLowerCase().replace(/[\s-]+/g, "_");
}

export async function readCandidateWorkbook(buffer) {
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer);
  } catch {
    throw new Error("Excel file could not be opened. Save it as .xlsx and upload again.");
  }
  const worksheet = workbook.worksheets[0];
  if (!worksheet) throw new Error("Excel workbook has no worksheet.");
  const headers = new Map();
  worksheet.getRow(1).eachCell((cell, column) => headers.set(normalizeHeader(cellText(cell.value)), column));
  const candidateColumn = headers.get("candidate_name") || headers.get("candidate");
  const clientColumn = headers.get("client_name") || headers.get("client");
  if (!candidateColumn || !clientColumn) {
    throw new Error("The first worksheet needs a Candidate_Name column and either Client_Name or Client.");
  }

  const candidates = [];
  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const candidateName = cellText(row.getCell(candidateColumn).value);
    const clientName = cellText(row.getCell(clientColumn).value);
    if (!candidateName && !clientName) return;
    if (!candidateName || !clientName) {
      throw new Error("Row " + rowNumber + ": both Candidate_Name and Client_Name are required.");
    }
    candidates.push({ candidateName, clientName });
  });
  if (!candidates.length) throw new Error("No candidate rows were found below the header.");
  if (new Set(candidates.map((candidate) => candidate.clientName)).size > 1) {
    throw new Error("Use one Client_Name per Excel upload so the ZIP gets one clear client name.");
  }
  if (candidates.length > 500) throw new Error("A single upload can contain up to 500 candidates.");
  return candidates;
}

function dateForLetter(value) {
  if (!value) return "";
  const date = new Date(value + "T00:00:00");
  if (Number.isNaN(date.getTime())) return "";
  return new Intl.DateTimeFormat("en-IN", {
    day: "2-digit",
    month: "long",
    year: "numeric",
    timeZone: "Asia/Kolkata"
  }).format(date);
}

function createZip(files, outputPath) {
  return new Promise((resolve, reject) => {
    const output = createWriteStream(outputPath);
    const archive = archiver("zip", { zlib: { level: 8 } });
    output.on("close", resolve);
    output.on("error", reject);
    archive.on("error", reject);
    archive.pipe(output);
    for (const file of files) archive.file(file.path, { name: file.name });
    archive.finalize();
  });
}

async function convertPdfBatch(docxPaths, outputDir) {
  const libreOffice = process.env.LIBREOFFICE_PATH || "soffice";
  let libreOfficeError;
  const profileDir = await fs.mkdtemp(path.join(os.tmpdir(), "letter-studio-lo-"));
  try {
    await execFileAsync(
      libreOffice,
      ["-env:UserInstallation=" + pathToFileURL(profileDir).href, "--headless", "--convert-to", "pdf", "--outdir", outputDir, ...docxPaths],
      { timeout: Math.max(120000, docxPaths.length * 30000), windowsHide: true }
    );
    return;
  } catch (error) {
    libreOfficeError = error;
  } finally {
    await fs.rm(profileDir, { recursive: true, force: true });
  }

  if (process.platform === "win32") {
    const cscript = process.env.CSCRIPT_PATH || "cscript.exe";
    const wordScript = path.join(serverDir, "convert-with-word.vbs");
    const wordArgs = ["//NoLogo", wordScript];
    for (const docxPath of docxPaths) wordArgs.push(docxPath, docxPath.replace(/[.]docx$/i, ".pdf"));
    try {
      await execFileAsync(
        cscript,
        wordArgs,
        { timeout: Math.max(120000, docxPaths.length * 30000), windowsHide: true }
      );
      return;
    } catch (wordError) {
      const detail = wordError.stderr || wordError.stdout || wordError.message || "Microsoft Word could not export the PDF.";
      if (libreOfficeError.code === "ENOENT") {
        throw new Error(("LibreOffice was not found, and Word PDF export failed: " + detail).slice(0, 600));
      }
      throw new Error(("PDF conversion failed in LibreOffice and Word: " + detail).slice(0, 600));
    }
  }

  if (libreOfficeError.code === "ENOENT") {
    throw new Error("Install LibreOffice and set LIBREOFFICE_PATH to its executable.");
  }
  throw new Error((libreOfficeError.stderr || libreOfficeError.message || "DOCX to PDF conversion failed.").slice(0, 500));
}

async function convertToPdfs(docxPaths, outputDir) {
  const batchSize = Math.min(100, Math.max(1, Number.parseInt(process.env.PDF_BATCH_SIZE || "30", 10) || 30));
  const workers = Math.min(3, Math.max(1, Number.parseInt(process.env.PDF_WORKERS || "3", 10) || 3));
  const batches = [];
  for (let start = 0; start < docxPaths.length; start += batchSize) {
    batches.push(docxPaths.slice(start, start + batchSize));
  }
  for (let start = 0; start < batches.length; start += workers) {
    const results = await Promise.allSettled(
      batches.slice(start, start + workers).map((batch) => convertPdfBatch(batch, outputDir))
    );
    const failure = results.find((result) => result.status === "rejected");
    if (failure) throw failure.reason;
  }
}

export async function generateOfferZip({ projectRoot, profile, templateBuffer: storedTemplateBuffer, candidates, values, onProgress = () => {} }) {
  const templatePath = path.join(projectRoot, "media", "company_templates", profile.template);
  const templateBuffer = storedTemplateBuffer || await fs.readFile(templatePath).catch(() => null);
  if (!templateBuffer) throw new Error("The selected company's Word template is missing.");
  const preparedTemplate = prepareOfferTemplate(templateBuffer);
  const tempDir = await fs.mkdtemp(path.join(os.tmpdir(), "letter-studio-"));
  const outputFiles = [];
  const docxPaths = [];
  const filenameCounts = new Map();
  try {
    for (let index = 0; index < candidates.length; index += 1) {
      const candidate = candidates[index];
      const docxPath = path.join(tempDir, "offer-" + String(index + 1).padStart(4, "0") + ".docx");
      const context = {
        candidate_name: candidate.candidateName,
        client_name: candidate.clientName,
        company_name: profile.name,
        job_role: values.jobRole,
        current_date: new Intl.DateTimeFormat("en-IN", {
          day: "2-digit",
          month: "long",
          year: "numeric",
          timeZone: "Asia/Kolkata"
        }).format(new Date()),
        joining_date: dateForLetter(values.joiningDate),
        package_range: values.packageRange || rangeText(values.packageMin, values.packageMax),
        probation_months: values.probationMonths || "",
        probation_salary_range: amountText(values.probationSalary) || rangeText(values.salaryMin, values.salaryMax),
        work_location: values.workLocation || "",
        employment_type: values.employmentType || ""
      };
      const fields = await renderOfferDocx(preparedTemplate, docxPath, context);
      const missingFields = (profile.enabledFields || []).filter((field) => !fields.has(field));
      if (missingFields.length) {
        const labels = missingFields.map((field) => fieldLabels[field] || field).join(", ");
        throw new Error(
          profile.name + " template does not have dynamic fields for: " + labels +
          ". Add the matching placeholders to its Word file before generating."
        );
      }
      const pdfPath = docxPath.replace(/\.docx$/i, ".pdf");
      const baseName = filePiece(candidate.candidateName) + "_" + filePiece(profile.name) + "_OfferLetter";
      const occurrence = (filenameCounts.get(baseName) || 0) + 1;
      filenameCounts.set(baseName, occurrence);
      outputFiles.push({
        path: pdfPath,
        name: baseName + (occurrence > 1 ? "-" + occurrence : "") + ".pdf"
      });
      docxPaths.push(docxPath);
      onProgress({ phase: "preparing", completed: index + 1, total: candidates.length });
    }

    onProgress({ phase: "converting", completed: 0, total: candidates.length });
    let conversionActive = true;
    const progressTimer = setInterval(async () => {
      try {
        const files = await fs.readdir(tempDir);
        if (conversionActive) {
          onProgress({
            phase: "converting",
            completed: files.filter((file) => file.toLowerCase().endsWith(".pdf")).length,
            total: candidates.length
          });
        }
      } catch { /* Conversion errors are reported by the converter. */ }
    }, 1000);
    try {
      await convertToPdfs(docxPaths, tempDir);
    } finally {
      conversionActive = false;
      clearInterval(progressTimer);
    }
    for (let index = 0; index < outputFiles.length; index += 1) {
      await fs.access(outputFiles[index].path).catch(() => {
        throw new Error("The PDF converter did not create the PDF for " + candidates[index].candidateName + ".");
      });
    }

    const clientName = candidates[0].clientName;
    const zipName = filePiece(profile.name) + "-" + filePiece(clientName) + "-" + indiaDate() + ".zip";
    const zipPath = path.join(tempDir, zipName);
    onProgress({ phase: "archiving", completed: candidates.length, total: candidates.length });
    await createZip(outputFiles, zipPath);
    return { zipPath, zipName, tempDir };
  } catch (error) {
    await fs.rm(tempDir, { recursive: true, force: true });
    throw error;
  }
}
