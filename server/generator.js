import { ZipArchive } from "archiver";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { createWriteStream } from "node:fs";
import { promisify } from "node:util";
import { execFile } from "node:child_process";
import { fileURLToPath, pathToFileURL } from "node:url";
import { DOMParser } from "@xmldom/xmldom";
import PizZip from "pizzip";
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

function normalizeHeader(value) {
  return String(value || "").trim().toLowerCase().replace(/[\s-]+/g, "_");
}

function xmlTextNodes(parent, tagName) {
  const nodes = parent.getElementsByTagName(tagName);
  return Array.from({ length: nodes.length }, (_, index) => nodes.item(index).textContent || "");
}

function columnNumber(cellReference) {
  const letters = String(cellReference || "").match(/[A-Z]+/i)?.[0]?.toUpperCase();
  if (!letters) return 0;
  let number = 0;
  for (const letter of letters) number = number * 26 + letter.charCodeAt(0) - 64;
  return number;
}

function parseXml(zip, filePath) {
  const file = zip.file(filePath);
  if (!file || file.dir) throw new Error("Workbook is missing " + filePath + ".");
  return new DOMParser({ errorHandler: { warning() {}, error() {}, fatalError() {} } })
    .parseFromString(file.asText(), "application/xml");
}

export async function readCandidateWorkbook(buffer) {
  let zip;
  try {
    zip = new PizZip(buffer);
  } catch {
    throw new Error("Excel file could not be opened. Save it as .xlsx and upload again.");
  }

  const archiveFiles = Object.values(zip.files).filter((file) => !file.dir);
  const expandedSize = archiveFiles.reduce((total, file) => total + Number(file._data?.uncompressedSize || 0), 0);
  if (archiveFiles.length > 100 || !Number.isFinite(expandedSize) || expandedSize > 5 * 1024 * 1024) {
    throw new Error("Excel workbook is too complex or expands beyond the 5 MB safety limit. Remove embedded media or split the workbook into smaller files.");
  }

  let workbookXml;
  let relationshipsXml;
  try {
    workbookXml = parseXml(zip, "xl/workbook.xml");
    relationshipsXml = parseXml(zip, "xl/_rels/workbook.xml.rels");
  } catch {
    throw new Error("Excel file could not be opened. Save it as .xlsx and upload again.");
  }
  const sheets = workbookXml.getElementsByTagName("sheet");
  if (!sheets.length) throw new Error("Excel workbook has no worksheet.");
  const firstRelationshipId = sheets.item(0).getAttribute("r:id");
  const relationships = relationshipsXml.getElementsByTagName("Relationship");
  let firstSheetPath = "";
  for (let index = 0; index < relationships.length; index += 1) {
    const relationship = relationships.item(index);
    if (relationship.getAttribute("Id") !== firstRelationshipId) continue;
    const target = relationship.getAttribute("Target").replace(/\\/g, "/");
    firstSheetPath = target.startsWith("/") ? target.slice(1) : path.posix.join("xl", target);
    break;
  }
  if (!firstSheetPath.startsWith("xl/worksheets/") || firstSheetPath.includes("../")) {
    throw new Error("Excel workbook has an invalid first worksheet reference.");
  }

  const worksheet = parseXml(zip, firstSheetPath);
  const sharedStringsFile = zip.file("xl/sharedStrings.xml");
  const sharedStrings = [];
  if (sharedStringsFile) {
    const sharedStringItems = parseXml(zip, "xl/sharedStrings.xml").getElementsByTagName("si");
    for (let index = 0; index < sharedStringItems.length; index += 1) {
      sharedStrings.push(xmlTextNodes(sharedStringItems.item(index), "t").join(""));
    }
  }
  const rows = worksheet.getElementsByTagName("row");
  if (!rows.length) throw new Error("Excel workbook has no worksheet.");

  const headers = new Map();
  const firstRowCells = rows.item(0).getElementsByTagName("c");
  for (let index = 0; index < firstRowCells.length; index += 1) {
    const cell = firstRowCells.item(index);
    const cellValue = cell.getElementsByTagName("v").item(0)?.textContent || "";
    const value = cell.getAttribute("t") === "s" ? sharedStrings[Number(cellValue)] || "" :
      cell.getAttribute("t") === "inlineStr" ? xmlTextNodes(cell, "t").join("") : cellValue;
    headers.set(normalizeHeader(value), columnNumber(cell.getAttribute("r")));
  }
  const candidateColumn = headers.get("candidate_name") || headers.get("candidate");
  const clientColumn = headers.get("client_name") || headers.get("client");
  if (!candidateColumn || !clientColumn) {
    throw new Error("The first worksheet needs a Candidate_Name column and either Client_Name or Client.");
  }

  const candidates = [];
  for (let rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows.item(rowIndex);
    const cells = row.getElementsByTagName("c");
    const values = new Map();
    for (let cellIndex = 0; cellIndex < cells.length; cellIndex += 1) {
      const cell = cells.item(cellIndex);
      const column = columnNumber(cell.getAttribute("r"));
      const rawValue = cell.getElementsByTagName("v").item(0)?.textContent || "";
      const value = cell.getAttribute("t") === "s" ? sharedStrings[Number(rawValue)] || "" :
        cell.getAttribute("t") === "inlineStr" ? xmlTextNodes(cell, "t").join("") : rawValue;
      values.set(column, String(value).trim());
    }
    const candidateName = values.get(candidateColumn) || "";
    const clientName = values.get(clientColumn) || "";
    if (!candidateName && !clientName) continue;
    if (!candidateName || !clientName) {
      throw new Error("Row " + row.getAttribute("r") + ": both Candidate_Name and Client_Name are required.");
    }
    candidates.push({ candidateName, clientName });
  }
  if (!candidates.length) throw new Error("No candidate rows were found below the header.");
  if (new Set(candidates.map((candidate) => candidate.clientName)).size > 1) {
    throw new Error("Use one Client_Name per Excel upload so the ZIP gets one clear client name.");
  }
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
    const archive = new ZipArchive({ zlib: { level: 0 } });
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
  const batchSize = Math.min(1, Math.max(1, Number.parseInt(process.env.PDF_BATCH_SIZE || "1", 10) || 1));
  const workers = Math.min(1, Math.max(1, Number.parseInt(process.env.PDF_WORKERS || "1", 10) || 1));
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
  const filenameCounts = new Map();
  const candidateBatchSize = 30;
  try {
    for (let batchStart = 0; batchStart < candidates.length; batchStart += candidateBatchSize) {
      const batch = candidates.slice(batchStart, batchStart + candidateBatchSize);
      const batchOutputs = [];
      const docxPaths = [];

      for (let batchIndex = 0; batchIndex < batch.length; batchIndex += 1) {
        const index = batchStart + batchIndex;
        const candidate = batch[batchIndex];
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
        batchOutputs.push({
          path: pdfPath,
          name: baseName + (occurrence > 1 ? "-" + occurrence : "") + ".pdf"
        });
        docxPaths.push(docxPath);
        onProgress({ phase: "preparing", completed: index + 1, total: candidates.length });
      }

      onProgress({ phase: "converting", completed: batchStart, total: candidates.length });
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
      await Promise.all(docxPaths.map((docxPath) => fs.rm(docxPath, { force: true })));
      for (let index = 0; index < batchOutputs.length; index += 1) {
        await fs.access(batchOutputs[index].path).catch(() => {
          throw new Error("The PDF converter did not create the PDF for " + batch[index].candidateName + ".");
        });
      }
      outputFiles.push(...batchOutputs);
      onProgress({ phase: "converting", completed: batchStart + batch.length, total: candidates.length });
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
