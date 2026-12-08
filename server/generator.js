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
  employment_type: "Employment type",
  package_in_words: "Salary amount in words",
  department: "Department",
  reporting_to: "Reporting manager",
  notice_period: "Notice period"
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
  return String(value || "").trim().toLowerCase().replace(/\*/g, "").replace(/[\s-]+/g, "_");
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

function workbookCellText(cell, sharedStrings) {
  const rawValue = cell.getElementsByTagName("v").item(0)?.textContent || "";
  if (cell.getAttribute("t") === "s") return sharedStrings[Number(rawValue)] || "";
  if (cell.getAttribute("t") === "inlineStr") return xmlTextNodes(cell, "t").join("");
  return rawValue;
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
  const relationships = relationshipsXml.getElementsByTagName("Relationship");
  const relationshipsById = new Map();
  for (let index = 0; index < relationships.length; index += 1) {
    const relationship = relationships.item(index);
    relationshipsById.set(relationship.getAttribute("Id"), relationship.getAttribute("Target"));
  }
  const sheetPaths = [];
  for (let index = 0; index < sheets.length; index += 1) {
    const target = String(relationshipsById.get(sheets.item(index).getAttribute("r:id")) || "").replace(/\\/g, "/");
    const sheetPath = target.startsWith("/") ? target.slice(1) : path.posix.join("xl", target);
    if (sheetPath.startsWith("xl/worksheets/") && !sheetPath.includes("../")) sheetPaths.push(sheetPath);
  }
  if (!sheetPaths.length) throw new Error("Excel workbook has no valid worksheet references.");

  const sharedStringsFile = zip.file("xl/sharedStrings.xml");
  const sharedStrings = [];
  if (sharedStringsFile) {
    const sharedStringItems = parseXml(zip, "xl/sharedStrings.xml").getElementsByTagName("si");
    for (let index = 0; index < sharedStringItems.length; index += 1) {
      sharedStrings.push(xmlTextNodes(sharedStringItems.item(index), "t").join(""));
    }
  }

  let rows = null;
  let headers = null;
  let headerRowIndex = -1;
  let candidateColumn = 0;
  let clientColumn = 0;
  let jobRoleColumn = 0;
  for (const sheetPath of sheetPaths) {
    const worksheet = parseXml(zip, sheetPath);
    const sheetRows = worksheet.getElementsByTagName("row");
    const headerScanRows = Math.min(sheetRows.length, 100);
    for (let rowIndex = 0; rowIndex < headerScanRows; rowIndex += 1) {
      const rowCells = sheetRows.item(rowIndex).getElementsByTagName("c");
      const possibleHeaders = new Map();
      for (let index = 0; index < rowCells.length; index += 1) {
        const cell = rowCells.item(index);
        possibleHeaders.set(normalizeHeader(workbookCellText(cell, sharedStrings)), columnNumber(cell.getAttribute("r")));
      }
      const possibleCandidateColumn = possibleHeaders.get("candidate_name") || possibleHeaders.get("candidate") || possibleHeaders.get("name");
      const possibleClientColumn = possibleHeaders.get("client_name") || possibleHeaders.get("client");
      if (!possibleCandidateColumn || !possibleClientColumn) continue;
      rows = sheetRows;
      headers = possibleHeaders;
      headerRowIndex = rowIndex;
      candidateColumn = possibleCandidateColumn;
      clientColumn = possibleClientColumn;
      jobRoleColumn = headers.get("job_role") || headers.get("role") || headers.get("job_title") || headers.get("designation") || 0;
      break;
    }
    if (headers) break;
  }
  if (!headers) {
    throw new Error("A worksheet needs a Name, Candidate_Name, or Candidate column and either Client_Name or Client within its first 100 rows.");
  }

  const candidates = [];
  for (let rowIndex = headerRowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows.item(rowIndex);
    const cells = row.getElementsByTagName("c");
    const values = new Map();
    for (let cellIndex = 0; cellIndex < cells.length; cellIndex += 1) {
      const cell = cells.item(cellIndex);
      const column = columnNumber(cell.getAttribute("r"));
      values.set(column, String(workbookCellText(cell, sharedStrings)).trim());
    }
    const candidateName = values.get(candidateColumn) || "";
    const clientName = values.get(clientColumn) || "";
    const jobRole = jobRoleColumn ? values.get(jobRoleColumn) || "" : "";
    if (!candidateName && !clientName) continue;
    if (!candidateName || !clientName) {
      throw new Error("Row " + row.getAttribute("r") + ": a candidate name (Name/Candidate_Name/Candidate) and client name are required.");
    }
    candidates.push({ candidateName, clientName, jobRole, rowNumber: row.getAttribute("r") });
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
  const pdfsPerLibreOfficeRun = process.env.RENDER ? 30 : 100;
  for (let start = 0; start < docxPaths.length; start += pdfsPerLibreOfficeRun) {
    await convertPdfBatch(docxPaths.slice(start, start + pdfsPerLibreOfficeRun), outputDir);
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
        candidate_first_name: candidate.candidateName.trim().split(/\s+/)[0] || "",
        client_name: candidate.clientName,
        company_name: profile.name,
        job_role: candidate.jobRole || values.jobRole,
        current_date: new Intl.DateTimeFormat("en-IN", {
          day: "2-digit",
          month: "long",
          year: "numeric",
          timeZone: "Asia/Kolkata"
        }).format(new Date()),
        joining_date: dateForLetter(values.joiningDate),
        package_range: values.packageRange || rangeText(values.packageMin, values.packageMax),
        package_in_words: values.packageInWords || "",
        probation_months: values.probationMonths || "",
        probation_salary_range: amountText(values.probationSalary) || rangeText(values.salaryMin, values.salaryMax),
        work_location: values.workLocation || "",
        employment_type: values.employmentType || "",
        department: values.department || "",
        reporting_to: values.reportingTo || "",
        notice_period: values.noticePeriod || ""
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
    await Promise.all(docxPaths.map((docxPath) => fs.rm(docxPath, { force: true })));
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
