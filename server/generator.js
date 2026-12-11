import { ZipArchive } from "archiver";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { createWriteStream } from "node:fs";
import { promisify } from "node:util";
import { execFile } from "node:child_process";
import { Worker } from "node:worker_threads";
import { fileURLToPath, pathToFileURL } from "node:url";
import { DOMParser } from "@xmldom/xmldom";
import { PDFDocument } from "pdf-lib";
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

async function convertPdfBatch(docxPaths, outputDir, workerId = 0) {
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
    try {
      await convertWithWord(docxPaths, outputDir, workerId);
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

async function convertWithWord(docxPaths, outputDir, workerId = 0) {
  const manifestPath = path.join(outputDir, "word-conversion-" + workerId + ".tsv");
  const manifest = docxPaths
    .map((docxPath) => docxPath + "\t" + docxPath.replace(/[.]docx$/i, ".pdf"))
    .join("\r\n");
  await fs.writeFile(manifestPath, "\uFEFF" + manifest, "utf16le");
  try {
    const cscript = process.env.CSCRIPT_PATH || "cscript.exe";
    const wordScript = path.join(serverDir, "convert-with-word.vbs");
    await execFileAsync(cscript, ["//NoLogo", wordScript, manifestPath], {
      timeout: Math.max(120000, docxPaths.length * 30000),
      windowsHide: true
    });
  } finally {
    await fs.rm(manifestPath, { force: true });
  }
}

function localPdfWorkerCount(taskCount) {
  const configuredWorkers = Number.parseInt(process.env.LOCAL_PDF_WORKERS || "", 10);
  if (Number.isFinite(configuredWorkers) && configuredWorkers > 0) {
    return Math.max(1, Math.min(taskCount, 4, os.cpus().length, configuredWorkers));
  }
  // Two Word conversion workers materially improve local bulk generation on
  // machines with 512 MB or more currently free, while keeping a single
  // worker as the safe fallback under heavier memory pressure.
  const memoryWorkers = os.freemem() >= 512 * 1024 * 1024 ? 2 : 1;
  return Math.max(1, Math.min(taskCount, 2, os.cpus().length, memoryWorkers));
}

function localRenderWorkerCount(taskCount) {
  const memoryWorkers = Math.max(1, Math.floor(os.freemem() / (256 * 1024 * 1024)));
  return Math.max(1, Math.min(taskCount, 4, os.cpus().length, memoryWorkers));
}

async function renderOfferJobsInWorkers(templateBuffer, jobs, onProgress) {
  const workerCount = localRenderWorkerCount(jobs.length);
  if (workerCount === 1) {
    for (let index = 0; index < jobs.length; index += 1) {
      await renderOfferDocx({ buffer: templateBuffer }, jobs[index].outputPath, jobs[index].context);
      onProgress({ phase: "preparing", completed: index + 1, total: jobs.length });
    }
    return;
  }

  const batches = splitIntoWorkers(jobs, workerCount);
  await new Promise((resolve, reject) => {
    const workers = [];
    let completedWorkers = 0;
    let completedJobs = 0;
    let settled = false;
    const fail = (error) => {
      if (settled) return;
      settled = true;
      for (const worker of workers) worker.terminate().catch(() => {});
      reject(error);
    };

    for (const batch of batches) {
      const worker = new Worker(new URL("./render-worker.js", import.meta.url), {
        workerData: { templateBuffer, jobs: batch },
        execArgv: process.execArgv.filter((argument) => !argument.startsWith("--input-type")),
        resourceLimits: { maxOldGenerationSizeMb: 128, maxYoungGenerationSizeMb: 32 }
      });
      workers.push(worker);
      worker.on("message", (message) => {
        if (message.error) {
          fail(new Error(message.error));
          return;
        }
        if (message.completed) {
          completedJobs += 1;
          onProgress({ phase: "preparing", completed: completedJobs, total: jobs.length });
        }
      });
      worker.on("error", fail);
      worker.on("exit", (code) => {
        if (code !== 0) {
          fail(new Error("A local offer-letter preparation worker stopped unexpectedly."));
          return;
        }
        completedWorkers += 1;
        if (completedWorkers === batches.length && !settled) {
          settled = true;
          resolve();
        }
      });
    }
  });
}

function documentBodyParts(documentXml) {
  const opening = /<w:body\b[^>]*>/.exec(documentXml);
  const closingIndex = documentXml.lastIndexOf("</w:body>");
  const sectionStart = documentXml.lastIndexOf("<w:sectPr", closingIndex);
  const sectionClose = "</w:sectPr>";
  const sectionEnd = documentXml.indexOf(sectionClose, sectionStart) + sectionClose.length;
  if (!opening || closingIndex < 0 || sectionStart < 0 || sectionEnd < sectionClose.length) {
    throw new Error("A generated Word letter is missing its document body or section settings.");
  }
  return {
    prefix: documentXml.slice(0, opening.index + opening[0].length),
    content: documentXml.slice(opening.index + opening[0].length, sectionStart) + documentXml.slice(sectionEnd, closingIndex),
    section: documentXml.slice(sectionStart, sectionEnd),
    suffix: documentXml.slice(closingIndex)
  };
}

function makeNextPageSection(sectionXml) {
  let section = sectionXml.replace(/<w:type\b[^>]*\/>/, '<w:type w:val="nextPage"/>');
  if (!/<w:type\b/.test(section)) {
    section = section.replace(/(<w:sectPr\b[^>]*>)/, '$1<w:type w:val="nextPage"/>');
  }

  if (/<w:pgNumType\b[^>]*\/>/.test(section)) {
    section = section.replace(/<w:pgNumType\b([^>]*)\/>/, (_match, attributes) => {
      const updated = /\bw:start="[^"]*"/.test(attributes)
        ? attributes.replace(/\bw:start="[^"]*"/, 'w:start="1"')
        : attributes + ' w:start="1"';
      return "<w:pgNumType" + updated + "/>";
    });
  } else {
    const pageNumberSettings = '<w:pgNumType w:start="1"/>';
    if (/<w:pgMar\b[^>]*\/>/.test(section)) {
      section = section.replace(/(<w:pgMar\b[^>]*\/>)/, "$1" + pageNumberSettings);
    } else {
      section = section.replace(/(<w:cols\b)/, pageNumberSettings + "$1");
    }
  }

  return "<w:p><w:pPr>" + section + "</w:pPr></w:p>";
}

function remapCandidateMarkup(content, candidateIndex, identity) {
  const bookmarkIds = new Map();
  const bookmarkNames = new Map();
  content = content.replace(/<(w:bookmarkStart|w:bookmarkEnd)\b([^>]*)\/>/g, (match, element, attributes) => {
    const oldId = attributes.match(/\bw:id="([^"]+)"/)?.[1];
    if (oldId == null) return match;
    if (!bookmarkIds.has(oldId)) bookmarkIds.set(oldId, identity.bookmark++);
    attributes = attributes.replace(/\bw:id="[^"]+"/, 'w:id="' + bookmarkIds.get(oldId) + '"');
    if (element === "w:bookmarkStart") {
      const oldName = attributes.match(/\bw:name="([^"]+)"/)?.[1];
      if (oldName) {
        if (!bookmarkNames.has(oldName)) {
          const suffix = "_C" + candidateIndex;
          bookmarkNames.set(oldName, oldName.slice(0, 40 - suffix.length) + suffix);
        }
        attributes = attributes.replace(/\bw:name="[^"]+"/, 'w:name="' + bookmarkNames.get(oldName) + '"');
      }
    }
    return "<" + element + attributes + "/>";
  });
  if (bookmarkNames.size) {
    content = content.replace(/(<w:hyperlink\b[^>]*\bw:anchor=")([^"]+)(")/g, (match, before, name, after) => {
      return before + (bookmarkNames.get(name) || name) + after;
    });
  }

  content = content
    .replace(/w14:paraId="[^"]*"/g, () => 'w14:paraId="' + (identity.paragraph++).toString(16).padStart(8, "0") + '"')
    .replace(/w14:textId="[^"]*"/g, () => 'w14:textId="' + (identity.text++).toString(16).padStart(8, "0") + '"')
    .replace(/(<wp:docPr\b[^>]*\bid=")[^"]+("[^>]*>)/g, (_match, before, after) => before + identity.drawing++ + after)
    .replace(/(<wp:cNvPr\b[^>]*\bid=")[^"]+("[^>]*>)/g, (_match, before, after) => before + identity.drawing++ + after)
    .replace(/(<w:id\b[^>]*\bw:val=")[^"]+("[^>]*\/>)/g, (_match, before, after) => before + identity.contentControl++ + after);

  const paragraphOpening = /<w:p\b[^>]*>/.exec(content);
  if (!paragraphOpening) throw new Error("A generated Word letter does not contain a paragraph for its page marker.");
  const afterOpening = paragraphOpening.index + paragraphOpening[0].length;
  const paragraphProperties = /^\s*<w:pPr\b[\s\S]*?<\/w:pPr>/.exec(content.slice(afterOpening));
  const markerPosition = afterOpening + (paragraphProperties?.[0].length || 0);
  const markerId = identity.bookmark++;
  const marker = '<w:bookmarkStart w:id="' + markerId + '" w:name="OfferCandidate_' + candidateIndex + '"/>' +
    '<w:bookmarkEnd w:id="' + markerId + '"/>';
  return content.slice(0, markerPosition) + marker + content.slice(markerPosition);
}

async function mergeCandidateDocxBatch(templateBuffer, docxPaths, combinedPath) {
  const combinedZip = new PizZip(templateBuffer);
  const baseParts = documentBodyParts(combinedZip.file("word/document.xml").asText());
  const identity = { bookmark: 1, paragraph: 1, text: 1, drawing: 1, contentControl: 1 };
  const body = [];
  let finalSection = "";

  for (let index = 0; index < docxPaths.length; index += 1) {
    const candidateZip = new PizZip(await fs.readFile(docxPaths[index]));
    const candidateParts = documentBodyParts(candidateZip.file("word/document.xml").asText());
    body.push(remapCandidateMarkup(candidateParts.content, index + 1, identity));
    if (index + 1 < docxPaths.length) body.push(makeNextPageSection(candidateParts.section));
    else finalSection = candidateParts.section;
  }

  combinedZip.file("word/document.xml", baseParts.prefix + body.join("") + finalSection + baseParts.suffix);
  await fs.writeFile(combinedPath, combinedZip.generate({ type: "nodebuffer" }));
}

async function convertCombinedDocxBatch(docxPaths, outputFiles, templateBuffer, outputDir, onProgress) {
  const workerCount = localPdfWorkerCount(docxPaths.length);
  const batches = splitIntoBatches(docxPaths.map((docxPath, index) => ({ docxPath, index })), 50);
  const partsDir = path.join(outputDir, "word-batches");
  await fs.mkdir(partsDir, { recursive: true });
  let completed = 0;

  try {
    await runBatches(batches, workerCount, async (batch, workerId) => {
      const batchDir = path.join(partsDir, "worker-" + workerId);
      await fs.mkdir(batchDir, { recursive: true });
      const combinedPath = path.join(batchDir, "combined.docx");
      const combinedPdf = path.join(batchDir, "combined.pdf");
      const pageMapPath = path.join(batchDir, "pages.txt");
      await mergeCandidateDocxBatch(templateBuffer, batch.map((item) => item.docxPath), combinedPath);

      const cscript = process.env.CSCRIPT_PATH || "cscript.exe";
      const wordScript = path.join(serverDir, "convert-batch-with-word.vbs");
      await execFileAsync(cscript, ["//NoLogo", wordScript, combinedPath, combinedPdf, pageMapPath, String(batch.length)], {
        timeout: Math.max(180000, batch.length * 30000),
        windowsHide: true
      });

      const pageMap = (await fs.readFile(pageMapPath, "utf8"))
        .split(/\r?\n/)
        .map((value) => Number.parseInt(value.trim(), 10))
        .filter(Number.isFinite);
      const totalPages = pageMap[0];
      const candidateStarts = pageMap.slice(1);
      if (!totalPages || candidateStarts.length !== batch.length || candidateStarts.some((page, index) =>
        page < 1 || page > totalPages || (index > 0 && page <= candidateStarts[index - 1]))) {
        throw new Error("Word returned invalid page positions for the generated offer letters.");
      }

      const sourcePdf = await PDFDocument.load(await fs.readFile(combinedPdf));
      if (sourcePdf.getPageCount() !== totalPages) {
        throw new Error("Word's page map did not match the exported PDF.");
      }
      for (let index = 0; index < batch.length; index += 1) {
        const firstPage = candidateStarts[index];
        const lastPage = (candidateStarts[index + 1] || totalPages + 1) - 1;
        const pageIndexes = Array.from({ length: lastPage - firstPage + 1 }, (_, page) => firstPage - 1 + page);
        const candidatePdf = await PDFDocument.create();
        const pages = await candidatePdf.copyPages(sourcePdf, pageIndexes);
        pages.forEach((page) => candidatePdf.addPage(page));
        await fs.writeFile(outputFiles[batch[index].index].path, await candidatePdf.save({ useObjectStreams: false }));
        completed += 1;
        onProgress({ phase: "converting", completed, total: docxPaths.length });
      }
    });
  } finally {
    await fs.rm(partsDir, { recursive: true, force: true });
  }
}

function splitIntoWorkers(paths, workerCount) {
  const batches = [];
  const batchSize = Math.ceil(paths.length / workerCount);
  for (let start = 0; start < paths.length; start += batchSize) {
    batches.push(paths.slice(start, start + batchSize));
  }
  return batches;
}

function splitIntoBatches(items, batchSize) {
  const batches = [];
  for (let start = 0; start < items.length; start += batchSize) {
    batches.push(items.slice(start, start + batchSize));
  }
  return batches;
}

function splitForWindowsCommandLine(paths, executable, outputDir) {
  const maxCommandChars = process.platform === "win32" ? 24000 : 1000000;
  const baseChars = executable.length + outputDir.length + 512;
  const batches = [];
  let batch = [];
  let commandChars = baseChars;
  for (const docxPath of paths) {
    const nextChars = docxPath.length + 4;
    if (batch.length && commandChars + nextChars > maxCommandChars) {
      batches.push(batch);
      batch = [];
      commandChars = baseChars;
    }
    batch.push(docxPath);
    commandChars += nextChars;
  }
  if (batch.length) batches.push(batch);
  return batches;
}

async function runBatches(batches, workerCount, runBatch) {
  let nextBatch = 0;
  let stopped = false;
  let firstError = null;
  const workers = Array.from({ length: Math.min(workerCount, batches.length) }, async (_, workerId) => {
    while (!stopped) {
      const batchIndex = nextBatch++;
      if (batchIndex >= batches.length) return;
      try {
        await runBatch(batches[batchIndex], workerId);
      } catch (error) {
        firstError ||= error;
        stopped = true;
      }
    }
  });
  await Promise.all(workers);
  if (firstError) throw firstError;
}

async function convertToPdfs(docxPaths, outputDir) {
  if (!docxPaths.length) return;
  if (process.env.RENDER || process.platform !== "win32") {
    for (let start = 0; start < docxPaths.length; start += 30) {
      await convertPdfBatch(docxPaths.slice(start, start + 30), outputDir);
    }
    return;
  }

  const workerCount = localPdfWorkerCount(docxPaths.length);
  const libreOffice = process.env.LIBREOFFICE_PATH || "soffice";
  let libreOfficeAvailable = true;
  try {
    await execFileAsync(libreOffice, ["--version"], { timeout: 15000, windowsHide: true });
  } catch {
    libreOfficeAvailable = false;
  }

  if (!libreOfficeAvailable && process.platform === "win32") {
    const batches = splitIntoWorkers(docxPaths, workerCount);
    try {
      await runBatches(batches, workerCount, (batch, workerId) => convertWithWord(batch, outputDir, workerId));
    } catch (error) {
      const detail = error.stderr || error.stdout || error.message || "Microsoft Word could not export the PDFs.";
      throw new Error(("LibreOffice was not found, and Word PDF export failed: " + detail).slice(0, 600));
    }
    return;
  }
  if (!libreOfficeAvailable) {
    throw new Error("LibreOffice was not found. Install it and set LIBREOFFICE_PATH to its executable.");
  }

  const batches = splitForWindowsCommandLine(docxPaths, libreOffice, outputDir);
  await runBatches(batches, workerCount, (batch, workerId) => convertPdfBatch(batch, outputDir, workerId));
}

function templateRestartsPageNumbers(templateBuffer) {
  const zip = new PizZip(templateBuffer);
  const documentXml = zip.file("word/document.xml")?.asText() || "";
  return /<w:pgNumType\b[^>]*\bw:start=/.test(documentXml);
}

async function useCombinedWordBatch(templateBuffer) {
  if (process.env.RENDER || process.platform !== "win32") return false;
  // Word reports bookmark pages relative to restarted sections in some templates.
  // Export these letters individually so batch splitting cannot drop or merge pages.
  if (templateRestartsPageNumbers(templateBuffer)) return false;
  const libreOffice = process.env.LIBREOFFICE_PATH || "soffice";
  try {
    await execFileAsync(libreOffice, ["--version"], { timeout: 15000, windowsHide: true });
    return false;
  } catch {
    return true;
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
  const renderJobs = [];
  const filenameCounts = new Map();
  try {
    const missingFields = (profile.enabledFields || []).filter((field) => !preparedTemplate.coverage.has(field));
    if (missingFields.length) {
      const labels = missingFields.map((field) => fieldLabels[field] || field).join(", ");
      throw new Error(
        profile.name + " template does not have dynamic fields for: " + labels +
        ". Add the matching placeholders to its Word file before generating."
      );
    }
    const sharedContext = {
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
    const combinedWordBatch = await useCombinedWordBatch(preparedTemplate.buffer);
    for (let index = 0; index < candidates.length; index += 1) {
      const candidate = candidates[index];
      const docxPath = path.join(tempDir, "offer-" + String(index + 1).padStart(4, "0") + ".docx");
      const context = {
        ...sharedContext,
        candidate_name: candidate.candidateName,
        candidate_first_name: candidate.candidateName.trim().split(/\s+/)[0] || "",
        client_name: candidate.clientName,
        company_name: profile.name,
        job_role: candidate.jobRole || values.jobRole
      };
      const pdfPath = docxPath.replace(/\.docx$/i, ".pdf");
      const baseName = filePiece(candidate.candidateName) + "_" + filePiece(profile.name) + "_OfferLetter";
      const occurrence = (filenameCounts.get(baseName) || 0) + 1;
      filenameCounts.set(baseName, occurrence);
      outputFiles.push({
        path: pdfPath,
        name: baseName + (occurrence > 1 ? "-" + occurrence : "") + ".pdf"
      });
      docxPaths.push(docxPath);
      renderJobs.push({ outputPath: docxPath, context });
    }

    if (process.env.RENDER || process.platform !== "win32") {
      for (let index = 0; index < renderJobs.length; index += 1) {
        await renderOfferDocx(preparedTemplate, renderJobs[index].outputPath, renderJobs[index].context);
        onProgress({ phase: "preparing", completed: index + 1, total: candidates.length });
      }
    } else {
      await renderOfferJobsInWorkers(preparedTemplate.buffer, renderJobs, onProgress);
    }

    onProgress({ phase: "converting", completed: 0, total: candidates.length });
    if (combinedWordBatch) {
      await convertCombinedDocxBatch(docxPaths, outputFiles, preparedTemplate.buffer, tempDir, onProgress);
    } else {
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
