import "dotenv/config";
import express from "express";
import multer from "multer";
import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { fileURLToPath } from "node:url";
import { generateOfferZip, readCandidateWorkbook } from "./generator.js";
import { prepareOfferTemplate } from "./documents.js";
import {
  createCompanyWithTemplate,
  getCompanies,
  getCompany,
  getCompanyTemplateBuffer,
  getRoles,
  initializeDatabase,
  saveRole,
  updateCompanyTemplate
} from "./db.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const projectRoot = path.resolve(here, "..");
const app = express();
const port = Number(process.env.PORT || 4000);
const host = process.env.HOST || (process.env.RENDER ? "0.0.0.0" : "127.0.0.1");
const progressById = new Map();
const rateLimitEntries = new Map();
let generationQueue = Promise.resolve();
let generationRequests = 0;

app.set("trust proxy", 1);

function rateLimit({ windowMs, maxRequests }) {
  return (req, res, next) => {
    const now = Date.now();
    const key = req.ip + ":" + req.path;
    let entry = rateLimitEntries.get(key);
    if (!entry || entry.expiresAt <= now) {
      entry = { count: 0, expiresAt: now + windowMs };
      rateLimitEntries.set(key, entry);
    }
    entry.count += 1;
    if (rateLimitEntries.size > 5000) {
      for (const [entryKey, value] of rateLimitEntries) {
        if (value.expiresAt <= now) rateLimitEntries.delete(entryKey);
      }
    }
    if (entry.count > maxRequests) {
      const retryAfter = Math.max(1, Math.ceil((entry.expiresAt - now) / 1000));
      res.setHeader("Retry-After", String(retryAfter));
      const retryMinutes = Math.max(1, Math.ceil(retryAfter / 60));
      const message = req.path === "/api/generate"
        ? `Generation limit reached (${maxRequests} batches per ${Math.round(windowMs / 60000)} minutes). Try again in about ${retryMinutes} min. One Excel upload can include any number of candidates.`
        : `Too many requests. Try again in about ${retryMinutes} min.`;
      return res.status(429).json({ error: message });
    }
    return next();
  };
}

const generationRateLimit = process.env.RENDER
  ? rateLimit({ windowMs: 10 * 60 * 1000, maxRequests: 60 })
  : (_req, _res, next) => next();

const rateLimitCleanup = setInterval(() => {
  const now = Date.now();
  for (const [key, entry] of rateLimitEntries) {
    if (entry.expiresAt <= now) rateLimitEntries.delete(key);
  }
}, 60 * 1000);
rateLimitCleanup.unref();

function reserveGenerationRequest(_req, res, next) {
  if (generationRequests >= 2) {
    return res.status(429).json({ error: "The letter generator is busy. Wait for the current batch to finish, then try again." });
  }
  generationRequests += 1;
  let released = false;
  res.locals.releaseGenerationRequest = () => {
    if (released) return;
    released = true;
    generationRequests -= 1;
  };
  return next();
}

async function withGenerationSlot(task) {
  const previous = generationQueue;
  let release;
  generationQueue = new Promise((resolve) => { release = resolve; });
  await previous;
  try {
    return await task();
  } finally {
    release();
  }
}

function companySlugForName(name) {
  const slug = name.normalize("NFKD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 120)
    .replace(/-+$/g, "");
  return slug || "company-" + randomUUID().slice(0, 8);
}

function expireProgress(batchId) {
  if (!batchId) return;
  const timer = setTimeout(() => progressById.delete(batchId), 5 * 60 * 1000);
  timer.unref();
}

app.use(express.json({ limit: "64kb" }));
app.get("/health", (_req, res) => res.status(200).send("ok"));
const companyTemplateUpload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 5 * 1024 * 1024, files: 1, fields: 2 }
});
const candidateExcelUpload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 2 * 1024 * 1024, files: 1, fields: 32, parts: 33 }
});
const configurableTemplateFields = [
  "job_role",
  "joining_date",
  "package_range",
  "probation_months",
  "probation_salary_range",
  "work_location",
  "employment_type",
  "package_in_words",
  "department",
  "reporting_to",
  "notice_period"
];

app.get("/api/companies", async (_req, res, next) => {
  try {
    const profiles = await getCompanies();
    const enriched = await Promise.all(
      profiles.map(async (profile) => ({ ...profile, roles: await getRoles(profile.slug) }))
    );
    res.json(enriched);
  } catch (error) {
    next(error);
  }
});

app.post("/api/companies", rateLimit({ windowMs: 60 * 60 * 1000, maxRequests: 10 }), companyTemplateUpload.single("companyTemplate"), async (req, res, next) => {
  try {
    const name = String(req.body.companyName || "").trim();
    if (!name || name.length > 180) {
      return res.status(400).json({ error: "Company name must be between 1 and 180 characters." });
    }
    if (!req.file) return res.status(400).json({ error: "Upload the company's .docx offer-letter template." });
    if (!String(req.file.originalname || "").toLowerCase().endsWith(".docx")) {
      return res.status(400).json({ error: "Only a Word .docx template can be uploaded." });
    }

    const slug = companySlugForName(name);

    let preparedTemplate;
    try {
      preparedTemplate = prepareOfferTemplate(req.file.buffer);
    } catch {
      return res.status(400).json({ error: "This file could not be read as a valid .docx template." });
    }
    const enabledFields = [...preparedTemplate.coverage];
    if (!enabledFields.includes("candidate_name") || !enabledFields.includes("job_role")) {
      return res.status(400).json({
        error: "The template must include [CANDIDATE_NAME] and [ROLE] placeholders so each letter can be personalized."
      });
    }

    const templateFile = path.basename(String(req.file.originalname || "offer-letter.docx").replace(/\\/g, "/"))
      .replace(/[\u0000-\u001f]/g, "")
      .slice(0, 255) || "offer-letter.docx";
    try {
      const company = await createCompanyWithTemplate({
        slug,
        name,
        templateFile,
        templateBuffer: req.file.buffer,
        enabledFields
      });
      return res.status(201).json({ company: { ...company, roles: [] } });
    } catch (error) {
      if (error.code === "COMPANY_EXISTS" || error.code === "ER_DUP_ENTRY") {
        return res.status(409).json({ error: "A company with this name already exists." });
      }
      throw error;
    }
  } catch (error) {
    next(error);
  }
});

app.put("/api/companies/:slug/template", rateLimit({ windowMs: 60 * 60 * 1000, maxRequests: 10 }), companyTemplateUpload.single("companyTemplate"), async (req, res, next) => {
  try {
    const company = await getCompany(String(req.params.slug || "").trim());
    if (!company) return res.status(404).json({ error: "The selected company was not found." });
    if (!req.file) return res.status(400).json({ error: "Choose the replacement .docx template." });
    if (!String(req.file.originalname || "").toLowerCase().endsWith(".docx")) {
      return res.status(400).json({ error: "Only a Word .docx template can replace the existing format." });
    }

    let preparedTemplate;
    try {
      preparedTemplate = prepareOfferTemplate(req.file.buffer);
    } catch {
      return res.status(400).json({ error: "This file could not be read as a valid .docx template." });
    }
    const coverage = preparedTemplate.coverage;
    if (!coverage.has("candidate_name") || !coverage.has("job_role")) {
      return res.status(400).json({
        error: "The template must include [CANDIDATE_NAME] and [ROLE] placeholders so each letter can be personalized."
      });
    }
    const enabledFields = configurableTemplateFields.filter((field) => coverage.has(field));
    const templateFile = path.basename(String(req.file.originalname || "offer-letter.docx").replace(/\\/g, "/"))
      .replace(/[\u0000-\u001f]/g, "")
      .slice(0, 255) || "offer-letter.docx";

    const updatedCompany = await updateCompanyTemplate({
      slug: company.slug,
      templateFile,
      templateBuffer: req.file.buffer,
      enabledFields
    });
    const roles = await getRoles(company.slug);
    return res.json({ company: { ...updatedCompany, roles } });
  } catch (error) {
    if (error.code === "COMPANY_NOT_FOUND") return res.status(404).json({ error: error.message });
    next(error);
  }
});

app.post("/api/roles", rateLimit({ windowMs: 60 * 60 * 1000, maxRequests: 30 }), async (req, res, next) => {
  try {
    const { companySlug, title } = req.body || {};
    const role = String(title || "").trim();
    if (!(await getCompany(companySlug))) {
      return res.status(400).json({ error: "Choose a valid company." });
    }
    if (!role || role.length > 160) return res.status(400).json({ error: "Role must be 1 to 160 characters." });
    const roles = await saveRole(companySlug, role);
    return res.json({ roles });
  } catch (error) {
    next(error);
  }
});

app.get("/api/progress/:batchId", (req, res) => {
  if (!/^[0-9a-f-]{36}$/i.test(req.params.batchId)) {
    return res.status(400).json({ error: "Invalid batch ID." });
  }
  res.setHeader("Cache-Control", "no-store");
  const progress = progressById.get(req.params.batchId);
  return res.json(progress || { phase: "uploading", completed: 0, total: 0 });
});

app.post("/api/generate", generationRateLimit, reserveGenerationRequest, candidateExcelUpload.single("candidateExcel"), async (req, res, next) => {
  try {
    const batchId = /^[0-9a-f-]{36}$/i.test(String(req.body.batchId || "")) ? req.body.batchId : "";
    const trackProgress = (progress) => {
      if (batchId) progressById.set(batchId, progress);
    };
    const companySlug = String(req.body.companySlug || "").trim();
    if (!companySlug) return res.status(400).json({ error: "Choose a company." });
    const profile = await getCompany(companySlug);
    if (!profile) return res.status(400).json({ error: "Choose a company." });
    const jobRole = String(req.body.jobRole || "").trim();

    let candidates;
    if (req.body.mode === "excel") {
      if (!req.file) return res.status(400).json({ error: "Upload an .xlsx candidate file." });
      try {
        candidates = await readCandidateWorkbook(req.file.buffer);
      } catch (error) {
        return res.status(400).json({ error: error.message });
      }
    } else {
      const candidateName = String(req.body.candidateName || "").trim();
      const clientName = String(req.body.clientName || "").trim();
      if (!candidateName || !clientName) {
        return res.status(400).json({ error: "Enter both candidate and client names." });
      }
      if (!jobRole) return res.status(400).json({ error: "Choose or add a job role." });
      candidates = [{ candidateName, clientName }];
    }

    if (req.body.mode === "excel") {
      const rowWithoutRole = candidates.find((candidate) => !candidate.jobRole && !jobRole);
      if (rowWithoutRole) {
        return res.status(400).json({
          error: `Excel row ${rowWithoutRole.rowNumber || "?"} needs a Job_Role value, or choose a default job role in the form.`
        });
      }
      candidates = candidates.map((candidate) => ({ ...candidate, jobRole: candidate.jobRole || jobRole }));
    }

    const values = {
      jobRole,
      joiningDate: req.body.joiningDate || "",
      packageRange: String(req.body.packageRange || "").trim(),
      packageMin: req.body.packageMin || "",
      packageMax: req.body.packageMax || "",
      probationMonths: req.body.probationMonths || "",
      probationSalary: String(req.body.probationSalary || "").trim(),
      workLocation: String(req.body.workLocation || "").trim(),
      employmentType: String(req.body.employmentType || "").trim(),
      packageInWords: String(req.body.packageInWords || "").trim(),
      department: String(req.body.department || "").trim(),
      reportingTo: String(req.body.reportingTo || "").trim(),
      noticePeriod: String(req.body.noticePeriod || "").trim(),
      salaryMin: req.body.salaryMin || "",
      salaryMax: req.body.salaryMax || ""
    };
    for (const field of profile.enabledFields || []) {
      if (field === "joining_date" && !values.joiningDate) return res.status(400).json({ error: "Enter the joining date." });
      if (field === "package_range" && !values.packageRange && (!values.packageMin || !values.packageMax)) {
        return res.status(400).json({ error: "Choose or enter a full-time salary range." });
      }
      if (field === "probation_months" && !values.probationMonths) {
        return res.status(400).json({ error: "Enter the probation period." });
      }
      if (field === "probation_salary_range" && !values.probationSalary && (!values.salaryMin || !values.salaryMax)) {
        return res.status(400).json({ error: "Choose or enter a probation salary or stipend amount." });
      }
      if (field === "work_location" && !values.workLocation) {
        return res.status(400).json({ error: "Enter the work location." });
      }
      if (field === "employment_type" && !values.employmentType) {
        return res.status(400).json({ error: "Choose or enter the employment type." });
      }
      if (field === "package_in_words" && !values.packageInWords) {
        return res.status(400).json({ error: "Enter the full-time salary amount in words." });
      }
      if (field === "department" && !values.department) {
        return res.status(400).json({ error: "Enter the department." });
      }
      if (field === "reporting_to" && !values.reportingTo) {
        return res.status(400).json({ error: "Enter the reporting manager's name and designation." });
      }
      if (field === "notice_period" && !values.noticePeriod) {
        return res.status(400).json({ error: "Enter the notice period in days." });
      }
    }

    trackProgress({ phase: "preparing", completed: 0, total: candidates.length });
    trackProgress({ phase: "queued", completed: 0, total: candidates.length });
    let result;
    try {
      result = await withGenerationSlot(async () => {
        const templateBuffer = await getCompanyTemplateBuffer(profile.slug);
        return generateOfferZip({ projectRoot, profile, templateBuffer, candidates, values, onProgress: trackProgress });
      });
    } catch (error) {
      trackProgress({ phase: "failed", completed: 0, total: candidates.length });
      expireProgress(batchId);
      return res.status(422).json({ error: error.message || "Offer letters could not be generated." });
    }
    res.download(result.zipPath, result.zipName, async (error) => {
      await fs.rm(result.tempDir, { recursive: true, force: true });
      trackProgress({ phase: "done", completed: candidates.length, total: candidates.length });
      expireProgress(batchId);
      if (error && !res.headersSent) next(error);
    });
  } catch (error) {
    next(error);
  } finally {
    res.locals.releaseGenerationRequest?.();
  }
});

app.use((error, req, res, _next) => {
  res.locals.releaseGenerationRequest?.();
  console.error(error);
  if (res.headersSent) return;
  const status = error instanceof multer.MulterError ? 400 : 500;
  res.status(status).json({ error: error.message || "The request could not be completed." });
});

const builtClient = path.join(projectRoot, "client", "dist");
app.use(express.static(builtClient));
app.use((req, res) => {
  if (req.path.startsWith("/api/")) return res.status(404).json({ error: "API route not found." });
  return res.sendFile(path.join(builtClient, "index.html"));
});

async function initializeDatabaseWithRetry() {
  const maxAttempts = 30;
  for (let attempt = 1; attempt <= maxAttempts; attempt += 1) {
    try {
      await initializeDatabase();
      return;
    } catch (error) {
      if (attempt === maxAttempts) throw error;
      console.error("MySQL is not ready yet (" + attempt + "/" + maxAttempts + "): " + error.message);
      await new Promise((resolve) => setTimeout(resolve, 5000));
    }
  }
}

initializeDatabaseWithRetry()
  .then(() => {
    app.listen(port, host, () => console.log("Offer Letter Studio listening on http://" + host + ":" + port));
  })
  .catch((error) => {
    console.error("MySQL startup failed:", error.message);
    process.exitCode = 1;
  });
