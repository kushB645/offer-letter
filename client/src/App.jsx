import { useEffect, useMemo, useState } from "react";

const fieldNames = {
  job_role: "Job role",
  joining_date: "Joining date",
  package_range: "Full-time salary range",
  probation_months: "Probation period",
  probation_salary_range: "Probation salary / stipend",
  work_location: "Work location",
  employment_type: "Employment type",
  package_in_words: "Salary amount in words",
  department: "Department",
  reporting_to: "Reporting manager",
  notice_period: "Notice period"
};

const packageRanges = [{ value: "4-7", label: "₹4–7 LPA" }];

const probationSalaries = ["10000", "12000", "12500", "15000"];
const employmentTypes = ["Full-time", "Part-time", "Contract", "Internship", "Temporary"];
const workLocations = ["Work from home", "Hybrid", "Work from office"];

const commonJobRoles = [
  "Sales Executive",
  "Business Development Executive",
  "Customer Support Executive",
  "HR Executive",
  "HR Recruiter",
  "Marketing Executive",
  "Operations Executive",
  "Relationship Manager",
  "Telecaller",
  "Back Office Executive",
  "Accountant",
  "Data Analyst",
  "Software Developer",
  "Intern"
];

function safeName(value) {
  return String(value || "").trim().replace(/[^\p{L}\p{N}._-]+/gu, "-").replace(/^-+|-+$/g, "");
}

function today() {
  return new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Kolkata" }).format(new Date());
}

async function readApiJson(response, fallback) {
  const body = await response.text();
  let data = null;
  if (body) {
    try { data = JSON.parse(body); } catch { /* A proxy error may return plain text or HTML. */ }
  }
  if (!response.ok) throw new Error(data?.error || `${fallback} (HTTP ${response.status}).`);
  if (data === null) throw new Error(`${fallback} The local API returned an empty response.`);
  return data;
}

function Brand() {
  return (
    <a className="brand" href="/" aria-label="Letter Studio home">
      <span className="brand-mark"><i /><i /></span>
      <span>Letter Studio</span>
    </a>
  );
}

export default function App() {
  const [loaded, setLoaded] = useState(false);
  const [companies, setCompanies] = useState([]);
  const [companySlug, setCompanySlug] = useState("");
  const [jobRole, setJobRole] = useState("");
  const [newRole, setNewRole] = useState("");
  const [showRoleForm, setShowRoleForm] = useState(false);
  const [showCompanyForm, setShowCompanyForm] = useState(false);
  const [companyFormMode, setCompanyFormMode] = useState("add");
  const [newCompanyName, setNewCompanyName] = useState("");
  const [newCompanyTemplate, setNewCompanyTemplate] = useState(null);
  const [templateCompanySlug, setTemplateCompanySlug] = useState("");
  const [replacementTemplate, setReplacementTemplate] = useState(null);
  const [savingCompany, setSavingCompany] = useState(false);
  const [mode, setMode] = useState("single");
  const [candidateName, setCandidateName] = useState("");
  const [clientName, setClientName] = useState("");
  const [excelFile, setExcelFile] = useState(null);
  const [excelDragActive, setExcelDragActive] = useState(false);
  const [packageRange, setPackageRange] = useState("");
  const [packageCustom, setPackageCustom] = useState("");
  const [packageInWords, setPackageInWords] = useState("");
  const [probationMonths, setProbationMonths] = useState("");
  const [probationSalary, setProbationSalary] = useState("");
  const [probationSalaryCustom, setProbationSalaryCustom] = useState("");
  const [workLocation, setWorkLocation] = useState("");
  const [employmentType, setEmploymentType] = useState("");
  const [employmentTypeCustom, setEmploymentTypeCustom] = useState("");
  const [joiningDate, setJoiningDate] = useState("");
  const [department, setDepartment] = useState("");
  const [reportingTo, setReportingTo] = useState("");
  const [noticePeriod, setNoticePeriod] = useState("");
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState(null);

  const company = useMemo(() => companies.find((item) => item.slug === companySlug), [companies, companySlug]);
  const enabled = new Set(company?.enabledFields || []);
  const companyRoles = (company?.roles || []).filter((role) =>
    !commonJobRoles.some((commonRole) => commonRole.toLowerCase() === role.toLowerCase())
  );

  async function loadCompanies() {
    const response = await fetch("/api/companies");
    const data = await readApiJson(response, "Could not load company templates");
    setCompanies(data);
    setLoaded(true);
  }

  function chooseExcelFile(file, input = null) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      if (input) input.value = "";
      setExcelFile(null);
      setError("Choose an .xlsx Excel workbook.");
      return;
    }
    if (file.size > 2 * 1024 * 1024) {
      if (input) input.value = "";
      setExcelFile(null);
      setError("The Excel file must be 2 MB or smaller.");
      return;
    }
    setExcelFile(file);
    setError("");
    setNotice("");
  }

  function dropExcelFile(event) {
    event.preventDefault();
    setExcelDragActive(false);
    chooseExcelFile(event.dataTransfer.files?.[0] || null);
  }

  useEffect(() => {
    loadCompanies().catch((err) => {
      setError(err.message || "Could not load company templates.");
      setLoaded(true);
    });
  }, []);

  async function chooseCompany(slug) {
    setCompanySlug(slug);
    setJobRole("");
    setShowRoleForm(false);
    setNewRole("");
    setPackageRange("");
    setPackageCustom("");
    setPackageInWords("");
    setProbationMonths("");
    setProbationSalary("");
    setProbationSalaryCustom("");
    setWorkLocation("");
    setEmploymentType("");
    setEmploymentTypeCustom("");
    setJoiningDate("");
    setDepartment("");
    setReportingTo("");
    setNoticePeriod("");
    setError("");
    if (!slug) return;
    try {
      const response = await fetch("/api/companies", { credentials: "same-origin" });
      const data = await readApiJson(response, "Could not load company roles");
      setCompanies(data);
    } catch {
      setError("Could not load this company's roles.");
    }
  }

  async function addRole() {
    if (!company || !newRole.trim()) return;
    setError("");
    const role = newRole.trim();
    const existingRole = [...commonJobRoles, ...(company.roles || [])].find(
      (item) => item.toLowerCase() === role.toLowerCase()
    );
    if (existingRole) {
      setJobRole(existingRole);
      setNewRole("");
      setShowRoleForm(false);
      return;
    }
    try {
      const response = await fetch("/api/roles", {
        method: "POST",
        credentials: "same-origin",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ companySlug: company.slug, title: role })
      });
      const data = await readApiJson(response, "Could not save this role");
      setCompanies((items) => items.map((item) => item.slug === company.slug ? { ...item, roles: data.roles } : item));
      setJobRole(role);
      setNewRole("");
      setShowRoleForm(false);
      setNotice("Job role saved for " + company.name + ".");
    } catch (err) {
      setError(err.message);
    }
  }

  async function addCompany() {
    const name = newCompanyName.trim();
    if (!name) return setError("Enter the company name.");
    if (!newCompanyTemplate) return setError("Choose the company's .docx offer-letter template.");

    const payload = new FormData();
    payload.set("companyName", name);
    payload.set("companyTemplate", newCompanyTemplate);
    setError("");
    setNotice("");
    setSavingCompany(true);
    try {
      const response = await fetch("/api/companies", {
        method: "POST",
        body: payload,
        credentials: "same-origin"
      });
      const data = await readApiJson(response, "Could not add this company");
      const addedCompany = data.company;
      setCompanies((items) => [...items, addedCompany].sort((left, right) => left.name.localeCompare(right.name)));
      setCompanySlug(addedCompany.slug);
      setJobRole("");
      setPackageRange("");
      setPackageCustom("");
      setPackageInWords("");
      setProbationMonths("");
      setProbationSalary("");
      setProbationSalaryCustom("");
      setWorkLocation("");
      setEmploymentType("");
      setEmploymentTypeCustom("");
      setJoiningDate("");
      setDepartment("");
      setReportingTo("");
      setNoticePeriod("");
      setShowRoleForm(false);
      setShowCompanyForm(false);
      setNewCompanyName("");
      setNewCompanyTemplate(null);
      setNotice(addedCompany.name + " and its Word template were saved to MySQL.");
    } catch (err) {
      setError(err.message);
    } finally {
      setSavingCompany(false);
    }
  }

  async function replaceCompanyTemplate() {
    const selectedSlug = templateCompanySlug || companySlug || companies[0]?.slug || "";
    const target = companies.find((item) => item.slug === selectedSlug);
    if (!target) return setError("Choose an existing company.");
    if (!replacementTemplate) return setError("Choose the replacement .docx template.");

    const payload = new FormData();
    payload.set("companyTemplate", replacementTemplate);
    setError("");
    setNotice("");
    setSavingCompany(true);
    try {
      const response = await fetch(`/api/companies/${encodeURIComponent(target.slug)}/template`, {
        method: "PUT",
        body: payload,
        credentials: "same-origin"
      });
      const data = await readApiJson(response, "Could not update this company template");
      const updatedCompany = data.company;
      setCompanies((items) => items.map((item) => item.slug === updatedCompany.slug ? updatedCompany : item));
      setCompanySlug(updatedCompany.slug);
      setJobRole("");
      setPackageRange("");
      setPackageCustom("");
      setPackageInWords("");
      setProbationMonths("");
      setProbationSalary("");
      setProbationSalaryCustom("");
      setWorkLocation("");
      setEmploymentType("");
      setEmploymentTypeCustom("");
      setJoiningDate("");
      setDepartment("");
      setReportingTo("");
      setNoticePeriod("");
      setNewRole("");
      setShowRoleForm(false);
      setShowCompanyForm(false);
      setReplacementTemplate(null);
      setNotice(updatedCompany.name + "’s existing Word format was replaced and its detected fields were refreshed.");
    } catch (err) {
      setError(err.message);
    } finally {
      setSavingCompany(false);
    }
  }

  async function generate(event) {
    event.preventDefault();
    setError("");
    setNotice("");
    if (!company) return setError("Choose a company first.");
    if (mode === "single" && !jobRole.trim()) return setError("Choose or add a job role.");
    if (mode === "single" && (!candidateName.trim() || !clientName.trim())) {
      return setError("Enter both candidate and client names.");
    }
    if (mode === "excel" && !excelFile) return setError("Choose an .xlsx file.");

    const payload = new FormData();
    payload.set("companySlug", company.slug);
    payload.set("jobRole", jobRole.trim());
    payload.set("mode", mode);
    payload.set("candidateName", candidateName.trim());
    payload.set("clientName", clientName.trim());
    payload.set("joiningDate", joiningDate);
    payload.set("packageRange", packageCustom.trim() || (packageRange === "custom" ? "" : packageRange));
    payload.set("packageInWords", packageInWords.trim());
    payload.set("probationMonths", probationMonths);
    payload.set("probationSalary", probationSalaryCustom.trim() || (probationSalary === "custom" ? "" : probationSalary));
    payload.set("workLocation", workLocation.trim());
    payload.set("employmentType", employmentTypeCustom.trim() || (employmentType === "custom" ? "" : employmentType));
    payload.set("department", department.trim());
    payload.set("reportingTo", reportingTo.trim());
    payload.set("noticePeriod", noticePeriod.trim());
    if (mode === "excel" && excelFile) payload.set("candidateExcel", excelFile);

    const batchId = crypto.randomUUID();
    payload.set("batchId", batchId);
    setBusy(true);
    setProgress({ phase: "preparing", completed: 0, total: 0 });
    let polling = true;
    const progressTimer = window.setInterval(async () => {
      try {
        const response = await fetch("/api/progress/" + batchId);
        if (response.ok) {
          const current = await response.json();
          if (polling) setProgress(current);
        }
      } catch { /* The generate request will report any server failure. */ }
    }, 1000);
    try {
      const response = await fetch("/api/generate", {
        method: "POST",
        body: payload,
        credentials: "same-origin"
      });
      if (!response.ok) await readApiJson(response, "Could not generate the letters");
      const blob = await response.blob();
      const disposition = response.headers.get("content-disposition") || "";
      const match = disposition.match(/filename="?([^"]+)"?/i);
      const filename = match?.[1] || "offer-letters.zip";
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = filename;
      document.body.appendChild(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
      setNotice("ZIP downloaded: " + filename);
    } catch (err) {
      setError(err.message);
    } finally {
      polling = false;
      window.clearInterval(progressTimer);
      setProgress(null);
      setBusy(false);
    }
  }

  if (!loaded) {
    return <main className="loading-screen"><span className="loading-dot" />Loading Letter Studio</main>;
  }

  const displayFields = [
    ["job_role", "Job role"],
    ["package_range", "Full-time salary range"],
    ["probation_months", "Probation period"],
    ["probation_salary_range", "Probation salary / stipend"],
    ["package_in_words", "Salary amount in words"],
    ["department", "Department"],
    ["reporting_to", "Reporting manager"],
    ["notice_period", "Notice period"],
    ["work_location", "Work location"],
    ["employment_type", "Employment type"],
    ["joining_date", "Joining date"]
  ];

  const companyForm = showCompanyForm && (
    <div className="company-add-panel" role="region" aria-label="Manage company offer templates">
      <div className="company-add-heading">
        <div><strong>Company templates</strong><small>Add a company or replace an existing company’s Word format.</small></div>
        <button className="quiet-button" type="button" onClick={() => setShowCompanyForm(false)}>Cancel</button>
      </div>
      <div className="company-mode-tabs" role="group" aria-label="Company template action">
        <button className={companyFormMode === "add" ? "company-mode-tab active" : "company-mode-tab"} type="button" aria-pressed={companyFormMode === "add"} onClick={() => setCompanyFormMode("add")}>Add a company</button>
        <button className={companyFormMode === "update" ? "company-mode-tab active" : "company-mode-tab"} type="button" disabled={!companies.length} aria-pressed={companyFormMode === "update"} onClick={() => setCompanyFormMode("update")}>Update existing format</button>
      </div>
      {companyFormMode === "add" ? (
        <>
          <div className="company-add-grid">
            <div className="field">
              <label htmlFor="new-company-name">Company name</label>
              <input
                id="new-company-name"
                value={newCompanyName}
                onChange={(event) => setNewCompanyName(event.target.value)}
                maxLength={180}
                placeholder="Enter company name"
                autoComplete="organization"
              />
            </div>
            <div className="field">
              <label htmlFor="new-company-template">Offer-letter template</label>
              <input
                id="new-company-template"
                key={newCompanyTemplate?.name || "empty-template"}
                type="file"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                onChange={(event) => setNewCompanyTemplate(event.target.files?.[0] || null)}
                aria-describedby="company-template-hint"
              />
            </div>
          </div>
          <p className="company-template-hint" id="company-template-hint">
            DOCX must contain a candidate-name placeholder and a job-role placeholder. It accepts tags such as <code>[CANDIDATE_NAME]</code> and <code>[ROLE]</code>.
          </p>
          <button className="button button-small" type="button" disabled={savingCompany} onClick={addCompany}>
            {savingCompany ? "Saving template…" : "Save company and template"}
          </button>
        </>
      ) : (
        <>
          <div className="company-add-grid">
            <div className="field">
              <label htmlFor="update-company-template-company">Existing company</label>
              <select
                id="update-company-template-company"
                value={templateCompanySlug || companySlug || companies[0]?.slug || ""}
                onChange={(event) => setTemplateCompanySlug(event.target.value)}
                required
              >
                {companies.map((item) => <option key={item.slug} value={item.slug}>{item.name}</option>)}
              </select>
            </div>
            <div className="field">
              <label htmlFor="replacement-company-template">Replacement Word template</label>
              <input
                id="replacement-company-template"
                key={replacementTemplate?.name || "empty-replacement-template"}
                type="file"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                onChange={(event) => setReplacementTemplate(event.target.files?.[0] || null)}
              />
            </div>
          </div>
          <p className="company-template-hint">The selected company keeps its name and job roles. Supported form fields are refreshed from the uploaded template and saved in MySQL.</p>
          <button className="button button-small" type="button" disabled={savingCompany} onClick={replaceCompanyTemplate}>
            {savingCompany ? "Updating format…" : "Replace existing format"}
          </button>
        </>
      )}
    </div>
  );

  return (
    <div className="app-shell">
      <a className="skip-link" href="#main-content">Skip to main content</a>
      <aside className="rail">
        <Brand />
        <div className="rail-rule" />
        <p className="rail-label">Workspace</p>
        <a className="rail-link active" href="#"><span className="rail-icon">＋</span><span>Generate letters</span></a>
        <div className="rail-bottom">
          <span className="secure-dot" />
          <div><strong>Offer workspace</strong><small>Templates stored in MySQL</small></div>
        </div>
      </aside>

      <main className="main-area" id="main-content">
        <header className="topbar">
          <div className="crumb">Offer operations <span>/</span> New batch</div>
        </header>
        <div className="page-content">
          <section className="page-heading">
            <div>
              <p className="eyebrow">Offer letter generator</p>
              <h1>Make the right letter<br />for every candidate.</h1>
              <p className="intro">Choose the company’s own template, set the role and terms, then create one PDF per candidate.</p>
            </div>
            <div className="heading-note">
              <span className="note-glyph">↳</span>
              <p>One company.<br />One matching format.</p>
            </div>
          </section>

          {error && <div className="error-banner" role="alert">{error}</div>}
          {notice && <div className="notice-banner" role="status">{notice}</div>}

          {companies.length === 0 ? (
            <section className="empty-state">
              <h2>No company templates found</h2>
              <p>Add a company and upload its Word offer-letter template.</p>
              <button className="button button-primary" type="button" onClick={() => setShowCompanyForm(true)}>＋ Add company</button>
              {companyForm}
            </section>
          ) : (
            <form className="workspace-grid" onSubmit={generate}>
              <div className="form-column">
                <section className="form-section">
                  <div className="section-heading">
                    <div><p className="section-kicker">Offer setup</p><h2>Company and role</h2></div>
                    <span className="section-mark">A</span>
                  </div>
                  <div className="field">
                    <div className="label-line">
                      <label htmlFor="company">Company name</label>
                      <button className="inline-action" type="button" onClick={() => setShowCompanyForm((value) => !value)}>＋ Add company</button>
                    </div>
                    <select id="company" value={companySlug} onChange={(event) => chooseCompany(event.target.value)} required>
                      <option value="">Choose a company</option>
                      {companies.map((item) => <option key={item.slug} value={item.slug}>{item.name}</option>)}
                    </select>
                    <small className="field-note">The selected company loads its own offer-letter template.</small>
                    {companyForm}
                  </div>
                  <div className="field">
                    <div className="label-line">
                      <label htmlFor="job-role">Job role</label>
                      <button className="inline-action" type="button" disabled={!company} onClick={() => setShowRoleForm((value) => !value)}>＋ Add job role</button>
                    </div>
                    <select
                      id="job-role"
                      value={jobRole}
                      onChange={(event) => setJobRole(event.target.value)}
                      required={mode === "single"}
                      disabled={!company}
                    >
                      <option value="">{company ? "Choose a job role" : "Choose a company first"}</option>
                      <optgroup label="Common roles">
                        {commonJobRoles.map((role) => <option key={role} value={role}>{role}</option>)}
                      </optgroup>
                      {companyRoles.length > 0 && (
                        <optgroup label={company.name + " roles"}>
                          {companyRoles.map((role) => <option key={role} value={role}>{role}</option>)}
                        </optgroup>
                      )}
                    </select>
                    {company && (
                      <small className="field-note">Use a common role or add one. In Excel batches, a <code>Job_Role</code> column overrides this role per row; without it, this selected role is used for everyone.</small>
                    )}
                    {showRoleForm && (
                      <div className="add-role-row">
                        <input value={newRole} onChange={(event) => setNewRole(event.target.value)} placeholder="New role name" aria-label="New job role name" />
                        <button className="button button-small" type="button" onClick={addRole}>Save role</button>
                        <button className="quiet-button" type="button" onClick={() => setShowRoleForm(false)}>Cancel</button>
                      </div>
                    )}
                  </div>
                  <div className="template-line">
                    <span className="template-icon">DOCX</span>
                    <div>
                      <strong>{company ? company.template : "Select a company to load its template"}</strong>
                      <small>{company ? company.name : "Company-specific layout"}</small>
                    </div>
                    <span className={company ? "template-state ready" : "template-state"}>{company ? "Linked" : "Waiting"}</span>
                  </div>
                </section>

                <section className="form-section">
                  <div className="section-heading">
                    <div><p className="section-kicker">Terms</p><h2>Terms, location and joining</h2></div>
                    <span className="section-mark">B</span>
                  </div>
                  {!company && <p className="helper-banner">Choose a company to see the fields supported by its letter.</p>}
                  {company && (
                    <>
                      <div className="field">
                        <label htmlFor="package-range">Full-time salary range <span className="unit">LPA</span></label>
                        <div className="choice-row">
                          <select
                            id="package-range"
                            value={packageRange}
                            onChange={(event) => {
                              setPackageRange(event.target.value);
                              if (event.target.value !== "custom") setPackageCustom("");
                            }}
                            required={enabled.has("package_range") && !packageCustom.trim()}
                          >
                            <option value="">Choose a salary range</option>
                            {packageRanges.map((range) => <option key={range.value} value={range.value}>{range.label}</option>)}
                            <option value="custom">Custom entry</option>
                          </select>
                          <input
                            type="text"
                            aria-label="Custom full-time salary range in LPA"
                            placeholder="Or enter a custom range"
                            value={packageCustom}
                            onChange={(event) => {
                              setPackageCustom(event.target.value);
                              setPackageRange(event.target.value ? "custom" : "");
                            }}
                            required={enabled.has("package_range") && packageRange === "custom" && !packageCustom.trim()}
                          />
                        </div>
                        {enabled.has("package_range")
                          ? <small className="field-note">Preset: ₹4–7 LPA. Use the box beside it for another range.</small>
                          : <small className="field-note unsupported">This company’s template does not currently have a full-time salary placeholder.</small>}
                      </div>

                      {enabled.has("package_in_words") && (
                        <div className="field field-spaced">
                          <label htmlFor="package-in-words">Salary amount in words</label>
                          <input id="package-in-words" value={packageInWords} onChange={(event) => setPackageInWords(event.target.value)} placeholder="e.g. Four to seven lakhs per annum" required />
                        </div>
                      )}

                      <div className="field field-spaced">
                        <label htmlFor="probation-months">Probation period</label>
                        <div className="suffix-input">
                          <input
                            id="probation-months"
                            type="number"
                            min="1"
                            max="36"
                            value={probationMonths}
                            onChange={(event) => setProbationMonths(event.target.value)}
                            placeholder="Enter months, e.g. 3"
                            required={enabled.has("probation_months")}
                          />
                          <span>months</span>
                        </div>
                        {!enabled.has("probation_months") && (
                          <small className="field-note unsupported">This company’s template does not currently have a probation-period placeholder.</small>
                        )}
                      </div>

                      <div className="field">
                        <label htmlFor="probation-salary">Probation salary / stipend <span className="unit">₹ per month</span></label>
                        <div className="choice-row">
                          <select
                            id="probation-salary"
                            value={probationSalary}
                            onChange={(event) => {
                              setProbationSalary(event.target.value);
                              if (event.target.value !== "custom") setProbationSalaryCustom("");
                            }}
                            required={enabled.has("probation_salary_range") && !probationSalaryCustom.trim()}
                          >
                            <option value="">Choose an amount</option>
                            {probationSalaries.map((amount) => (
                              <option key={amount} value={amount}>₹{Number(amount).toLocaleString("en-IN")}</option>
                            ))}
                            <option value="custom">Custom entry</option>
                          </select>
                          <input
                            type="number"
                            min="0"
                            step="1"
                            aria-label="Custom probation salary per month in rupees"
                            placeholder="Or enter a custom amount"
                            value={probationSalaryCustom}
                            onChange={(event) => {
                              setProbationSalaryCustom(event.target.value);
                              setProbationSalary(event.target.value ? "custom" : "");
                            }}
                            required={enabled.has("probation_salary_range") && probationSalary === "custom" && !probationSalaryCustom.trim()}
                          />
                        </div>
                        {!enabled.has("probation_salary_range") && (
                          <small className="field-note unsupported">This company’s template does not currently have a probation-salary placeholder.</small>
                        )}
                      </div>
                      <div className="field">
                        <label htmlFor="work-location">Work location</label>
                        <select
                          id="work-location"
                          value={workLocation}
                          onChange={(event) => setWorkLocation(event.target.value)}
                          required={enabled.has("work_location")}
                          disabled={!enabled.has("work_location")}
                        >
                          <option value="">Choose a work location</option>
                          {workLocations.map((location) => <option key={location} value={location}>{location}</option>)}
                        </select>
                        {!enabled.has("work_location") && (
                          <small className="field-note unsupported">This company’s template does not currently have a work-location placeholder.</small>
                        )}
                      </div>
                      <div className="field">
                        <label htmlFor="employment-type">Employment type</label>
                        <div className="choice-row">
                          <select
                            id="employment-type"
                            value={employmentType}
                            onChange={(event) => {
                              setEmploymentType(event.target.value);
                              if (event.target.value !== "custom") setEmploymentTypeCustom("");
                            }}
                            required={enabled.has("employment_type") && !employmentTypeCustom.trim()}
                            disabled={!enabled.has("employment_type")}
                          >
                            <option value="">Choose employment type</option>
                            {employmentTypes.map((type) => <option key={type} value={type}>{type}</option>)}
                            <option value="custom">Custom entry</option>
                          </select>
                          <input
                            type="text"
                            aria-label="Custom employment type"
                            placeholder="Or enter a custom type"
                            value={employmentTypeCustom}
                            onChange={(event) => {
                              setEmploymentTypeCustom(event.target.value);
                              setEmploymentType(event.target.value ? "custom" : "");
                            }}
                            required={enabled.has("employment_type") && employmentType === "custom" && !employmentTypeCustom.trim()}
                            disabled={!enabled.has("employment_type")}
                          />
                        </div>
                        {!enabled.has("employment_type") && (
                          <small className="field-note unsupported">This company’s template does not currently have an employment-type placeholder.</small>
                        )}
                      </div>
                      {enabled.has("joining_date") && (
                        <div className="field field-spaced">
                          <label htmlFor="joining-date">Joining date</label>
                          <input id="joining-date" type="date" value={joiningDate} onChange={(event) => setJoiningDate(event.target.value)} />
                        </div>
                      )}
                      {enabled.has("department") && (
                        <div className="field field-spaced">
                          <label htmlFor="department">Department</label>
                          <input id="department" value={department} onChange={(event) => setDepartment(event.target.value)} placeholder="Enter department" required />
                        </div>
                      )}
                      {enabled.has("reporting_to") && (
                        <div className="field field-spaced">
                          <label htmlFor="reporting-to">Reporting manager</label>
                          <input id="reporting-to" value={reportingTo} onChange={(event) => setReportingTo(event.target.value)} placeholder="Name and designation" required />
                        </div>
                      )}
                      {enabled.has("notice_period") && (
                        <div className="field field-spaced">
                          <label htmlFor="notice-period">Notice period <span className="unit">days</span></label>
                          <input id="notice-period" type="number" min="1" value={noticePeriod} onChange={(event) => setNoticePeriod(event.target.value)} placeholder="e.g. 30" required />
                        </div>
                      )}
                      <p className="section-footnote">The form shows terms used by this company’s template.</p>
                    </>
                  )}
                </section>

                <section className="form-section candidate-section">
                  <div className="section-heading">
                    <div><p className="section-kicker">Candidates</p><h2>Who is receiving a letter?</h2></div>
                    <span className="section-mark">C</span>
                  </div>
                  <div className="mode-switch" role="group" aria-label="Candidate entry method">
                    <button type="button" className={mode === "single" ? "mode-option selected" : "mode-option"} onClick={() => setMode("single")} aria-pressed={mode === "single"}>One candidate</button>
                    <button type="button" className={mode === "excel" ? "mode-option selected" : "mode-option"} onClick={() => setMode("excel")} aria-pressed={mode === "excel"}>Excel batch</button>
                  </div>
                  {mode === "single" ? (
                    <div className="candidate-fields">
                      <div className="field">
                        <label htmlFor="candidate-name">Candidate name</label>
                        <input id="candidate-name" value={candidateName} onChange={(event) => setCandidateName(event.target.value)} placeholder="Enter the name for the offer letter" required />
                      </div>
                      <div className="field">
                        <label htmlFor="client-name">Client name</label>
                        <input id="client-name" value={clientName} onChange={(event) => setClientName(event.target.value)} placeholder="Client or placement partner" required />
                      </div>
                    </div>
                  ) : (
                    <div className="candidate-fields">
                      <label
                        className={excelDragActive ? "upload-zone is-dragging" : "upload-zone"}
                        htmlFor="candidate-excel"
                        onDragEnter={(event) => { event.preventDefault(); setExcelDragActive(true); }}
                        onDragOver={(event) => { event.preventDefault(); event.dataTransfer.dropEffect = "copy"; setExcelDragActive(true); }}
                        onDragLeave={(event) => {
                          if (!event.currentTarget.contains(event.relatedTarget)) setExcelDragActive(false);
                        }}
                        onDrop={dropExcelFile}
                      >
                        <span className="upload-symbol">↑</span>
                        <span><strong>{excelFile ? excelFile.name : "Drop your Excel file here or choose one"}</strong><small>.xlsx with Name, Candidate_Name, or Candidate; Client_Name; optional Job_Role column · no candidate-count cap · up to 2 MB</small></span>
                        <input id="candidate-excel" type="file" accept=".xlsx" onChange={(event) => chooseExcelFile(event.target.files?.[0] || null, event.target)} required />
                      </label>
                      <p className="upload-hint">Each row creates one offer letter. Keep one client name in the batch.</p>
                    </div>
                  )}
                </section>

                <div className="submit-row">
                  <div className="submit-note"><span className="secure-dot" />Review the company format and terms before generating.</div>
                  <button className="button button-primary generate-button" type="submit" disabled={busy || !company}>
                    {busy ? "Preparing PDFs…" : "Generate PDFs and ZIP"} <span>↗</span>
                  </button>
                </div>
                {busy && (
                  <div className="generation-status" role="status">
                    {progress?.phase === "converting"
                      ? `Converting PDFs: ${progress.completed} of ${progress.total}`
                      : progress?.phase === "archiving"
                        ? "Packing PDFs into ZIP…"
                      : progress?.phase === "queued"
                        ? "Waiting for another batch to finish…"
                        : progress?.total
                          ? `Preparing letters: ${progress.completed} of ${progress.total}`
                          : "Preparing candidate letters…"}
                    {progress?.phase === "converting" && progress.total > 0 && (
                      <div className="progress-track" aria-hidden="true">
                        <span style={{ width: `${Math.min(100, Math.round((progress.completed / progress.total) * 100))}%` }} />
                      </div>
                    )}
                  </div>
                )}
              </div>

              <aside className="summary-column">
                <section className="summary-panel">
                  <div className="summary-top">
                    <div><p className="section-kicker">Template check</p><h2>{company?.name || "No company selected"}</h2></div>
                    <span className="paper-stack"><i /><i /><i /></span>
                  </div>
                  <p className="summary-copy">
                    {company ? "This profile is linked to its own Word template. Fields below are configured for that letter." : "Choose a company to see which details its letter can use."}
                  </p>
                  <div className="coverage-list">
                    {company ? (
                      <>
                        <div className="coverage-title">Fields in this template</div>
                        {displayFields.map(([key, label]) => (
                          <div className="coverage-row" key={key}>
                            <span className={enabled.has(key) ? "coverage-check on" : "coverage-check"}>{enabled.has(key) ? "✓" : "—"}</span>
                            <span>{label}</span>
                          </div>
                        ))}
                      </>
                    ) : <div className="coverage-empty">Template fields will appear here.</div>}
                  </div>
                  <div className="summary-rule" />
                  <div className="output-preview">
                    <p className="section-kicker">Your download</p>
                    <div className="output-row"><span>PDFs</span><strong>One per candidate</strong></div>
                    <div className="output-row"><span>ZIP name</span><strong>{company ? safeName(company.name) : "Company"}-{safeName(clientName || "Client")}-{today()}.zip</strong></div>
                  </div>
                </section>
                <div className="privacy-note">
                  <span className="lock-mark">⌑</span>
                  <p><strong>Candidate details are sensitive.</strong><br />Use this workspace on a trusted device.</p>
                </div>
              </aside>
            </form>
          )}
        </div>
      </main>
    </div>
  );
}
