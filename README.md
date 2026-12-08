# Offer Letter Studio

Starter web app for generating company-specific offer letters from the nine supplied Word templates.

## Stack and why

- React: company, role, compensation, joining-date, and candidate-entry form.
- Node.js with Express: local APIs for role saving, Excel validation, document generation, and downloads.
- MySQL with mysql2: stores company profiles, uploaded company DOCX templates, and job roles.
- PizZip and xmldom: read the first worksheet from a bounded `.xlsx` archive without ExcelJS's older nested ZIP dependencies.
- Docxtemplater and PizZip: fills Word placeholders while keeping the supplied DOCX layout.
- LibreOffice or Microsoft Word: converts filled DOCX files to PDF. On local Windows runs without LibreOffice, Word exports each memory-safe batch as one PDF, then the app splits it into one PDF per candidate.
- Node worker threads: prepare local candidate DOCX files in parallel. `pdf-lib` splits the local batch PDF back into separate candidate files.
- Archiver: creates the final ZIP from the generated PDFs.

The nine supplied company profiles are seeded from server/data/company-profiles.json and their DOCX files live in media/company_templates. Companies added in the UI and their DOCX templates are stored in MySQL. Common roles are built into the dropdown; company-specific roles are stored in MySQL.

## Setup on Windows

1. Install Node.js 20 or later and MySQL 8 or later. Install LibreOffice, or use a Windows machine with Microsoft Word installed.
2. In MySQL, create the app database:

       CREATE DATABASE offer_letters CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;

3. Open PowerShell in this project folder and install packages:

       Copy-Item .env.example .env
       notepad .env
       npm install

4. In .env, replace the example values:

   - DB_HOST, DB_PORT, DB_USER, DB_PASSWORD, DB_NAME: MySQL connection details.
   - PORT: backend port; 4000 is the local default.
   - LIBREOFFICE_PATH: full path to soffice.exe if LibreOffice is installed but not on PATH. It may be left as-is when using the Word fallback on Windows.

5. Start the React UI and Node API:

       npm run dev

6. Open http://127.0.0.1:5173. The app opens directly without a login screen.

The app has no login screen. Company and role changes are public and rate-limited, so anyone with the service URL can add them.

Never share or commit the real .env file. The project ignores it; share .env.example instead.

## Deploy on Render

This project includes a Render Blueprint (`render.yaml`) and a Dockerfile for the app. The Blueprint creates:

- A Node.js web service with the React app and LibreOffice PDF conversion.
- A secure TLS connection to an external MySQL database such as Aiven.
- Prompts for database environment values rather than storing credentials in the repository.

To deploy it:

1. Put this project in a GitHub repository. Do not upload `.env` or `node_modules`; `.gitignore` excludes them.
2. In Render, choose **New → Blueprint**, connect the GitHub repository, and select `render.yaml`.
3. Enter the Aiven host, port, username, password, database name, and CA certificate content when Render requests the `DB_*` values. Use Aiven's SSL CA certificate for `DB_SSL_CA`.
4. Review the app service and Singapore region, then apply the Blueprint. Render builds and starts the web app.
5. Open the `offer-letter-studio` web service URL and try a one-candidate Excel file first. New commits to the connected branch deploy automatically.

The Blueprint uses Render's **Free** web service and can sleep when idle. On Render, PDF conversion uses one LibreOffice process at a time and up to 30 documents per process to keep memory use lower. Local Windows runs with Word default to one or two conversion workers based on free memory. `LOCAL_PDF_WORKERS` can override that choice from 1 to 4, but higher values use more RAM and may slow down low-memory PCs. Your Aiven MySQL charges are separate. See [Render's free service limits](https://render.com/docs/free).

Generated ZIPs are temporary and downloaded in the request. Company and role changes and letter generation are all publicly reachable and rate-limited per IP. Anyone with the URL can add company profiles or roles, or generate letters. Keep `.env` and the Aiven password out of GitHub.

## Excel format

The first worksheet needs these headers (spaces and underscores are both accepted):

- Candidate_Name or Candidate
- Client_Name or Client

Each row creates one candidate letter. Keep one client name per upload because the ZIP filename includes one client. There is no candidate-count cap: rows are processed in groups of 30. To protect the free service, uploads are limited to 2 MB and workbooks to 5 MB of uncompressed archive data and 100 entries; split a workbook if it exceeds those file limits.

## Company profiles and templates

The dropdown uses the company name found inside each offer letter, not the document filename. This includes two separate TCB-named documents: The Capital Box and Vajrasec Technologies.

The app maps these existing placeholders automatically:

| Placeholder in Word file | Value |
|---|---|
| [CANDIDATE_NAME] | Candidate name from the form or Excel |
| [ROLE] | Selected or newly added job role |
| [Current_date] | Current date in India |
| [Date_of_joining] | Joining date |
| [Package] | Entered package range |
| [Stipend] | Entered monthly salary or stipend range |
| [Work_location] | Selected work arrangement |
| [Employment_type] | Selected employment type |

It also converts existing probation-duration text and monthly stipend amounts to dynamic fields when they appear in a probation or stipend paragraph. The app checks that each enabled form field exists in the selected company's template before producing the ZIP. If the check fails, add the standard placeholder to that DOCX and replace that company's file in media/company_templates.

Supported standard placeholders are:

    {candidate_name}
    {job_role}
    {joining_date}
    {package_range}
    {probation_months}
    {probation_salary_range}
    {work_location}
    {employment_type}

Visible fields are detected from each DOCX's placeholders. The nine supplied templates do not currently contain `[Work_location]` or `[Employment_type]`; those inputs are disabled for them until their Word documents are updated. Newly added templates can use these placeholders directly. The supplied templates also differ in their salary and probation terms, so each company only shows fields its letter supports.

## Output names

- PDF: CandidateName_CompanyName_OfferLetter.pdf
- ZIP: CompanyProfile-ClientName-YYYY-MM-DD.zip

Generated files are temporary and removed after the download finishes. Candidate names and compensation details are sensitive; use this app on a trusted device and keep MySQL accessible only to the app.
