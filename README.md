# Offer Letter Studio

Starter web app for generating company-specific offer letters from the nine supplied Word templates.

## Stack and why

- React: company, role, compensation, joining-date, and candidate-entry form.
- Node.js with Express: local APIs for role saving, Excel validation, document generation, and downloads.
- MySQL with mysql2: stores job roles against their company profile.
- ExcelJS: reads the first worksheet and checks candidate and client name columns.
- Docxtemplater and PizZip: fills Word placeholders while keeping the supplied DOCX layout.
- LibreOffice: converts the filled DOCX file to PDF without opening a desktop window; on Windows, installed Microsoft Word is used as a fallback.
- Archiver: creates the final ZIP from the generated PDFs.

The initial company-to-template mapping lives in server/data/company-profiles.json and is loaded into MySQL at startup. The supplied DOCX files are in media/company_templates. The job-role dropdown includes common roles; roles added for a company are stored in MySQL.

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

The no-login version is intended for trusted users. In local development the UI and API bind to 127.0.0.1; the Render deployment binds publicly and has no login screen.

Never share or commit the real .env file. The project ignores it; share .env.example instead.

## Deploy on Render

This project includes a Render Blueprint (`render.yaml`) and Dockerfiles for the app and MySQL. The Blueprint creates:

- A Node.js web service with the React app and LibreOffice PDF conversion.
- A private MySQL 8.0 service with a persistent 10 GB disk.
- Automatically generated MySQL passwords wired to the app over Render's private network.

To deploy it:

1. Put this project in a GitHub repository. Do not upload `.env` or `node_modules`; `.gitignore` excludes them.
2. In Render, choose **New → Blueprint**, connect the GitHub repository, and select `render.yaml`.
3. Review the two services and their Singapore region, then apply the Blueprint. Render builds and starts MySQL and the app. The app waits and retries while MySQL starts.
4. Open the `offer-letter-studio` web service URL and try a one-candidate Excel file first. New commits to the connected branch deploy automatically.

The Blueprint uses a 1 CPU / 2 GB app service for document conversion and a 0.5 CPU / 512 MB MySQL service. At the currently published rates, that is approximately **US$34.50 per month**: $25 for the app, $7 for MySQL, and $2.50 for the 10 GB disk, before any additional usage or taxes. Render bills paid services while they are running. See [Render pricing](https://render.com/pricing) and [Render MySQL hosting](https://render.com/hosting/mysql) for current prices.

Generated ZIPs are temporary and downloaded in the request. The MySQL disk persists job roles. Because the app has no login screen, anyone who gets the public Render URL can generate letters and add job roles. The local `.env` file is not used by the Blueprint; Render generates the database passwords and passes them to the app as runtime environment variables.

## Excel format

The first worksheet needs these headers (spaces and underscores are both accepted):

- Candidate_Name or Candidate
- Client_Name or Client

Each row creates one candidate letter. Keep one client name per upload because the ZIP filename includes one client. The current upload limit is 500 candidates and 10 MB.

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

It also converts existing probation-duration text and monthly stipend amounts to dynamic fields when they appear in a probation or stipend paragraph. The app checks that each enabled form field exists in the selected company's template before producing the ZIP. If the check fails, add the standard placeholder to that DOCX and replace that company's file in media/company_templates.

Supported standard placeholders are:

    {candidate_name}
    {job_role}
    {joining_date}
    {package_range}
    {probation_months}
    {probation_salary_range}

The visible compensation fields are configured per company in server/data/company-profiles.json because the supplied templates do not all use the same terms. For example, the Vajrasec document uses a stipend and does not contain a joining-date field. Edit this file and add the matching DOCX to media/company_templates to register another company profile; restart the server to sync the mapping into MySQL.

## Output names

- PDF: CandidateName_CompanyName_OfferLetter.pdf
- ZIP: CompanyProfile-ClientName-YYYY-MM-DD.zip

Generated files are temporary and removed after the download finishes. Candidate names and compensation details are sensitive; use this app on a trusted device and keep MySQL accessible only to the app.
