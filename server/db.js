import mysql from "mysql2/promise";
import { readFileSync } from "node:fs";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const sslCa = process.env.DB_SSL_CA ||
  (process.env.DB_SSL_CA_PATH ? readFileSync(process.env.DB_SSL_CA_PATH, "utf8") : undefined);

const pool = mysql.createPool({
  host: process.env.DB_HOST || "127.0.0.1",
  port: Number(process.env.DB_PORT || 3306),
  user: process.env.DB_USER || "root",
  password: process.env.DB_PASSWORD || "",
  database: process.env.DB_NAME || "offer_letters",
  waitForConnections: true,
  connectionLimit: 10,
  charset: "utf8mb4",
  ...(sslCa ? { ssl: { ca: sslCa, rejectUnauthorized: true } } : {}),
  // This instance is bound to 127.0.0.1 for local development.
  allowPublicKeyRetrieval: process.env.DB_HOST === "127.0.0.1"
});

export async function initializeDatabase() {
  await pool.query(
    "CREATE TABLE IF NOT EXISTS company_profiles (" +
      "slug VARCHAR(120) NOT NULL PRIMARY KEY, " +
      "name VARCHAR(180) NOT NULL, " +
      "template_file VARCHAR(255) NOT NULL, " +
      "enabled_fields JSON NOT NULL, " +
      "active BOOLEAN NOT NULL DEFAULT TRUE, " +
      "created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP" +
    ") CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
  );
  await pool.query(
    "CREATE TABLE IF NOT EXISTS job_roles (" +
      "id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT PRIMARY KEY, " +
      "company_slug VARCHAR(120) NOT NULL, " +
      "title VARCHAR(160) NOT NULL, " +
      "created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP, " +
      "UNIQUE KEY unique_company_role (company_slug, title), " +
      "CONSTRAINT fk_job_role_company FOREIGN KEY (company_slug) " +
      "REFERENCES company_profiles(slug) ON DELETE CASCADE" +
    ") CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
  );
  await pool.query(
    "CREATE TABLE IF NOT EXISTS company_templates (" +
      "company_slug VARCHAR(120) NOT NULL PRIMARY KEY, " +
      "file_name VARCHAR(255) NOT NULL, " +
      "template_data MEDIUMBLOB NOT NULL, " +
      "created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP, " +
      "CONSTRAINT fk_company_template_profile FOREIGN KEY (company_slug) " +
      "REFERENCES company_profiles(slug) ON DELETE CASCADE" +
    ") CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
  );
  const here = path.dirname(fileURLToPath(import.meta.url));
  const profilesPath = path.join(here, "data", "company-profiles.json");
  const profiles = JSON.parse(await fs.readFile(profilesPath, "utf8"));
  for (const profile of profiles) {
    await pool.execute(
      "INSERT INTO company_profiles (slug, name, template_file, enabled_fields, active) " +
        "VALUES (?, ?, ?, ?, TRUE) " +
        "ON DUPLICATE KEY UPDATE name = VALUES(name), active = TRUE",
      [profile.slug, profile.name, profile.template, JSON.stringify(profile.enabledFields || [])]
    );
  }
}

function parseFields(value) {
  if (Array.isArray(value)) return value;
  if (typeof value === "string") {
    try {
      return JSON.parse(value);
    } catch {
      return [];
    }
  }
  return [];
}

function mapProfile(row) {
  return {
    slug: row.slug,
    name: row.name,
    template: row.template_file,
    enabledFields: parseFields(row.enabled_fields)
  };
}

export async function getCompanies() {
  const [rows] = await pool.query(
    "SELECT slug, name, template_file, enabled_fields FROM company_profiles WHERE active = TRUE ORDER BY name"
  );
  return rows.map(mapProfile);
}

export async function getCompany(companySlug) {
  const [rows] = await pool.execute(
    "SELECT slug, name, template_file, enabled_fields FROM company_profiles WHERE slug = ? AND active = TRUE LIMIT 1",
    [companySlug]
  );
  return rows.length ? mapProfile(rows[0]) : null;
}

export async function getCompanyTemplateBuffer(companySlug) {
  const [rows] = await pool.execute(
    "SELECT template_data FROM company_templates WHERE company_slug = ? LIMIT 1",
    [companySlug]
  );
  return rows.length ? rows[0].template_data : null;
}

export async function createCompanyWithTemplate({ slug, name, templateFile, templateBuffer, enabledFields }) {
  const connection = await pool.getConnection();
  try {
    await connection.beginTransaction();
    const [existing] = await connection.execute(
      "SELECT slug FROM company_profiles WHERE slug = ? OR name = ? LIMIT 1 FOR UPDATE",
      [slug, name]
    );
    if (existing.length) {
      const error = new Error("A company with this name already exists.");
      error.code = "COMPANY_EXISTS";
      throw error;
    }
    await connection.execute(
      "INSERT INTO company_profiles (slug, name, template_file, enabled_fields, active) VALUES (?, ?, ?, ?, TRUE)",
      [slug, name, templateFile, JSON.stringify(enabledFields)]
    );
    await connection.execute(
      "INSERT INTO company_templates (company_slug, file_name, template_data) VALUES (?, ?, ?)",
      [slug, templateFile, templateBuffer]
    );
    await connection.commit();
    return { slug, name, template: templateFile, enabledFields };
  } catch (error) {
    await connection.rollback();
    throw error;
  } finally {
    connection.release();
  }
}

export async function updateCompanyTemplate({ slug, templateFile, templateBuffer, enabledFields }) {
  const connection = await pool.getConnection();
  try {
    await connection.beginTransaction();
    const [profiles] = await connection.execute(
      "SELECT slug, name FROM company_profiles WHERE slug = ? AND active = TRUE LIMIT 1 FOR UPDATE",
      [slug]
    );
    if (!profiles.length) {
      const error = new Error("Choose an existing company before replacing its template.");
      error.code = "COMPANY_NOT_FOUND";
      throw error;
    }
    await connection.execute(
      "UPDATE company_profiles SET template_file = ?, enabled_fields = ? WHERE slug = ?",
      [templateFile, JSON.stringify(enabledFields), slug]
    );
    await connection.execute(
      "INSERT INTO company_templates (company_slug, file_name, template_data) VALUES (?, ?, ?) " +
        "ON DUPLICATE KEY UPDATE file_name = VALUES(file_name), template_data = VALUES(template_data)",
      [slug, templateFile, templateBuffer]
    );
    await connection.commit();
    return { slug: profiles[0].slug, name: profiles[0].name, template: templateFile, enabledFields };
  } catch (error) {
    await connection.rollback();
    throw error;
  } finally {
    connection.release();
  }
}

export async function getRoles(companySlug) {
  const [rows] = await pool.execute(
    "SELECT title FROM job_roles WHERE company_slug = ? ORDER BY title",
    [companySlug]
  );
  return rows.map((row) => row.title);
}

export async function saveRole(companySlug, title) {
  await pool.execute(
    "INSERT IGNORE INTO job_roles (company_slug, title) VALUES (?, ?)",
    [companySlug, title]
  );
  return getRoles(companySlug);
}
