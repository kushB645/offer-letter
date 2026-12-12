import fs from "node:fs/promises";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import Docxtemplater from "docxtemplater";
import PizZip from "pizzip";

const tokenFields = new Map([
  ["candidate name", "candidate_name"],
  ["candidate full name", "candidate_name"],
  ["candidate first name", "candidate_first_name"],
  ["role", "job_role"],
  ["designation", "job_role"],
  ["designation / job title", "job_role"],
  ["current date", "current_date"],
  ["date of joining", "joining_date"],
  ["dd / mm / yyyy", "joining_date"],
  ["package", "package_range"],
  ["_______", "package_range"],
  ["in words", "package_in_words"],
  ["stipend", "probation_salary_range"],
  ["work location", "work_location"],
  ["location", "work_location"],
  ["bangalore / client site / hybrid", "work_location"],
  ["employment type", "employment_type"],
  ["department", "department"],
  ["manager name & designation", "reporting_to"],
  ["30 / 60", "notice_period"]
]);

const durationPattern = /\b(?:\d+\s*\(\s*three\s*\)\s*months|three\s*\(\s*\d+\s*\)\s*months|three\s+months|\d+\s+months|three\s+month)\b/gi;
const amountPattern = /(₹\s*)?\d[\d,]*(?:\/-)?(?=\s*(?:per month|\/month))/gi;
const tokenPattern = /\[([^\[\]]+)\]/g;

function fieldForToken(value) {
  const trimmed = String(value || "").trim();
  if (/^_+$/.test(trimmed)) return "package_range";
  const normalized = trimmed
    .toLowerCase()
    .replace(/[_\s-]+/g, " ")
    .replace(/\s*\/\s*/g, " / ")
    .replace(/\s*&\s*/g, " & ");
  return tokenFields.get(normalized);
}

function textNodes(paragraph) {
  const all = paragraph.getElementsByTagName("w:t");
  return Array.from({ length: all.length }, (_, index) => all.item(index));
}

function replaceMatches(nodes, pattern, makeReplacement) {
  pattern.lastIndex = 0;
  const pieces = nodes.map((node) => node.textContent || "");
  const joined = pieces.join("");
  const matches = Array.from(joined.matchAll(pattern));
  if (!matches.length) return [];
  const offsets = [];
  let cursor = 0;
  for (const piece of pieces) {
    offsets.push([cursor, cursor + piece.length]);
    cursor += piece.length;
  }
  const changed = [];
  for (const match of matches.reverse()) {
    const start = match.index;
    const end = start + match[0].length;
    const first = offsets.findIndex(([from, to]) => from <= start && start < to);
    let last = -1;
    for (let index = offsets.length - 1; index >= 0; index -= 1) {
      if (offsets[index][0] < end && end <= offsets[index][1]) {
        last = index;
        break;
      }
    }
    if (first < 0 || last < 0) continue;
    const replacement = makeReplacement(match);
    const firstOffset = start - offsets[first][0];
    const lastOffset = end - offsets[last][0];
    if (first === last) {
      const current = nodes[first].textContent || "";
      nodes[first].textContent = current.slice(0, firstOffset) + replacement + current.slice(lastOffset);
    } else {
      nodes[first].textContent = (nodes[first].textContent || "").slice(0, firstOffset) + replacement;
      for (let index = first + 1; index < last; index += 1) nodes[index].textContent = "";
      nodes[last].textContent = (nodes[last].textContent || "").slice(lastOffset);
    }
    changed.push(match[0]);
  }
  return changed;
}

function normalizeXml(xml, coverage) {
  const document = new DOMParser().parseFromString(xml, "application/xml");
  const paragraphs = document.getElementsByTagName("w:p");
  for (let index = 0; index < paragraphs.length; index += 1) {
    const paragraph = paragraphs.item(index);
    const initialText = textNodes(paragraph).map((node) => node.textContent || "").join("");
    if (/^\s*date\s*:\s*$/i.test(initialText)) {
      const nodes = textNodes(paragraph);
      if (nodes.length) {
        const lastNode = nodes[nodes.length - 1];
        lastNode.textContent = (lastNode.textContent || "") + " {current_date}";
        coverage.add("current_date");
      }
    }
    replaceMatches(
      textNodes(paragraph),
      /\[amend for alternate-Saturday or shift schedules\]/gi,
      () => ""
    );
    if (/probation/i.test(initialText) || (/month/i.test(initialText) && /\[\s*\d+\s*\]/.test(initialText))) {
      if (replaceMatches(textNodes(paragraph), /\[\s*\d+\s*\]/g, () => "{probation_months}").length) {
        coverage.add("probation_months");
      }
      if (replaceMatches(textNodes(paragraph), durationPattern, () => "{probation_months} months").length) {
        coverage.add("probation_months");
      }
    }
    const paragraphText = textNodes(paragraph).map((node) => node.textContent || "").join("");
    if (/probation|stipend|remuneration/i.test(paragraphText)) {
      const salaries = replaceMatches(
        textNodes(paragraph),
        amountPattern,
        (match) => (match[1] || "") + "{probation_salary_range}"
      );
      if (salaries.length) coverage.add("probation_salary_range");
    }
    replaceMatches(textNodes(paragraph), tokenPattern, (match) => {
      const field = fieldForToken(match[1]);
      if (!field) return match[0];
      coverage.add(field);
      return "{" + field + "}";
    });
  }
  return new XMLSerializer().serializeToString(document);
}

export function normalizeTemplateBuffer(buffer) {
  const zip = new PizZip(buffer);
  const archiveFiles = Object.values(zip.files).filter((file) => !file.dir);
  const expandedSize = archiveFiles.reduce((total, file) => total + Number(file._data?.uncompressedSize || 0), 0);
  if (archiveFiles.length > 200 || !Number.isFinite(expandedSize) || expandedSize > 20 * 1024 * 1024) {
    throw new Error("Word template is too complex or expands beyond the 20 MB safety limit.");
  }
  const coverage = new Set();
  const xmlFiles = zip.file(/^word\/(document|header\d*|footer\d*)\.xml$/);
  for (const file of xmlFiles) zip.file(file.name, normalizeXml(file.asText(), coverage));
  return { zip, coverage };
}

export function prepareOfferTemplate(templateBuffer) {
  const { zip, coverage } = normalizeTemplateBuffer(templateBuffer);
  return { buffer: zip.generate({ type: "nodebuffer" }), coverage };
}

export async function renderOfferDocx(preparedTemplate, outputPath, context) {
  const { buffer, coverage } = preparedTemplate;
  const zip = new PizZip(buffer);
  const document = new Docxtemplater(zip, { paragraphLoop: true, linebreaks: true });
  document.render(context);
  await fs.writeFile(outputPath, document.getZip().generate({ type: "nodebuffer" }));
  return coverage;
}
