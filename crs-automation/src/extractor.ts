import path from "path";
 
import { ParsedDocument } from "./parser";
 
 
export interface CountryEntry {
  market:string;
  country:string;
  languages:string[];
}
 
export interface PlanEntry {
  planCode:string;
  planNameDRE:string;
}
 
export interface BaseCurrencyEntry {
  market:string;
  baseCurrencyForDRE: string;
}
 
export interface CRSData {
  productName:string | null;
  productStructure:   string | null;
  countries:CountryEntry[];
  plans:PlanEntry[];
  itineraryType:string[];
  noOfPax:string[];
  tripDuration:string | null;
  regionCode:string[];
  baseCurrencyForDRE:BaseCurrencyEntry[];
  documentName:string;
  extractedAt:string;
 
}
 
interface DocNode {
  type:string;
  text?:string;
  children?: DocNode[];
  metadata?: Record<string, unknown>;
 
}
 
// ─── Generic Helpers
 
function findNodes(nodes: DocNode[], type: string): DocNode[] {
  const result: DocNode[] = [];
 
  for (const node of nodes) {
    if (node.type === type) result.push(node);
 
    if (node.children) result.push(...findNodes(node.children, type));
  }
 
  return result;
}
 
function getTables(content: DocNode[]): DocNode[][] {
  return findNodes(content, "table").map((table) =>
    findNodes(table.children ?? [], "row")
  );
 
}
 
function getTableHeaders(rows: DocNode[]): string[] {
  if (rows.length === 0) return [];
  const cells = findNodes(rows[0].children ?? [], "cell");
  return cells.map((cell) => (cell.text ?? "").trim().toLowerCase());
 
}
 
function getColumnValues(rows: DocNode[], columnHeader: string): string[] {
  const headers  = getTableHeaders(rows);
  const colIndex = headers.findIndex((h) => h.includes(columnHeader.toLowerCase()));
 
  if (colIndex === -1) return [];
  return rows.slice(1).map((row) => {
    const cells = findNodes(row.children ?? [], "cell");
    return (cells[colIndex]?.text ?? "").trim();
 
  }).filter((v) => v !== "");
 
}
 
function getTableRows(rows: DocNode[]): string[][] {
  return rows.slice(1).map((row) => {
    const cells = findNodes(row.children ?? [], "cell");
    return cells.map((cell) => (cell.text ?? "").trim());
 
  });
 
}
 
// Extracts inline value from a paragraph or heading containing a keyword
 
function extractInlineValue(content: DocNode[], keywords: string[]): string | null {
  const paragraphs = findNodes(content, "paragraph");
  for (const node of paragraphs) {
    const text  = node.text ?? "";
    const lower = text.toLowerCase();
 
    if (keywords.some((kw) => lower.includes(kw.toLowerCase())) && text.includes(":")) {
      const value = text.slice(text.indexOf(":") + 1).trim();
 
      if (value !== "") return value;
 
    }
 
  }
 
  // Fallback:value in paragraph immediately after matching heading
  for (let i = 0; i < content.length; i++) {
    const node = content[i];
    if (node.type === "heading" && keywords.some((kw) => (node.text ?? "")
        .toLowerCase().includes(kw.toLowerCase()))
    ) {
      const next = content[i + 1];
      if (next?.type === "paragraph" && (next.text ?? "").trim() !== "") {
        return (next.text ?? "").trim();
      }
    }
  }
  return null;
}
 
 
// ─── Field-Specific Extractors ─────
 
// 1. Product Name
 
function extractProductName(content: DocNode[]): string | null {
  const tables = getTables(content);
  for (const rows of tables) {
    for (const row of rows) {
      const cells = findNodes(row.children ?? [], "cell");
 
      if (cells.length >= 2) {
        const label = (cells[0].text ?? "").trim().toLowerCase();
        const value = (cells[1].text ?? "").trim();
 
        if (label.includes("name of product") && value !== "") {
          return value;
 
        }
      }
    }
  }
 
  // Fallback: paragraph containing "product name :"
  const paragraphs = findNodes(content, "paragraph");
  for (const node of paragraphs) {
    const text = node.text ?? "";
 
    if (text.toLowerCase().includes("product name") && text.includes(":")) {
      const value = text.slice(text.indexOf(":") + 1).trim();
 
      if (value !== "") return value;
    }
  }
  return null;
}
 
// 2. Product Structure
 
function extractProductStructure(content: DocNode[]): string | null {
  const tables = getTables(content);
  for (const rows of tables) {
    const headers = getTableHeaders(rows);
 
    if (headers.length >= 2 && headers[0].includes("product name")) {
      const secondHeader = findNodes(rows[0].children ?? [], "cell")[1]?.text?.trim();
 
      if (secondHeader && secondHeader !== "") return secondHeader;
    }
  }
  return null;
 
}
 
// 3. Countries — country code stored as "Market"
 
function extractCountries(content: DocNode[]): CountryEntry[] {
  const tables  = getTables(content);
  const entries: CountryEntry[] = [];
 
  for (const rows of tables) {
    const headers = getTableHeaders(rows);
    const codeIdx = headers.findIndex((h) => h.includes("country code"));
    const nameIdx = headers.findIndex((h) => h === "country" || h.includes("country name"));
    const langIdx = headers.findIndex((h) => h.includes("language"));
 
    if (codeIdx !== -1 && nameIdx !== -1) {
      for (const row of getTableRows(rows)) {
 
        const market   = (row[codeIdx]?.trim() ?? "").replace(/[^A-Z0-9]/gi,"");
        const country  = row[nameIdx]?.trim() ?? "";
        const rawLangs = langIdx !== -1 ? row[langIdx]?.trim() ?? "" : "";
 
        if (market !== "") {
          entries.push({ market, country,
            languages: rawLangs.split(",")
              .map((l) => l.trim())
              .filter((l) => l !== ""),
          });
        }
      }
 
      if (entries.length > 0) return entries;
    }
  }
  return entries;
}
 
// 4. Plans — Plan Name (CRS) stored as "PlanCode", Plan Name (DRE) as "planNameDRE"
function extractPlans(content: DocNode[]): PlanEntry[] {
  const tables = getTables(content);
  const plans: PlanEntry[] = [];
 
  for (const rows of tables) {
    const headers = getTableHeaders(rows);
    const crsIdx = headers.findIndex((h) =>
      h.includes("plan name (crs)") ||
      h.includes("plan name(crs)")  ||
      (h.includes("plan") && h.includes("crs"))
    );
 
    const dreIdx = headers.findIndex((h) =>
      h.includes("plan name (dre)") ||
      h.includes("plan name(dre)")  ||
      (h.includes("plan") && h.includes("dre"))
 
    );
 
    if (crsIdx !== -1 && dreIdx !== -1) {
      for (const row of getTableRows(rows)) {
        const planCode    = row[crsIdx]?.trim() ?? "";
        const planNameDRE = row[dreIdx]?.trim() ?? "";
 
        if (planCode !== "" || planNameDRE !== "") {
          plans.push({ planCode, planNameDRE });
        }
      }
 
      if (plans.length > 0) return plans;
    }
  }
  return plans;
 
}
 
// 5. ItineraryType — Plan Types
 
function extractItineraryType(content: DocNode[]): string[] {
  for (let i = 0; i < content.length; i++) {
    const node     = content[i];
    const nodeText = node.text ?? "";
    if (node.type === "heading" && nodeText.toLowerCase().includes("plan type")) {
      const itineraryTypes: string[] = [];
 
      for (let j = i + 1; j < content.length; j++) {
        const next     = content[j];
        const nextText = next.text ?? "";
 
        if (next.type === "heading") break;
        if (next.type === "paragraph" && nextText.trim() !== "") {
          nextText
            .split(",")
            .map((t) => t.trim())
            .filter((t) => t !== "")
            .forEach((t) => itineraryTypes.push(t));
        }
      }
      if (itineraryTypes.length > 0) return itineraryTypes;
    }
  }
 
  // Fallback: scan all paragraphs
  const allText = findNodes(content, "paragraph")
    .map((n) => n.text ?? "")
    .join(" ")
    .toLowerCase();
  const fallback: string[] = [];
  if (allText.includes("round trip")) fallback.push("Round Trip (RT)");
  if (allText.includes("one way"))    fallback.push("One Way (OW)");
 
  return fallback;
 
}
 
// 6. NoOfPax — Insured Type
 
 
function extractNoOfPax(content: DocNode[]): string[] {
  const noOfPax: string[] = [];
  const insuredTypePattern = /^[AG]\d/;
 
  for (let i = 0; i < content.length; i++) {
    const node     = content[i];
    const nodeText = node.text ?? "";
 
    if ((node.type === "heading" || node.type === "paragraph") &&
      nodeText.toLowerCase().includes("insured type")
    ) {
 
      for (let j = i + 1; j < content.length; j++) {
        const next     = content[j];
        const nextText = next.text ?? "";
 
        if (next.type === "heading") break;
        if (next.type === "paragraph" && nextText.trim() !== "") {
          const lines = nextText.split("\n");
 
          for (const line of lines) {
            const trimmed = line.trim();
            if (insuredTypePattern.test(trimmed)) {
              noOfPax.push(trimmed);
            }
          }
        }
      }
      if (noOfPax.length > 0) return noOfPax;
    }
  }
 
  // Fallback: scan all paragraphs for insured type pattern
  const paragraphs = findNodes(content, "paragraph");
  for (const node of paragraphs) {
    const text  = node.text ?? "";
    const lines = text.split("\n");
 
    for (const line of lines) {
      const trimmed = line.trim();
 
      if (insuredTypePattern.test(trimmed) && trimmed.includes("=")) {
        noOfPax.push(trimmed);
      }
    }
  }
  return noOfPax;
}
 
 
// TripDuration —
 
function extractTripDuration(content: DocNode[]): string | null {
  // Recursively collect ALL row nodes from entire document tree
 
  function getAllRows(nodes: DocNode[]): DocNode[] {
    const rows: DocNode[] = [];
    for (const node of nodes) {
      if (node.type === "row") {
        rows.push(node);
      }
      if (node.children) {
        rows.push(...getAllRows(node.children));
      }
    }
    return rows;
  }
 
  const allRows = getAllRows(content);
 
  for (let i = 0; i < allRows.length; i++) {
    const headerCells = findNodes(allRows[i].children ?? [], "cell");
    const headerTexts = headerCells.map((c) => (c.text ?? "").trim().toLowerCase());
    const minDayColIndex = headerTexts.findIndex((t) => t === "minimum day" || t === "min day");
 
    if (minDayColIndex !== -1) {
      const nextRow = allRows[i + 1];
 
      if (nextRow) {
        const dataCells = findNodes(nextRow.children ?? [], "cell");
        const value = (dataCells[minDayColIndex]?.text ?? "").trim();
 
        if (value !== "") return value; // Returns "1 day"
      }
    }
  }
 
  // Fallback: inline paragraph search
  return extractInlineValue(content, [
    "minimum day",
    "trip length minimum",
    "minimum trip duration",
    "trip duration",
  ]);
}
 
 
 
 
// 9. RegionCode — "Corresponding Label in DRE" column
function extractRegionCode(content: DocNode[]): string[] {
  const tables = getTables(content);
 
  for (const rows of tables) {
 
    const headers = getTableHeaders(rows);
    const isRegionTable = headers.some((h) => h.includes("region") || h.includes("destination"));
 
    if (isRegionTable) {
      let values = getColumnValues(rows, "corresponding label in dre");
      if (values.length === 0) values = getColumnValues(rows, "corresponding label");
      if (values.length === 0) values = getColumnValues(rows, "dre");
      if (values.length === 0) values = getColumnValues(rows, "region id");
      if (values.length === 0) values = getColumnValues(rows, "region");
      if (values.length > 0) return values;
    }
  }
  return [];
}
 
// 10. BaseCurrencyForDRE — "Market" + "Applicable Currency" table
 
function extractBaseCurrencyForDRE(content: DocNode[]): BaseCurrencyEntry[] {
  const tables  = getTables(content);
  const entries: BaseCurrencyEntry[] = [];
 
  for (const rows of tables) {
    const headers = getTableHeaders(rows);
    const marketIdx   = headers.findIndex((h) => h.includes("market"));
    const currencyIdx = headers.findIndex((h) =>
      h.includes("applicable currency") || h.includes("currency")
    );
 
    if (marketIdx !== -1 && currencyIdx !== -1) {
      for (const row of getTableRows(rows)) {
 
        const market= row[marketIdx]?.trim()   ?? "";
        const baseCurrencyForDRE = row[currencyIdx]?.trim() ?? "";
 
        if (market !== "" && baseCurrencyForDRE !== "") {
          entries.push({ market, baseCurrencyForDRE });
        }
      }
      if (entries.length > 0) return entries;
    }
  }
  return entries;
}
 
// ─── Main Export ────
 
export function extractCRSData(parsedDoc: ParsedDocument, filePath: string): CRSData {
  const content: DocNode[] = parsedDoc?.content ?? [];
  return {
    productName:        extractProductName(content),
    productStructure:   extractProductStructure(content),
    countries:          extractCountries(content),
    plans:              extractPlans(content),
    itineraryType:      extractItineraryType(content),
    noOfPax:            extractNoOfPax(content),
    tripDuration:       extractTripDuration(content),
    regionCode:         extractRegionCode(content),
    baseCurrencyForDRE: extractBaseCurrencyForDRE(content),
    documentName:       path.basename(filePath),
    extractedAt:        new Date().toISOString(),
  };
}
 