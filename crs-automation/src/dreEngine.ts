// ─── DRE Engine ───────────────────────────────────────────────────────────────
//
// Loads the DRE Calculator .xlsm into an in-memory Hyperformula instance.
// Exposes methods to set input cells and read the computed premium.
//
// How it works:
//   1. ExcelJS reads every sheet of the .xlsm into a 2-D array of raw values
//      and formula strings.
//   2. Hyperformula is initialised with those arrays — it becomes a live,
//      re-calculable clone of the workbook (without VBA; Excel formulas only).
//   3. Callers change input cells via setCellValue(); Hyperformula instantly
//      re-evaluates all dependent formulas.
//   4. getPremium() reads the Step-4 output cell and returns the number.
// ─────────────────────────────────────────────────────────────────────────────

import ExcelJS          from "exceljs";
import { HyperFormula } from "hyperformula";
import path             from "path";
import { DreConfig }    from "./dreConfig";

// ── Types ────────────────────────────────────────────────────────────────────

// Hyperformula sheet data: array-of-rows, each row is an array of cell values
type SheetData = (string | number | boolean | null)[][];
type SheetsMap = Record<string, SheetData>;

// ── Helpers ──────────────────────────────────────────────────────────────────

/**
 * Converts an Excel-style cell address (e.g. "B10") to a 0-based
 * { row, col } object that Hyperformula expects.
 */
export function cellAddressToRowCol(address: string): { row: number; col: number } {
  const match = address.toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!match) throw new Error(`Invalid cell address: "${address}"`);

  const colLetters = match[1];
  const rowNum     = parseInt(match[2], 10);

  let col = 0;
  for (let i = 0; i < colLetters.length; i++) {
    col = col * 26 + (colLetters.charCodeAt(i) - 64);
  }

  return { row: rowNum - 1, col: col - 1 };   // 0-indexed
}

/**
 * Reads every cell from an ExcelJS worksheet into a 2-D array.
 * Prefers the formula string (prefixed with "=") so Hyperformula can
 * re-evaluate it; falls back to the cached result value.
 */
/** Extracts a plain-string value from any ExcelJS cell value shape. */
function extractCellValue(
  raw: ExcelJS.CellValue
): string | number | boolean | null {
  if (raw === null || raw === undefined) return null;

  // Rich-text object: { richText: [{text: "..."}, ...] }
  if (
    typeof raw === "object" &&
    "richText" in (raw as object)
  ) {
    const segments = (raw as { richText: { text?: string }[] }).richText;
    return segments.map((s) => s.text ?? "").join("").trim() || null;
  }

  // Shared-formula / formula-result object: { formula: "=A1+B1", result: 42 }
  if (
    typeof raw === "object" &&
    "result" in (raw as object)
  ) {
    return (raw as { result: string | number | boolean }).result ?? null;
  }

  // Date — convert to ISO string so Hyperformula treats it as text
  if (raw instanceof Date) {
    return raw.toISOString();
  }

  // Primitive: string | number | boolean
  if (
    typeof raw === "string" ||
    typeof raw === "number" ||
    typeof raw === "boolean"
  ) {
    return raw;
  }

  // Fallback: stringify anything else
  return String(raw);
}

function worksheetToArray(ws: ExcelJS.Worksheet): SheetData {
  const data: SheetData = [];
  const rowCount = ws.rowCount;
  const colCount = ws.columnCount;

  for (let r = 1; r <= rowCount; r++) {
    const rowData: (string | number | boolean | null)[] = [];
    const row = ws.getRow(r);

    for (let c = 1; c <= colCount; c++) {
      const cell = row.getCell(c);

      if (cell.formula) {
        // Hyperformula wants formulas as "=..." strings
        rowData.push(`=${cell.formula}`);
      } else {
        rowData.push(extractCellValue(cell.value));
      }
    }

    data.push(rowData);
  }

  return data;
}

// ── DreEngine class ───────────────────────────────────────────────────────────

export class DreEngine {
  private hf!:     HyperFormula;
  private config:  DreConfig;

  // Maps sheet-name → Hyperformula sheet-index
  private sheetIndex: Record<string, number> = {};

  constructor(config: DreConfig) {
    this.config = config;
  }

  // ── Initialization ─────────────────────────────────────────────────────────

  /**
   * Loads the .xlsm workbook and initialises the Hyperformula engine.
   * Must be called once before any get/set operations.
   */
  async init(): Promise<void> {
    const xlsmPath = path.isAbsolute(this.config.xlsmPath)
      ? this.config.xlsmPath
      : path.resolve(process.cwd(), this.config.xlsmPath);

    console.log(`  [DRE Engine] Loading workbook: ${xlsmPath}`);

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(xlsmPath);

    // Build a sheets map from every tab in the workbook
    const sheetsMap: SheetsMap = {};

    workbook.eachSheet((ws) => {
      sheetsMap[ws.name] = worksheetToArray(ws);
    });

    if (Object.keys(sheetsMap).length === 0) {
      throw new Error(`No sheets found in workbook: ${xlsmPath}`);
    }

    // Initialise Hyperformula with all sheets
    this.hf = HyperFormula.buildFromSheets(sheetsMap, {
      licenseKey: "gpl-v3",
    });

    // Fix for "#NAME?" error on TRUE/FALSE literals
    this.hf.addNamedExpression("TRUE", "=TRUE()");
    this.hf.addNamedExpression("FALSE", "=FALSE()");

    // Map sheet names to Hyperformula sheet ids
    for (const name of Object.keys(sheetsMap)) {
      const id = this.hf.getSheetId(name);
      if (id !== undefined) {
        this.sheetIndex[name] = id;
      } else {
        console.warn(`  [DRE Engine] Warning: sheet "${name}" not registered in HF`);
      }
    }

    console.log(
      `  [DRE Engine] Loaded ${Object.keys(sheetsMap).length} sheet(s): ` +
      Object.keys(sheetsMap).join(", ")
    );
  }

  // ── Cell access ────────────────────────────────────────────────────────────

  private resolveSheet(name: string): number {
    const id = this.sheetIndex[name];
    if (id === undefined) {
      throw new Error(
        `Sheet "${name}" not found. Available: ${Object.keys(this.sheetIndex).join(", ")}`
      );
    }
    return id;
  }

  /**
   * Writes a value into a cell and triggers Hyperformula recalculation.
   */
  setCellValue(sheetName: string, cellAddress: string, value: string | number | null): void {
    const sheet        = this.resolveSheet(sheetName);
    const { row, col } = cellAddressToRowCol(cellAddress);
    this.hf.setCellContents({ sheet, row, col }, [[value]]);
  }

  /**
   * Reads the evaluated value of a cell (formula result or raw value).
   */
  getCellValue(sheetName: string, cellAddress: string): string | number | boolean | null {
    const sheet        = this.resolveSheet(sheetName);
    const { row, col } = cellAddressToRowCol(cellAddress);
    const val          = this.hf.getCellValue({ sheet, row, col });

    // Hyperformula may return a CellError object for broken formulas
    if (val !== null && typeof val === "object" && "type" in val) {
      throw new Error(
        `Formula error in ${sheetName}!${cellAddress}: ${JSON.stringify(val)}`
      );
    }

    return val as string | number | boolean | null;
  }

  // ── Convenience helpers ────────────────────────────────────────────────────

  /**
   * Feeds all Step 1 + Step 2 inputs from a test-case row into DRE.
   */
  setInputs(inputs: DreInputs): void {
    const { inputSheet } = this.config;

    this.setCellValue(inputSheet, this.config.originMarketCell, inputs.originMarket);
    this.setCellValue(inputSheet, this.config.productCell,      inputs.product);

    // Step 2 multipliers — only set if a value is present
    if (inputs.tripDuration  !== undefined) this.setCellValue(inputSheet, this.config.tripDurationCell,  inputs.tripDuration);
    if (inputs.flightCost    !== undefined) this.setCellValue(inputSheet, this.config.flightCostCell,    inputs.flightCost);
    if (inputs.timeToFly     !== undefined) this.setCellValue(inputSheet, this.config.timeToFlyCell,     inputs.timeToFly);
    if (inputs.hhc           !== undefined) this.setCellValue(inputSheet, this.config.hhcCell,           inputs.hhc);
    if (inputs.destination   !== undefined) this.setCellValue(inputSheet, this.config.destinationCell,   inputs.destination);
    if (inputs.priceTesting  !== undefined) this.setCellValue(inputSheet, this.config.priceTestingCell,  inputs.priceTesting);
  }

  /**
   * Reads the Step 4 premium output cell.
   * Returns the numeric premium value, or null if the cell is empty / error.
   */
  getPremium(): number | null {
    const raw = this.getCellValue(
      this.config.premiumOutputSheet,
      this.config.premiumOutputCell
    );

    if (raw === null || raw === undefined || raw === "") return null;
    const num = Number(raw);
    return isNaN(num) ? null : num;
  }
}

// ── Inputs type ───────────────────────────────────────────────────────────────

export interface DreInputs {
  originMarket: string;
  product:      string;

  // Step 2 multipliers (all optional — leave undefined to keep DRE defaults)
  tripDuration?: string | number;
  flightCost?:  string | number;
  timeToFly?:   string | number;
  hhc?:         string | number;
  destination?: string;
  priceTesting?: string | number;
}
