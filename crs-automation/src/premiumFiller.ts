// ─── Premium Filler ───────────────────────────────────────────────────────────
//
// Orchestrates the end-to-end premium calculation:
//
//   For each country test-case xlsx in output/testcases/:
//     For each data row:
//       1. Read test-case fields (Market, PlanCode, TripDuration, etc.)
//       2. Feed them into the DRE Calculator via DreEngine.setInputs()
//       3. Call DreEngine.getPremium() — Hyperformula re-evaluates instantly
//       4. Write the result back to the ExpectedDREPremium column
//     Save the updated xlsx
// ─────────────────────────────────────────────────────────────────────────────

import ExcelJS       from "exceljs";
import fs            from "fs";
import path          from "path";
import { DreEngine, DreInputs } from "./dreEngine";
import { DRE_CONFIG }           from "./dreConfig";

// ── Column header → column index map ─────────────────────────────────────────

function buildHeaderMap(headerRow: ExcelJS.Row): Map<string, number> {
  const map = new Map<string, number>();
  headerRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    const header = String(cell.value ?? "").trim();
    if (header) map.set(header, colNumber);
  });
  return map;
}

function getStrValue(row: ExcelJS.Row, colIdx: number | undefined): string {
  if (!colIdx) return "";
  const val = row.getCell(colIdx).value;
  return val !== null && val !== undefined ? String(val).trim() : "";
}

// ── Parse tripDuration string to a number (e.g. "1 day" → 1) ────────────────

function parseDurationToNumber(raw: string): number | string {
  // Try to extract the leading integer: "14 days" → 14, "3" → 3
  const match = raw.match(/^(\d+)/);
  return match ? parseInt(match[1], 10) : raw;
}

// ── Process a single test-case xlsx file ─────────────────────────────────────

async function processFile(filePath: string, engine: DreEngine): Promise<void> {
  const workbook  = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const ws = workbook.getWorksheet("Test Cases");
  if (!ws) {
    console.warn(`  [skip] No "Test Cases" sheet in ${path.basename(filePath)}`);
    return;
  }

  // Build header map from row 1
  const headerRow = ws.getRow(1);
  const headers   = buildHeaderMap(headerRow);

  // Locate columns we need
  const col = {
    scenarioName: headers.get("ScenarioName"),
    market:       headers.get("Market"),
    country:      headers.get("Country"),
    planCode:     headers.get("PlanCode"),
    tripDuration: headers.get("TripDuration"),
    tripCost:     headers.get("TripCost"),
    regionCode:   headers.get("RegionCode"),
    priceTesting: headers.get("PriceTesting"),
    travelerAge:  headers.get("TravelerAge"),
    noOfPax:      headers.get("NoOfPax"),
    expectedPrem: headers.get("ExpectedDREPremium"),
  };

  if (!col.expectedPrem) {
    console.warn(`  [skip] "ExpectedDREPremium" column not found in ${path.basename(filePath)}`);
    return;
  }

  let filled  = 0;
  let skipped = 0;
  let errors  = 0;

  // Iterate data rows (skip header row 1)
  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1) return; // header

    const market      = getStrValue(row, col.market);
    const country     = getStrValue(row, col.country);
    const planCode    = getStrValue(row, col.planCode);
    const scenario    = getStrValue(row, col.scenarioName);
    const tripDur     = getStrValue(row, col.tripDuration);
    const tripCost    = getStrValue(row, col.tripCost);
    const regionCode  = getStrValue(row, col.regionCode);
    const priceTesting= getStrValue(row, col.priceTesting);
    const travelerAge = getStrValue(row, col.travelerAge);
    const noOfPax     = getStrValue(row, col.noOfPax);

    if (!country || !scenario) {
      skipped++;
      return;
    }

    // Recover the original DRE plan name from the ScenarioName (e.g. CHTAP_CCL_OW -> CCL_OW)
    // The scenario name is built as `${ShortProductName}_${PlanNameDRE}`
    const parts = scenario.split("_");
    const drePlanOnly = parts.slice(1).join("_"); // "CCL_OW"

    // Product cell e.g.: "CMP_RT"
    const dreProductKey = drePlanOnly;

    const inputs: DreInputs = {
      originMarket: country,         // "Austria"
      product:      dreProductKey,   // "CMP_RT"
    };

    // Process Destination
    let dreDestination = regionCode;
    if (regionCode) {
      dreDestination = regionCode.length > 3 ? regionCode.substring(1) : regionCode;
      inputs.destination = dreDestination;
    }

    if (tripDur) inputs.tripDuration = parseDurationToNumber(tripDur);
    else inputs.tripDuration = 1;

    // Flight Cost
    if (tripCost) {
      inputs.flightCost = parseFloat(tripCost) || tripCost;
    } else {
      // Random value between 100 to 5000. If DOM, keep low (100-1000). Else high (1000-5000).
      if (dreDestination === 'DOM') {
        inputs.flightCost = Math.floor(Math.random() * (1000 - 100 + 1)) + 100;
      } else {
        inputs.flightCost = Math.floor(Math.random() * (5000 - 1000 + 1)) + 1000;
      }
    }

    // Price Testing (-50 to 50)
    if (priceTesting) {
      inputs.priceTesting = parseFloat(priceTesting) || priceTesting;
    } else {
      inputs.priceTesting = Math.floor(Math.random() * 101) - 50; 
    }

    // HHC (TravelerAge or NoOfPax)
    const activeHHC = travelerAge || noOfPax;
    if (activeHHC) {
      inputs.hhc = parseFloat(activeHHC) || activeHHC;
    }

    try {
      console.log(`    [Row ${rowNumber}] DRE Inputs -> Origin: ${inputs.originMarket}, Product: ${inputs.product}, Dest: ${inputs.destination ?? 'N/A'}, Dur: ${inputs.tripDuration}, Cost: ${inputs.flightCost}, HHC: ${inputs.hhc ?? 'N/A'}, PPT: ${inputs.priceTesting}`);
      
      engine.setInputs(inputs);
      const premium = engine.getPremium();

      if (premium !== null) {
        row.getCell(col.expectedPrem!).value = premium;
        row.commit();
        filled++;
      } else {
        row.getCell(col.expectedPrem!).value = "N/A";
        row.commit();
        skipped++;
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      
      // Pull the internal lookup keys from Excel to see what failed
      const d25Key = engine.getCellValue("DRE Calculation Steps", "D25");
      const d9Key  = engine.getCellValue("DRE Calculation Steps", "D9");
      const d14Key = engine.getCellValue("DRE Calculation Steps", "D14");

      console.error(`    Row ${rowNumber}: DRE Error -> ${msg}`);
      console.error(`       [Debug] Internal Lookup Keys:`);
      console.error(`       - D25 (Min Rate Key): ${d25Key}`);
      console.error(`       - D9 (Base Rate Key): ${d9Key}`);
      console.error(`       - D14 (Trip Dur Key): ${d14Key}`);

      if (msg.includes("Value not found")) {
         // This typically means the parameter combo doesn't exist in the pricing sheets
         row.getCell(col.expectedPrem!).value = "N/A (Not Offered)";
         console.error(`       -> This usually means the combination is not supported in the pricing sheets.`);
      } else {
         row.getCell(col.expectedPrem!).value = `ERROR: ${msg}`;
      }

      row.commit();
      errors++;
    }
  });

  await workbook.xlsx.writeFile(filePath);

  console.log(
    `  ✅ ${path.basename(filePath)} — ` +
    `filled: ${filled}, skipped: ${skipped}, errors: ${errors}`
  );
}

// ── Main export ───────────────────────────────────────────────────────────────

export async function fillPremiums(): Promise<void> {
  const testcaseDir = path.join("output", "testcases");

  if (!fs.existsSync(testcaseDir)) {
    throw new Error(
      `Test-case directory not found: ${testcaseDir}\n` +
      `Run the main pipeline first to generate the test-case xlsx files.`
    );
  }

  // Collect all *_TestCases.xlsx files
  const files = fs
    .readdirSync(testcaseDir)
    .filter((f) => f.endsWith("_TestCases.xlsx"))
    .map((f) => path.join(testcaseDir, f));

  if (files.length === 0) {
    console.warn("No *_TestCases.xlsx files found in", testcaseDir);
    return;
  }

  console.log(`\nFound ${files.length} test-case file(s). Initialising DRE engine...`);

  // Verify the .xlsm file exists before doing anything
  const xlsmAbs = path.isAbsolute(DRE_CONFIG.xlsmPath)
    ? DRE_CONFIG.xlsmPath
    : path.resolve(process.cwd(), DRE_CONFIG.xlsmPath);

  if (!fs.existsSync(xlsmAbs)) {
    throw new Error(
      `DRE Calculator workbook not found: ${xlsmAbs}\n` +
      `Update "xlsmPath" in src/dreConfig.ts to point to the correct file.`
    );
  }

  // Initialise engine ONCE — loaded workbook is reused for every test case
  const engine = new DreEngine(DRE_CONFIG);
  await engine.init();

  console.log("\nProcessing test-case files...\n");

  for (const file of files) {
    console.log(`→ ${path.basename(file)}`);
    await processFile(file, engine);
  }

  console.log("\n✅ Premium filling complete.");
  console.log(`   Results written to: ${testcaseDir}`);
}
