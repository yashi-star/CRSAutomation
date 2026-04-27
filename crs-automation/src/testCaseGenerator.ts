import ExcelJS from "exceljs";
import fs      from "fs";
import path    from "path";
import { CRSData } from "./extractor";
 
interface TestCaseRow {
  ScenarioName:        string;
  TestCaseId:          string;
  TestCaseType:        string;
  Market:              string;
  Country:             string;   // full country name e.g. "Switzerland"
  ProductCode:         string;
  PlanCode:            string;
  CoverType:           string;
  ItineraryType:       string;
  NoOfPax:             string;
  ApplicationDate:     string;
  TripDuration:        string;
  LeadTime:            string;
  TravelCountries:     string;
  RegionCode:          string;
  SubRegion:           string;
  BaseCurrencyForDRE:  string;
  TripCost:            string;
  BoardPoint:          string;
  OffPoint:            string;
  TravelerAge:         string;
  PriceTesting:        string;
  Tax:                 string;
  ExpectedDREPremium:  string;
 
}
 
function shortProductName(productName: string | null): string {
  if (!productName) return "PRODUCT";
  return productName.split(" ")[0].toUpperCase();
}
 
// Builds scenario name from product name + DRE plan name
function buildScenarioName(productName: string | null, planDRE: string): string {
  const product = shortProductName(productName);
  const plan = planDRE.replace(/\s+/g, "_").toUpperCase();
  return `${product}_${plan}`;
}
 
// Pads test case counter
function buildTestCaseId(scenarioName: string, counter: number): string {
  const padded = String(counter).padStart(3, "0");
  return `${scenarioName}_TC${padded}`;
}
 
// Gets base currency for a given market from extracted data
function getCurrencyForMarket(
  market: string,
  baseCurrencyForDRE: CRSData["baseCurrencyForDRE"]
): string {
  const entry = baseCurrencyForDRE.find(
    (c) => c.market.toLowerCase() === market.toLowerCase()
  );
  return entry?.baseCurrencyForDRE ?? "";
 
}
 
// Derives ItineraryType from the DRE plan name suffix
// "_OW" → "One Way"
// "_RT" → "Round Trip"
// Unknown suffix → "" (empty, not an error — future plans may have different types)
function deriveItineraryType(planNameDRE: string): string {
  const upperPlan = planNameDRE.toUpperCase();
 
  if (upperPlan.endsWith("_OW")) return "One Way";
  if (upperPlan.endsWith("_RT")) return "Round Trip";
 
  // Fallback: if suffix is unrecognized, return empty string
  return "";
}
 
// RegionCode format: first letter of market + region code
function formatRegionCode(market: string, regionCode: string): string {
  const prefix = market.charAt(0).toUpperCase();
  return `${prefix}${regionCode}`;
 
}
 
// Expands insured type ranges into individual codes
function expandNoOfPax(noOfPaxList: string[]): string[] {
  const expanded: string[] = [];
 
  for (const entry of noOfPaxList) {
    const codePart = entry.split("=")[0].trim();
    const rangeMatch = codePart.match(/^([A-Z])(\d+)([A-Z])(\d+)\s*[–-]\s*[A-Z]\d+[A-Z](\d+)$/);
    if (rangeMatch) {
      const prefix     = rangeMatch[1];  // "A"
      const midNum     = rangeMatch[2];  // "1"
      const suffixLet  = rangeMatch[3];  // "C"
      const startNum   = parseInt(rangeMatch[4], 10);  // 1
      const endNum     = parseInt(rangeMatch[5], 10);  // 9
 
      for (let i = startNum; i <= endNum; i++) {
        expanded.push(`${prefix}${midNum}${suffixLet}${i}`);
      }
    } else {
      const gRangeMatch = codePart.match(/^G(\d+)\s*[–-]\s*G(\d+)$/);
     
      if (gRangeMatch) {
        const start = parseInt(gRangeMatch[1], 10);
        const end   = parseInt(gRangeMatch[2], 10);
 
        for (let i = start; i <= end; i++) {
          expanded.push(`G${String(i).padStart(2, "0")}`);
        }
      } else {
        const singleMatch = codePart.match(/^[A-Z]\d+[A-Z]\d+$|^G\d+$/);
        if (singleMatch) {
          expanded.push(codePart);
        }
      }
    }
 
  }
  return expanded;
}
 
// ─── Test Case Generator ───────
function generateTestCasesForCountry(
 
  market:  string,
 
  country: string,
 
  data:    CRSData
 
): TestCaseRow[] {
 
  const rows: TestCaseRow[] = [];
 
  const productCode = `${market}${shortProductName(data.productName)}`;
 
  // Expand NoOfPax ranges into individual codes, filtering out G-type group codes
 
  const noOfPaxList = data.noOfPax.length > 0
 
    ? expandNoOfPax(data.noOfPax).filter((code) => !code.startsWith("G"))
 
    : [""];
 
  // Format each region code with market prefix
 
  // e.g. ["DOM","EUH","WWX"] + market "DK" → ["DDOM","DEUH","DWWX"]
 
  const regionCodes = data.regionCode.length > 0
 
    ? data.regionCode.map((rc) => formatRegionCode(market, rc))
 
    : [""];
 
  const currency = getCurrencyForMarket(market, data.baseCurrencyForDRE);
 
  for (const plan of data.plans) {
 
    const scenarioName = buildScenarioName(data.productName, plan.planNameDRE);
 
    let counter = 1;
 
    // PlanCode: "P" + DRE name with underscore removed → e.g. CCL_OW → PCCLOW
 
    const planCode = `P${plan.planNameDRE.replace(/_/g, "")}`;
 
    // ItineraryType is derived FROM the plan itself — not looped independently
 
    // CCL_OW → "One Way" | CCL_RT → "Round Trip"
 
    const itineraryType = deriveItineraryType(plan.planNameDRE);
 
    for (const noOfPax of noOfPaxList) {
 
      for (const regionCode of regionCodes) {
 
        rows.push({
 
          ScenarioName:       scenarioName,
 
          TestCaseId:         buildTestCaseId(scenarioName, counter++),
 
          TestCaseType:       "POSITIVE",
 
          Market:             market,
 
          Country:            country,          // full country name — needed by DRE
 
          ProductCode:        productCode,
 
          PlanCode:           planCode,
 
          CoverType:          "",
 
          ItineraryType:      itineraryType,   // ← now correctly tied to the plan
 
          NoOfPax:            noOfPax,
 
          ApplicationDate:    "",
 
          TripDuration:       data.tripDuration    ?? "",
 
          LeadTime:           "",
 
          TravelCountries:    "",
 
          RegionCode:         regionCode,
 
          SubRegion:          "",
 
          BaseCurrencyForDRE: currency,
 
          TripCost:           "",
 
          BoardPoint:         "",
 
          OffPoint:           "",
 
          TravelerAge:        "",
 
          PriceTesting:       "",
 
          Tax:                "",
 
          ExpectedDREPremium: "",
 
        });
 
      }
 
    }
 
  }
 
  return rows;
 
}
 
 
 
// ─── Excel Writer ─────────────────────────────────────────────────────────────
 
async function writeExcelFile(
  rows:        TestCaseRow[],
  outputPath:  string
): Promise<void> {
 
  const workbook  = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Test Cases");
 
  // ── Column definitions ──
  worksheet.columns = [
    { header: "ScenarioName",       key: "ScenarioName",       width: 25 },
    { header: "TestCaseId",         key: "TestCaseId",         width: 25 },
    { header: "TestCaseType",       key: "TestCaseType",       width: 15 },
    { header: "Market",             key: "Market",             width: 10 },
    { header: "Country",            key: "Country",            width: 18 },
    { header: "ProductCode",        key: "ProductCode",        width: 15 },
    { header: "PlanCode",           key: "PlanCode",           width: 20 },
    { header: "CoverType",          key: "CoverType",          width: 12 },
    { header: "ItineraryType",      key: "ItineraryType",      width: 15 },
    { header: "NoOfPax",            key: "NoOfPax",            width: 35 },
    { header: "ApplicationDate",    key: "ApplicationDate",    width: 18 },
    { header: "TripDuration",       key: "TripDuration",       width: 15 },
    { header: "LeadTime",           key: "LeadTime",           width: 12 },
    { header: "TravelCountries",    key: "TravelCountries",    width: 18 },
    { header: "RegionCode",         key: "RegionCode",         width: 20 },
    { header: "SubRegion",          key: "SubRegion",          width: 15 },
    { header: "BaseCurrencyForDRE", key: "BaseCurrencyForDRE", width: 20 },
    { header: "TripCost",           key: "TripCost",           width: 12 },
    { header: "BoardPoint",         key: "BoardPoint",         width: 14 },
    { header: "OffPoint",           key: "OffPoint",           width: 12 },
    { header: "TravelerAge",        key: "TravelerAge",        width: 14 },
    { header: "PriceTesting",       key: "PriceTesting",       width: 14 },
    { header: "Tax",                key: "Tax",                width: 10 },
    { header: "ExpectedDREPremium", key: "ExpectedDREPremium", width: 20 },
 
  ];
 
  // ── Style header row ──
 
  const headerRow = worksheet.getRow(1);
  headerRow.eachCell((cell) => {
    cell.font = {
      name:  "Arial",
      bold:  true,
      color: { argb: "FFFFFFFF" },
      size:  11,
    };
 
    cell.fill = {
      type:    "pattern",
      pattern: "solid",
      fgColor: { argb: "FF2E75B6" },  // Professional blue
    };
 
    cell.alignment = {
      horizontal: "center",
      vertical:   "middle",
      wrapText:   true,
    };
 
    cell.border = {
      top:    { style: "thin" },
      left:   { style: "thin" },
      bottom: { style: "thin" },
      right:  { style: "thin" },
 
    };
 
  });
 
  headerRow.height = 30;
 
  // ── Add data rows ──
 
  rows.forEach((row, index) => {
    const dataRow = worksheet.addRow(row);
    const isEven  = index % 2 === 0;
 
    dataRow.eachCell({ includeEmpty: true }, (cell) => {
      cell.font = { name: "Arial", size: 10 };
      cell.fill = {
        type:    "pattern",
        pattern: "solid",
        fgColor: { argb: isEven ? "FFF2F7FC" : "FFFFFFFF" },  // Alternating rows
 
      };
 
      cell.alignment = { horizontal: "left", vertical: "middle" };
      cell.border = {
        top:    { style: "thin", color: { argb: "FFD0D0D0" } },
        left:   { style: "thin", color: { argb: "FFD0D0D0" } },
        bottom: { style: "thin", color: { argb: "FFD0D0D0" } },
        right:  { style: "thin", color: { argb: "FFD0D0D0" } },
 
      };
 
    });
 
    dataRow.height = 20;
 
  });
 
  // ── Freeze header row ──
 
  worksheet.views = [{ state: "frozen", ySplit: 1 }];
  await workbook.xlsx.writeFile(outputPath);
 
}
 
// ─── Main Export ──────────────────────────────────────────────────────────────
 
export async function generateTestCases(data: CRSData): Promise<void> {
 
  const outputDir = path.join("output", "testcases");
  await fs.promises.mkdir(outputDir, { recursive: true });
 
  for (const countryEntry of data.countries) {
    const { market, country } = countryEntry;
    const rows       = generateTestCasesForCountry(market, country, data);
    const fileName   = `${market}_${shortProductName(data.productName)}_TestCases.xlsx`;
    const outputPath = path.join(outputDir, fileName);
 
    await writeExcelFile(rows, outputPath);
 
    console.log(`Generated test cases for [${market}] ${country} → ${outputPath}`);
 
  }
 
  console.log(`\nAll test case files saved to: ${outputDir}`);
 
}
 