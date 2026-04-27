// ─── DRE Calculator Configuration ────────────────────────────────────────────
//
// IMPORTANT: Open the DRE Calculator .xlsm and confirm every cell address below
// before running the premium filler. Wrong addresses will produce incorrect
// premiums or errors.
//
// Cell address format: Excel-style e.g. "B5" (column letter + row number).
// Sheet names must exactly match the tab names in the workbook.
// ─────────────────────────────────────────────────────────────────────────────

export interface DreCellAddress {
  sheet: string;
  cell:  string;
}

export interface DreConfig {
  // Absolute or project-relative path to the DRE Calculator .xlsm file
  xlsmPath: string;

  // ── Step 1 inputs ──────────────────────────────────────────────────────────
  // The sheet that contains all Step 1 / Step 2 input cells
  inputSheet: string;

  // Origin Market — country name entered here triggers base-rate VLOOKUP
  originMarketCell: string;

  // Product / Plan name
  productCell: string;

  // ── Step 2 multiplier inputs ───────────────────────────────────────────────
  tripDurationCell:  string;  // e.g. number of days
  flightCostCell:    string;  // trip cost / flight cost
  timeToFlyCell:     string;  // time-to-fly (hours in air)
  hhcCell:           string;  // HHC (traveller age bracket or HHC code)
  destinationCell:   string;  // destination / region code
  priceTestingCell:  string;  // price-testing flag or multiplier

  // ── Step 4 output ─────────────────────────────────────────────────────────
  // Sheet and cell where DRE writes the final computed premium
  premiumOutputSheet: string;
  premiumOutputCell:  string;

  // ── Reference / lookup sheets ─────────────────────────────────────────────
  // List any additional sheet names the DRE workbook contains so they are
  // loaded into Hyperformula (e.g. base-rate tables, region tables, coverage
  // tables). Formulas that VLOOKUP into these sheets will resolve correctly.
  supportingSheets: string[];
}

// ─────────────────────────────────────────────────────────────────────────────
// ⚠️  EDIT EVERYTHING BELOW to match your actual DRE Calculator workbook.
// ─────────────────────────────────────────────────────────────────────────────

export const DRE_CONFIG: DreConfig = {
  // ⚠️  Set this to the absolute path of your DRE Calculator .xlsm file.
  xlsmPath: "C:\\Users\\yashi-pant\\crs-automation\\src\\dre.xlsm",

  // ── Step 1 inputs (confirmed from DRE Calculation Steps sheet) ───────────
  inputSheet:       "DRE Calculation Steps",
  originMarketCell: "D7",   // full country name e.g. "Austria"
  productCell:      "D8",   // plan name e.g. "CMP_RT"

  // ── Step 2 multiplier inputs ───────────────────────────────────────────────
  //   Row 13 → "Trip Duration (must be between 2-30)"       → B13
  // ── Step 2 multiplier inputs ───────────────────────────────────────────────
  tripDurationCell: "D13",  // trip duration in days (integer)
  flightCostCell:   "D16",  // ticket / trip cost (nearest integer)
  timeToFlyCell:    "D15",  // time to fly in hours
  destinationCell:  "D17",  // destination/region code e.g. "EUX"
  hhcCell:          "D18",  // HHC code e.g. "A1C4"
  priceTestingCell: "D19",  // price testing %

  // ── Step 4 output ─────────────────────────────────────────────────────────
  premiumOutputSheet: "DRE Calculation Steps",
  premiumOutputCell:  "F36",  // "Final Premium (no Tax or Stamp)"

  // ── All sheet tabs loaded into Hyperformula for cross-sheet VLOOKUP ───────
  //   (Taken from the actual workbook tabs shown in the error message)
  supportingSheets: [
    "Benefits",
    "Limit Ded AgeCap",
    "BaseRates",
    "TripDuration",
    "FlightCost",
    "TimeToFly",
    "HHC",
    "Destination",
    "TestingPricing",
    "MinRate",
    "Tax",
    "Price Testing Rates",
    "Rate Comparison Product2",
    "Overall Rate Comparison",
    "change chart",
    "Distribution",
    "distbandEU",
    "distbandWW",
    "Benchmarks",
    "Expedia Cancel",
    "Expedia Comp",
    "DRE Calculation Steps burn",
    "BurnTripDuration",
    "BurnFlightCost",
    "BurnTimeToFly",
    "BurnHHC",
    "BurnDestination",
    "exh",
    "Stat Lines",
    "Products",
    "Sheet1",
  ],
};
