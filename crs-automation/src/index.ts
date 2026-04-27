import fs   from "fs";

import path from "path";

import { validateFile }            from "./validator";

import { parseDocument }           from "./parser";

import { extractCRSData, CRSData } from "./extractor";

import { generateTestCases }       from "./testCaseGenerator";

import { fillPremiums }            from "./premiumFiller";
 
const filePath = "C:\\Users\\yashi-pant\\Downloads\\test.docx";
 
// ─── Export to JSON ───────────────────────────────────────────────────────────
 
async function exportToJson(data: CRSData): Promise<void> {
 
  const baseName       = path.basename(data.documentName, path.extname(data.documentName));
 
  const outputFileName = `${baseName}_output.json`;
 
  const outputPath     = path.join("output", outputFileName);
 
  await fs.promises.mkdir("output", { recursive: true });
 
  await fs.promises.writeFile(outputPath, JSON.stringify(data, null, 2), "utf-8");
 
  console.log(`JSON exported to: ${outputPath}`);
 
}
 
// ─── Main ─────────────────────────────────────────────────────────────────────
 
async function main(): Promise<void> {

  const args = process.argv.slice(2);
  const fillOnly = args.includes("--fill-premiums");

  try {

    if (fillOnly) {

      // ── Premium-filler mode ─────────────────────────────────────────────
      // Reads existing *_TestCases.xlsx files, feeds each row into the DRE
      // Calculator (via Hyperformula), and writes back ExpectedDREPremium.
      //
      // Usage:  npx ts-node src/index.ts --fill-premiums
      // ────────────────────────────────────────────────────────────────────
      console.log("\n🔢 DRE Premium Filler");
      console.log("─────────────────────────────────────────");
      await fillPremiums();

    } else {

      // ── Full pipeline mode (default) ────────────────────────────────────

      // Step 1: Validate
      await validateFile(filePath);

      // Step 2: Parse
      console.log("\nExtracting content from document...");
      const parsedDoc = await parseDocument(filePath);

      // Step 3: Extract
      const crsData = extractCRSData(parsedDoc, filePath);

      // Step 4: Export JSON
      await exportToJson(crsData);

      // Step 5: Generate Excel test cases (one file per country)
      console.log("\nGenerating test case Excel files...");
      await generateTestCases(crsData);

      console.log("\nDone ✅");

    }

  } catch (error) {

    if (error instanceof Error) {
      console.error("\n❌ Error:", error.message);
    }

    process.exit(1);

  }

}

main();