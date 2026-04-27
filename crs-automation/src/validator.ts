import fs from "fs";
import path from "path";
 
const ALLOWED_EXTENSIONS: Set<string> = new Set([".doc", ".docx"]);
 
export async function validateFile(filePath: string): Promise<void> {
  if (!filePath || filePath.trim() === "") {
    throw new Error("Invalid input. Please provide a valid .doc or .docx file path.");
  }
 
  try {
    await fs.promises.access(filePath, fs.constants.F_OK);
  } catch {
    throw new Error(`File not found: "${filePath}". Please check the path and try again.`);
  }
 
  const extension = path.extname(filePath).toLowerCase();
  if (!ALLOWED_EXTENSIONS.has(extension)) {
    throw new Error(`Invalid file type: "${extension}". Only .doc and .docx files are allowed.`);
  }
 
  console.log(`File validated successfully: "${filePath}"`);
}
 
 
 