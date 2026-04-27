import officeParser from "officeparser";
 
 
interface DocMetadata {
  author: string;
  lastModifiedBy: string;
  created: string;
  modified: string;
}
 
interface DocNode {
  type: string;
  text?: string;
  children?: DocNode[];
  metadata?: Record<string, unknown>;
}
 
export interface ParsedDocument {
  type: string;
  metadata: DocMetadata;
  content: DocNode[];
  attachments: unknown[];
}
 
function isValidParsedDocument(value: unknown): value is ParsedDocument {
  return (
    typeof value === "object" &&
    value !== null &&
    "content" in value &&
    Array.isArray((value as ParsedDocument).content)
  );
 
}
 
export async function parseDocument(filePath: string): Promise<ParsedDocument> {
  try {
    const result: unknown = await officeParser.parseOffice(filePath);
    if (!result) {
      throw new Error("Document appears to be empty. No content could be extracted.");
    }
 
    const parsed: unknown = typeof result === "string"
      ? JSON.parse(result)
      : result;
 
    if (!isValidParsedDocument(parsed)) {
      throw new Error("Document structure is invalid or unrecognized.");
    }
    return parsed;
 
  } catch (error) {
    if (error instanceof Error) {
      throw new Error(`Failed to parse document: ${error.message}`);
    }
    throw new Error("An unexpected error occurred while parsing the document.");
  }
 
}
 