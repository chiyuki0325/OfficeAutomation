import { pinyin } from "pinyin";

/**
 * Generate a document ID from a filename (without extension).
 *
 * Rules:
 * 1. Convert Chinese characters to pinyin (normal style, no tone)
 * 2. Lowercase everything
 * 3. Replace spaces with hyphens
 * 4. Strip all non-alphanumeric characters except hyphens
 * 5. Collapse multiple hyphens into one
 * 6. Trim leading/trailing hyphens
 */
export function generateDocId(name: string): string {
  // Convert Chinese to pinyin
  const pinyinResult = pinyin(name, {
    style: "normal", // No tone marks
    mode: "normal",
  });

  // Flatten and join
  const converted = pinyinResult.map((py) => py[0]).join(" ");

  return converted
    .toLowerCase()
    .replace(/\s+/g, "-") // spaces to hyphens
    .replace(/[^a-z0-9-]/g, "") // strip non-alphanumeric except hyphens
    .replace(/-+/g, "-") // collapse multiple hyphens
    .replace(/^-|-$/g, ""); // trim leading/trailing hyphens
}
