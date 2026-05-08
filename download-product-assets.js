const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");

function normalizeWhitespace(value) {
  return String(value || "")
    .replace(/\s+/g, " ")
    .trim();
}

function extractCellText(cellValue) {
  if (cellValue === null || cellValue === undefined) return "";

  if (
    typeof cellValue === "string" ||
    typeof cellValue === "number" ||
    typeof cellValue === "boolean"
  ) {
    return String(cellValue).trim();
  }

  if (cellValue instanceof Date) {
    return "";
  }

  if (typeof cellValue === "object") {
    if (typeof cellValue.text === "string") {
      return cellValue.text.trim();
    }

    if (Array.isArray(cellValue.richText)) {
      return cellValue.richText
        .map((part) => part.text || "")
        .join("")
        .trim();
    }

    if (
      typeof cellValue.result === "string" ||
      typeof cellValue.result === "number" ||
      typeof cellValue.result === "boolean"
    ) {
      return String(cellValue.result).trim();
    }
  }

  return "";
}

function getDateStamp() {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, "0");
  const day = String(now.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function sanitizeFolderName(value) {
  return String(value || "")
    .trim()
    .replace(/[<>:"/\\|?*\u0000-\u001F]/g, "_")
    .replace(/\.+$/g, "")
    .slice(0, 150);
}

function extractUrls(text) {
  const input = String(text || "");
  const matches = input.match(/https?:\/\/[^\s|]+/gi) || [];
  const cleaned = [];

  for (const value of matches) {
    const trimmed = value.replace(/[),.;]+$/g, "");
    try {
      const parsed = new URL(trimmed);
      cleaned.push(parsed.href);
    } catch (error) {
      // skip malformed URL
    }
  }

  return Array.from(new Set(cleaned));
}

function getFilenameFromUrl(urlValue, fallbackIndex) {
  try {
    const parsed = new URL(urlValue);
    const pathname = parsed.pathname || "";
    const base = path.basename(pathname);
    const decoded = decodeURIComponent(base || "").trim();
    if (decoded) return decoded;
  } catch (error) {
    // ignore and use fallback
  }

  return `asset-${fallbackIndex}`;
}

async function downloadFile(urlValue, destinationPath) {
  const response = await fetch(urlValue);
  if (!response.ok) {
    throw new Error(`HTTP ${response.status} ${response.statusText}`);
  }

  const arrayBuffer = await response.arrayBuffer();
  const buffer = Buffer.from(arrayBuffer);
  await fs.promises.writeFile(destinationPath, buffer);
}

async function main() {
  const excelPathArg = process.argv[2];
  if (!excelPathArg) {
    console.log("Usage: node download-product-assets.js ./skus.xlsx");
    process.exitCode = 1;
    return;
  }

  const excelPath = path.resolve(process.cwd(), excelPathArg);
  const dateStamp = getDateStamp();
  const outputRoot = path.join(process.cwd(), `new_products_${dateStamp}`);
  const errorLogPath = path.join(outputRoot, "download_errors.txt");

  await fs.promises.mkdir(outputRoot, { recursive: true });

  console.log(`Reading Excel: ${excelPath}`);
  console.log(`Output folder: ${outputRoot}`);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(excelPath);

  const worksheet = workbook.worksheets[0];
  if (!worksheet) {
    throw new Error("No worksheet found in Excel file.");
  }

  const headerRow = worksheet.getRow(1);
  let vendorPartNoCol = null;
  let templatesSpecsCol = null;
  let imagePathsCol = null;

  headerRow.eachCell((cell, colNumber) => {
    const header = normalizeWhitespace(extractCellText(cell.value));
    if (header === "vendor_partno") vendorPartNoCol = colNumber;
    if (header === "Templates/Specs") templatesSpecsCol = colNumber;
    if (header === "image_paths") imagePathsCol = colNumber;
  });

  if (!vendorPartNoCol) {
    vendorPartNoCol = 1;
    console.warn('Header "vendor_partno" not found. Falling back to column 1 (A).');
  }
  if (!templatesSpecsCol) {
    templatesSpecsCol = 8;
    console.warn(
      'Header "Templates/Specs" not found. Falling back to column 8 (H).'
    );
  }
  if (!imagePathsCol) {
    imagePathsCol = 9;
    console.warn('Header "image_paths" not found. Falling back to column 9 (I).');
  }

  const errorLines = [];
  let totalRows = 0;
  let totalDownloaded = 0;
  let totalSkippedDuplicates = 0;

  for (let rowNumber = 2; rowNumber <= worksheet.rowCount; rowNumber++) {
    const row = worksheet.getRow(rowNumber);
    const vendorPartNo = sanitizeFolderName(
      extractCellText(row.getCell(vendorPartNoCol).value)
    );

    if (!vendorPartNo) {
      continue;
    }

    totalRows += 1;
    const productFolder = path.join(outputRoot, vendorPartNo);
    await fs.promises.mkdir(productFolder, { recursive: true });

    const templatesText = templatesSpecsCol
      ? extractCellText(row.getCell(templatesSpecsCol).value)
      : "";
    const imagePathsText = imagePathsCol
      ? extractCellText(row.getCell(imagePathsCol).value)
      : "";

    const productUrls = Array.from(
      new Set([...extractUrls(templatesText), ...extractUrls(imagePathsText)])
    );

    if (!productUrls.length) {
      console.log(`[${vendorPartNo}] No asset URLs found.`);
      continue;
    }

    console.log(`[${vendorPartNo}] Found ${productUrls.length} unique asset URL(s).`);

    const seenFilenames = new Set();
    let index = 1;

    for (const assetUrl of productUrls) {
      let filename = getFilenameFromUrl(assetUrl, index);
      let targetPath = path.join(productFolder, filename);

      if (seenFilenames.has(filename) || fs.existsSync(targetPath)) {
        const parsed = path.parse(filename);
        let suffix = 2;
        while (seenFilenames.has(filename) || fs.existsSync(targetPath)) {
          filename = `${parsed.name}_${suffix}${parsed.ext}`;
          targetPath = path.join(productFolder, filename);
          suffix += 1;
        }
        totalSkippedDuplicates += 1;
      }

      seenFilenames.add(filename);

      try {
        console.log(`  Downloading: ${assetUrl}`);
        await downloadFile(assetUrl, targetPath);
        totalDownloaded += 1;
      } catch (error) {
        const line = `[${vendorPartNo}] ${assetUrl} -> ${error.message}`;
        errorLines.push(line);
        console.error(`  Failed: ${line}`);
      }

      index += 1;
    }
  }

  if (errorLines.length) {
    await fs.promises.writeFile(
      errorLogPath,
      `${errorLines.join("\n")}\n`,
      "utf8"
    );
    console.log(`Errors logged to: ${errorLogPath}`);
  } else {
    console.log("No download errors.");
  }

  console.log("Done.");
  console.log(`Processed products: ${totalRows}`);
  console.log(`Downloaded files: ${totalDownloaded}`);
  console.log(`Renamed duplicate filenames: ${totalSkippedDuplicates}`);
}

main().catch((error) => {
  console.error(`Fatal error: ${error.message}`);
  process.exitCode = 1;
});
