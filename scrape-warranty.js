const path = require("path");
const { chromium } = require("playwright");
const ExcelJS = require("exceljs");

const INPUT_XLSX = path.join(__dirname, "skus.xlsx");
const OUTPUT_XLSX = path.join(__dirname, "warranty-results.xlsx");

function normalizeWhitespace(value) {
  return String(value || "")
    .replace(/\s+/g, " ")
    .trim();
}

function extractCellText(cellValue) {
  if (cellValue === null || cellValue === undefined) return "";

  if (typeof cellValue === "string" || typeof cellValue === "number" || typeof cellValue === "boolean") {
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

    if (typeof cellValue.hyperlink === "string" && typeof cellValue.text === "string") {
      return cellValue.text.trim();
    }

    return "";
  }

  return "";
}

async function readSkusFromExcel(filePath) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const worksheet = workbook.worksheets[0];
  if (!worksheet) {
    throw new Error("No worksheet found in input Excel file.");
  }

  const headerRow = worksheet.getRow(1);
  let skuColumnIndex = null;

  headerRow.eachCell((cell, colNumber) => {
    const headerText = normalizeWhitespace(extractCellText(cell.value)).toLowerCase();
    if (headerText === "vendor_partno") {
      skuColumnIndex = colNumber;
    }
  });

  if (!skuColumnIndex) {
    throw new Error('Column "vendor_partno" was not found in the Excel file.');
  }

  const skus = [];

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;

    const rawValue = row.getCell(skuColumnIndex).value;
    const sku = normalizeWhitespace(extractCellText(rawValue));

    if (!sku) return;

    skus.push(sku);
  });

  return skus;
}

async function clickDetailsTab(page) {
  const selectors = [
    "text=Details",
    "a:has-text('Details')",
    "button:has-text('Details')",
    '[role="tab"]:has-text("Details")',
  ];

  for (const selector of selectors) {
    const locator = page.locator(selector).first();

    try {
      if (await locator.count()) {
        await locator.click({ timeout: 5000 });
        await page.waitForTimeout(1200);
        return true;
      }
    } catch (error) {
      // try next selector
    }
  }

  return false;
}

async function clickShippingTab(page) {
  const selectors = [
    "text=Shipping",
    "a:has-text('Shipping')",
    "button:has-text('Shipping')",
    '[role="tab"]:has-text("Shipping")',
    'a[href="#collapseShippingInfo1"]',
  ];

  for (const selector of selectors) {
    const locator = page.locator(selector).first();

    try {
      if (await locator.count()) {
        await locator.click({ timeout: 5000 });
        await page.waitForTimeout(1200);
        return true;
      }
    } catch (error) {
      // try next selector
    }
  }

  return false;
}

async function clickTemplatesSpecsTab(page) {
  const selectors = [
    'a[href="#collapseTemplatesInstruc2"]',
    "a:has-text('Templates/Specs')",
    "button:has-text('Templates/Specs')",
    '[role="tab"]:has-text("Templates/Specs")',
    "text=Templates/Specs",
  ];

  for (const selector of selectors) {
    const locator = page.locator(selector).first();

    try {
      if (await locator.count()) {
        await locator.click({ timeout: 5000 });
        await page.waitForTimeout(1200);
        return true;
      }
    } catch (error) {
      // try next selector
    }
  }

  return false;
}

async function clickImagesTab(page) {
  const selectors = [
    'a[href="#images"]',
    'a[data-toggle="tab"][href="#images"]',
    "a:has-text('Images')",
    "button:has-text('Images')",
    '[role="tab"]:has-text("Images")',
    "text=Images",
  ];

  for (const selector of selectors) {
    const locator = page.locator(selector).first();

    try {
      if (await locator.count()) {
        await locator.click({ timeout: 5000 });
        await page.waitForTimeout(1200);
        return true;
      }
    } catch (error) {
      // try next selector
    }
  }

  return false;
}

async function extractWarranty(page, sku) {
  const url = `https://www.showdowndisplays.com/Product/Select?Sku=${encodeURIComponent(sku)}`;

  await page.goto(url, {
    waitUntil: "domcontentloaded",
    timeout: 60000,
  });

  await page.waitForTimeout(2000);
  await clickDetailsTab(page);

  const leadTimeQtyTab1 = await page.evaluate(() => {
    const clean = (text) => String(text || "").replace(/\s+/g, " ").trim();
    const table = document.querySelector("table.leadtime-table");
    if (!table) return "";

    const firstQtyValue = table.querySelector("thead tr td:nth-child(2)");
    return clean(firstQtyValue?.textContent || "");
  });

  const leadTimeDaysTab1 = await page.evaluate(() => {
    const clean = (text) => String(text || "").replace(/\s+/g, " ").trim();
    const table = document.querySelector("table.leadtime-table");
    if (!table) return "";

    const firstDaysValue = table.querySelector("tbody tr td:nth-child(2)");
    return clean(firstDaysValue?.textContent || "");
  });

  const scrapeDescription = await page.evaluate(() => {
    const clean = (text) => String(text || "").replace(/\s+/g, " ").trim();

    const detailsSelectors = [
      "#collapseProductOverview",
      '[aria-labelledby="headingProductOverview"]',
      ".product-tabs-body .panel-body",
    ];

    for (const selector of detailsSelectors) {
      const container = document.querySelector(selector);
      if (!container) continue;

      const text = clean(container.textContent || "");
      if (text) return text;
    }

    return "";
  });

  const highlights = await page.evaluate(() => {
    const clean = (text) => String(text || "").replace(/\s+/g, " ").trim();

    const collectFromList = (ul) => {
      if (!ul) return [];
      return Array.from(ul.querySelectorAll(":scope > li"))
        .map((li) => clean(li.textContent))
        .filter(Boolean);
    };

    const desc = document.querySelector("p.product-description");
    if (desc) {
      let next = desc.nextElementSibling;
      while (next && next.tagName !== "UL") {
        next = next.nextElementSibling;
      }
      const items = collectFromList(next);
      if (items.length) return items.join(" | ");
    }

    const indicator = document.querySelector("h4.indicatorh4");
    if (indicator) {
      const container = indicator.closest("div");
      if (container) {
        const ul = container.querySelector("ul");
        const items = collectFromList(ul);
        if (items.length) return items.join(" | ");
      }
    }

    return "";
  });

  await clickShippingTab(page);

  const shippingText = await page.evaluate(() => {
    const clean = (text) => String(text || "").replace(/\s+/g, " ").trim();

    const shippingSelectors = [
      "#collapseShippingInfo1",
      '[aria-labelledby="headingShippingInfo1"]',
      ".product-tabs-body .panel-body",
    ];

    for (const selector of shippingSelectors) {
      const container = document.querySelector(selector);
      if (!container) continue;

      const text = clean(container.textContent || "");
      if (text) return text;
    }

    return "";
  });

  await clickTemplatesSpecsTab(page);

  const templatesSpecs = await page.evaluate(() => {
    const clean = (text) => String(text || "").replace(/\s+/g, " ").trim();

    const containerSelectors = [
      "#collapseTemplatesInstruc2",
      '[aria-labelledby="headingTemplatesInstruc2"]',
    ];

    let container = null;
    for (const selector of containerSelectors) {
      container = document.querySelector(selector);
      if (container) break;
    }

    if (!container) return "";

    const anchors = Array.from(container.querySelectorAll("a[href]")).filter((a) => {
      const href = (a.getAttribute("href") || "").trim();
      if (!href) return false;
      if (href.startsWith("#")) return false;
      if (href.toLowerCase().startsWith("javascript:")) return false;
      return true;
    });

    const seen = new Set();
    const items = [];

    for (const a of anchors) {
      const label = clean(a.textContent) || clean(a.getAttribute("title") || "");
      const url = a.href;
      const key = `${label}::${url}`;
      if (seen.has(key)) continue;
      seen.add(key);
      items.push(label ? `${label}: ${url}` : url);
    }

    return items.join(" | ");
  });

  await clickImagesTab(page);

  const imagePaths = await page.evaluate(() => {
    const clean = (text) => String(text || "").replace(/\s+/g, " ").trim();
    const toAbsolute = (value) => {
      if (!value) return "";
      try {
        return new URL(value, window.location.origin).href;
      } catch (error) {
        return "";
      }
    };

    const containerSelectors = [
      "#images",
      '[aria-labelledby="images-tab"]',
      '[aria-controls="images"]',
    ];

    let container = null;
    for (const selector of containerSelectors) {
      container = document.querySelector(selector);
      if (container) break;
    }

    if (!container) return "";

    const values = new Set();

    const imageNodes = Array.from(container.querySelectorAll("img[src]"));
    for (const img of imageNodes) {
      const raw = clean(img.getAttribute("src"));
      const absolute = toAbsolute(raw);
      if (absolute) values.add(absolute);
    }

    const linkNodes = Array.from(container.querySelectorAll("a[href]"));
    for (const a of linkNodes) {
      const href = clean(a.getAttribute("href"));
      if (!href || href.startsWith("#") || href.toLowerCase().startsWith("javascript:")) continue;

      const absolute = toAbsolute(href);
      if (!absolute) continue;

      const lower = absolute.toLowerCase();
      if (
        lower.includes(".jpg") ||
        lower.includes(".jpeg") ||
        lower.includes(".png") ||
        lower.includes(".gif") ||
        lower.includes(".webp") ||
        lower.includes(".bmp") ||
        lower.includes(".svg")
      ) {
        values.add(absolute);
      }
    }

    return Array.from(values).join(" | ");
  });

  const warrantyText = await page.evaluate(() => {
    const clean = (text) => String(text || "").replace(/\s+/g, " ").trim();

    const headers = Array.from(document.querySelectorAll("li.productTabsHeader"));

    for (const headerLi of headers) {
      const h4 = headerLi.querySelector("h4");
      if (!h4) continue;

      const title = clean(h4.textContent).toLowerCase();

      if (title === "warranty") {
        let next = headerLi.nextElementSibling;

        while (next) {
          if (
            next.matches("li") &&
            !next.classList.contains("productTabsHeader")
          ) {
            const text = clean(next.textContent);
            if (text) return text;
          }

          if (next.matches("li.productTabsHeader")) {
            break;
          }

          next = next.nextElementSibling;
        }
      }
    }

    return "";
  });

  return {
    sku,
    url,
    lead_time_qty_tab_1: leadTimeQtyTab1,
    lead_time_days_tab_1: leadTimeDaysTab1,
    scrape_description: scrapeDescription,
    highlights,
    shipping: shippingText,
    templates_specs: templatesSpecs,
    image_paths: imagePaths,
    warranty: warrantyText,
    status: warrantyText ? "success" : "not-found",
    error: "",
  };
}

async function saveResultsToExcel(results, filePath) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Warranty Results");

  sheet.columns = [
    { header: "vendor_partno", key: "sku", width: 20 },
    { header: "url", key: "url", width: 65 },
    { header: "lead_time_qty_tab_1", key: "lead_time_qty_tab_1", width: 22 },
    { header: "lead_time_days_tab_1", key: "lead_time_days_tab_1", width: 22 },
    { header: "scrape_description", key: "scrape_description", width: 140 },
    { header: "highlights", key: "highlights", width: 100 },
    { header: "shipping", key: "shipping", width: 120 },
    { header: "Templates/Specs", key: "templates_specs", width: 120 },
    { header: "image_paths", key: "image_paths", width: 120 },
    { header: "warranty", key: "warranty", width: 120 },
    { header: "status", key: "status", width: 18 },
    { header: "error", key: "error", width: 40 },
  ];

  for (const item of results) {
    sheet.addRow({
      sku: item.sku || "",
      url: item.url || "",
      lead_time_qty_tab_1: item.lead_time_qty_tab_1 || "",
      lead_time_days_tab_1: item.lead_time_days_tab_1 || "",
      scrape_description: item.scrape_description || "",
      highlights: item.highlights || "",
      shipping: item.shipping || "",
      templates_specs: item.templates_specs || "",
      image_paths: item.image_paths || "",
      warranty: item.warranty || "",
      status: item.status || "",
      error: item.error || "",
    });
  }

  sheet.getRow(1).font = { bold: true };

  sheet.eachRow((row) => {
    row.alignment = { vertical: "top", wrapText: true };
  });

  for (let i = 2; i <= sheet.rowCount; i++) {
    const statusCell = sheet.getRow(i).getCell(11);
    const statusValue = String(statusCell.value || "").toLowerCase();

    if (statusValue === "success") {
      statusCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "C6EFCE" },
      };
    } else if (statusValue === "not-found") {
      statusCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFF2CC" },
      };
    } else if (statusValue === "error") {
      statusCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "F4CCCC" },
      };
    }
  }

  sheet.autoFilter = {
    from: "A1",
    to: "L1",
  };

  await workbook.xlsx.writeFile(filePath);
}

async function main() {
  const skus = await readSkusFromExcel(INPUT_XLSX);

  if (!skus.length) {
    throw new Error("No SKUs found in the vendor_partno column.");
  }

  console.log(`Found ${skus.length} SKUs.`);

  let browser;

  try {
    browser = await chromium.launch({
      headless: false,
    });

    const page = await browser.newPage({
      viewport: { width: 1440, height: 900 },
    });

    const results = [];

    for (const sku of skus) {
      try {
        console.log(`Processing SKU: ${sku}`);

        const result = await extractWarranty(page, sku);
        results.push(result);

        console.log(`[${result.status}] ${sku}`);

        await page.waitForTimeout(1200);
      } catch (error) {
        results.push({
          sku,
          url: `https://www.showdowndisplays.com/Product/Select?Sku=${encodeURIComponent(sku)}`,
          lead_time_qty_tab_1: "",
          lead_time_days_tab_1: "",
          scrape_description: "",
          highlights: "",
          shipping: "",
          templates_specs: "",
          image_paths: "",
          warranty: "",
          status: "error",
          error: error.message,
        });

        console.error(`Error for SKU ${sku}: ${error.message}`);
      }
    }

    await saveResultsToExcel(results, OUTPUT_XLSX);
    console.log(`Excel saved: ${OUTPUT_XLSX}`);
  } finally {
    if (browser) {
      try {
        await browser.close();
      } catch (closeError) {
        console.error("Failed to close browser:", closeError.message);
      }
    }
  }
}

main().catch((error) => {
  console.error("Fatal error:", error.message);
  process.exitCode = 1;
});
