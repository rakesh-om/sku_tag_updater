import 'dotenv/config';
import axios from 'axios';
import XLSX from 'xlsx';
import fs from 'fs';
import path from 'path';
import { dirname } from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);

// ================== Shopify Config ==================
const SHOPIFY_STORE = process.env.SHOPIFY_STORE_DOMAIN;
const ACCESS_TOKEN = process.env.SHOPIFY_ACCESS_TOKEN;

// ================== File Paths ==================
const INPUT_EXCEL = path.join(__dirname, './excelsheet/customers.xlsx');
const LOG_FILE = path.join(__dirname, './loggerInfo.txt');

// ================== Initialize ==================
console.log("🚀 Starting Shopify SKU tag updater...");
console.log("📂 Reading Excel file:", INPUT_EXCEL);
fs.writeFileSync(LOG_FILE, '', 'utf8'); // Clear previous log

// ================== Helper Functions ==================
const normalizeSKU = sku => {
  if (!sku) return '';
  return sku
    .toString()
    .replace(/&#10;/g, ' ')    // Remove Excel newline entities
    .replace(/[\r\n]+/g, ' ')  // Remove newlines
    .replace(/\u00A0/g, ' ')   // Non-breaking spaces
    .replace(/"/g, '')          // Remove quotes
    .replace(/\s+/g, ' ')       // Multiple spaces → single
    .trim();
};

const getBaseSKU = sku => {
  if (!sku) return '';
  let cleaned = normalizeSKU(sku);
  cleaned = cleaned.replace(/\s*\([^\)]*\)\s*$/, ''); // Remove last ( ... )
  return cleaned.trim();
};

// Add a wait function for rate limiting
const wait = ms => new Promise(resolve => setTimeout(resolve, ms));

// ================== Read SKU Data from Excel ==================
const workbook = XLSX.readFile(INPUT_EXCEL);
const sheetName = workbook.SheetNames[0];

// Corrected logic to read Excel data:
// Use `header` with a column array and `range: 1` to skip the header row.
const excelData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
  header: ["SKU", "Tag"],
  range: 1,
  blankrows: false
});

const skuMap = new Map();
excelData.forEach(row => {
  const normalizedSKU = normalizeSKU(row.SKU);
  const tag = row.Tag?.toString().trim();
  if (normalizedSKU && tag) {
    skuMap.set(normalizedSKU, tag);
  }
});

console.log(`✅ Total SKUs to process: ${skuMap.size}`);
fs.appendFileSync(LOG_FILE, `Total SKUs to process: ${skuMap.size}\n`);

// ================== Fetch All Shopify Products ==================
async function fetchAllProducts() {
  let products = [];
  let url = `https://${SHOPIFY_STORE}/admin/api/2025-01/products.json?limit=250`;
  const RETRY_DELAY = 1000; // 1 second
  const MAX_RETRIES = 5;

  try {
    while (url) {
      console.log("🌐 Fetching products from:", url);
      let retries = 0;
      let data, headers;

      while (retries < MAX_RETRIES) {
        try {
          const response = await axios.get(url, {
            headers: { 'X-Shopify-Access-Token': ACCESS_TOKEN }
          });
          data = response.data;
          headers = response.headers;
          break; // Success, break out of retry loop
        } catch (err) {
          if (err.response && err.response.status === 429) {
            console.warn(`⚠️ Rate limit hit. Retrying in ${RETRY_DELAY}ms...`);
            await wait(RETRY_DELAY);
            retries++;
          } else {
            console.error('❌ Error fetching products:', err.response?.data || err.message);
            process.exit(1);
          }
        }
      }

      if (retries === MAX_RETRIES) {
        console.error('❌ Max retries reached. Exiting.');
        process.exit(1);
      }

      products = products.concat(data.products);

      const linkHeader = headers['link'];
      url = linkHeader && linkHeader.includes('rel="next"')
        ? (linkHeader.match(/<([^>]+)>; rel="next"/)?.[1] || null)
        : null;
      
      // Add a small delay between requests to avoid hitting rate limits
      if (url) {
          await wait(500); // 500ms delay
      }
    }
  } catch (err) {
    console.error('❌ Error fetching products:', err.response?.data || err.message);
    process.exit(1);
  }

  console.log(`📊 Total products fetched: ${products.length}`);
  return products;
}

// ================== Update Product Tags ==================
async function updateProductTags(productId, tags) {
  const RETRY_DELAY = 1000;
  const MAX_RETRIES = 5;

  let retries = 0;
  while (retries < MAX_RETRIES) {
    try {
      await axios.put(
        `https://${SHOPIFY_STORE}/admin/api/2025-01/products/${productId}.json`,
        { product: { id: productId, tags: tags.join(', ') } },
        { headers: { 'X-Shopify-Access-Token': ACCESS_TOKEN } }
      );
      return true; // Success
    } catch (err) {
      if (err.response && err.response.status === 429) {
        console.warn(`⚠️ Rate limit hit for product ${productId}. Retrying in ${RETRY_DELAY}ms...`);
        await wait(RETRY_DELAY);
        retries++;
      } else {
        console.error(`❌ Failed to update product ${productId}:`, err.response?.data || err.message);
        return false; // Other error, don't retry
      }
    }
  }
  console.error(`❌ Max retries reached for product ${productId}. Skipping update.`);
  return false;
}

// ================== Main Processing ==================
async function processSKUTags() {
  console.log('⏳ Fetching all Shopify products...');
  const products = await fetchAllProducts();
  fs.appendFileSync(LOG_FILE, `Total products fetched from Shopify: ${products.length}\n`);

  let updatedCount = 0, missingCount = 0;
  const missingSKUs = [];
  const updatedSKUs = [];

  console.log("⚙️ Starting SKU processing...");
  const totalSkus = skuMap.size;
  let processedCount = 0;

  for (const [excelSKU, expectedTag] of skuMap.entries()) {
    processedCount++;
    console.log(`\n🔍 Processing SKU: ${excelSKU} (${processedCount}/${totalSkus})`);
    let found = false;

    for (const product of products) {
      const variants = product.variants || [];
      for (const variant of variants) {
        if (normalizeSKU(variant.sku) === excelSKU || getBaseSKU(variant.sku) === excelSKU) {
          found = true;
          const currentTags = product.tags?.split(',').map(t => t.trim()) || [];

          if (currentTags.includes(expectedTag)) {
            console.log(`✅ SKU ${variant.sku} already has tag: ${expectedTag}`);
            updatedSKUs.push({ SKU: variant.sku, Tag: expectedTag, ProductID: product.id, Status: 'Already Exists' });
          } else {
            currentTags.push(expectedTag);
            if (await updateProductTags(product.id, currentTags)) {
              console.log(`🔄 SKU ${variant.sku} tag updated: ${expectedTag}`);
              updatedCount++;
              updatedSKUs.push({ SKU: variant.sku, Tag: expectedTag, ProductID: product.id, Status: 'Updated' });
            }
          }
        }
      }
    }

    if (!found) {
      console.log(`❌ SKU not found in Shopify: ${excelSKU}`);
      missingSKUs.push({ SKU: excelSKU, Tag: expectedTag });
      missingCount++;
    }
  }

  // Write missing SKUs
  if (missingSKUs.length) {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(missingSKUs), 'Missing_SKUs');
    const filePath = path.join(__dirname, './excelsheet/missing_skus.xlsx');
    XLSX.writeFile(wb, filePath);
    console.log(`⚠️ Missing SKUs saved to: ${filePath}`);
  }

  // Write updated SKUs
  if (updatedSKUs.length) {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(updatedSKUs), 'Updated_SKUs');
    const filePath = path.join(__dirname, './excelsheet/updated_skus.xlsx');
    XLSX.writeFile(wb, filePath);
    console.log(`✅ Updated SKUs saved to: ${filePath}`);
  }

  console.log(`
📊 Summary:
Total SKUs processed: ${skuMap.size}
SKUs not found: ${missingCount}
SKUs updated: ${updatedCount}
`);
  fs.appendFileSync(LOG_FILE, `Summary: Total processed: ${skuMap.size}, Not found: ${missingCount}, Updated: ${updatedCount}\n`);
  console.log("📝 Detailed log saved to:", LOG_FILE);
}

// ================== Execute ==================
processSKUTags();