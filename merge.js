const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');
const { parse } = require('csv-parse/sync');
const { stringify } = require('csv-stringify/sync');

// ─── Config ───────────────────────────────────────────────────────────────────
const SHOPIFY_CSV   = path.join(__dirname, 'input/products_export_1.csv');
const DEMO_XLSX     = path.join(__dirname, 'input/demo_products_50.xlsx');
const OUTPUT_CSV    = path.join(__dirname, 'output/products_merged.csv');
const SHEET_NAME    = 'Demo Products';
// ──────────────────────────────────────────────────────────────────────────────

function readShopifyCSV(filePath) {
  const content = fs.readFileSync(filePath, 'utf8');
  return parse(content, { columns: true, skip_empty_lines: true });
}

function readDemoXLSX(filePath) {
  const wb = XLSX.readFile(filePath);
  const ws = wb.Sheets[SHEET_NAME];
  if (!ws) throw new Error(`Sheet "${SHEET_NAME}" not found in XLSX`);
  // Returns array of objects with header keys
  return XLSX.utils.sheet_to_json(ws, { defval: '' });
}

function mergeProducts(existingRows, newRows) {
  // Build a Set of existing handles to avoid duplicates
  const existingHandles = new Set(existingRows.map(r => r['Handle']));

  const added = [];
  const skipped = [];

  for (const row of newRows) {
    const handle = row['Handle'];
    if (existingHandles.has(handle)) {
      skipped.push(handle);
    } else {
      added.push(row);
      existingHandles.add(handle); // prevent duplicate within demo sheet too
    }
  }

  console.log(`✅ Adding    : ${added.length} new products`);
  console.log(`⏭️  Skipping  : ${skipped.length} already-existing handles`);
  if (skipped.length) console.log(`   Skipped   : ${skipped.join(', ')}`);

  return [...existingRows, ...added];
}

function writeCSV(rows, filePath) {
  if (!rows.length) throw new Error('No rows to write');
  const headers = Object.keys(rows[0]);
  const output = stringify(rows, { header: true, columns: headers });
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  fs.writeFileSync(filePath, output, 'utf8');
  console.log(`\n📁 Output saved to: ${filePath}`);
  console.log(`📦 Total rows in file: ${rows.length}`);
}

function main() {
  console.log('🔄 Reading Shopify export CSV...');
  const existing = readShopifyCSV(SHOPIFY_CSV);
  console.log(`   Found ${existing.length} rows (${new Set(existing.map(r => r.Handle)).size} unique products)`);

  console.log('\n🔄 Reading demo XLSX...');
  const demo = readDemoXLSX(DEMO_XLSX);
  console.log(`   Found ${demo.length} rows`);

  console.log('\n🔀 Merging...');
  const merged = mergeProducts(existing, demo);

  console.log('\n💾 Writing merged CSV...');
  writeCSV(merged, OUTPUT_CSV);

  console.log('\n✅ Done! Import products_merged.csv into Shopify.');
}

main();