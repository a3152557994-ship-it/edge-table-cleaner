import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

import {
  cleanCellHtml,
  parseSingleHtmlTable,
  mergeCleanTables,
  prepareCleanTableForTier,
  escapeHtml,
  toCsvWithBom,
  toSpreadsheetMlXls,
  toXlsxBytes,
  verifyLicenseUniversal,
  PUBLIC_SPKI_BASE64,
} from "../src/cleaner.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, "..");

test("rowspan and colspan complex bidding table expands into aligned rectangular 2D grid", () => {
  const complexHtml = `
    <table>
      <thead>
        <tr>
          <th rowspan="2">分包编号</th>
          <th rowspan="2">采购品目</th>
          <th colspan="2">含税报价明细</th>
        </tr>
        <tr>
          <th>单价</th>
          <th>总价</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td rowspan="2">PKG-01</td>
          <td>核心交换机<sup>[1]</sup></td>
          <td>¥ 12,500.00元</td>
          <td>¥ 25,000.00*</td>
        </tr>
        <tr>
          <td>万兆光模块 [注2]</td>
          <td>$1,200.50</td>
          <td>(¥4,800.25)</td>
        </tr>
      </tbody>
    </table>
  `;

  const parsed = parseSingleHtmlTable(complexHtml);
  assert.equal(parsed.rowCount, 4);
  assert.equal(parsed.colCount, 4);
  assert.equal(parsed.headerRowCount, 2);
  assert.ok(parsed.stats.mergedCellsExpanded >= 4);

  // Header row 1 & 2 properly aligned despite rowspan="2" on cols 0 & 1!
  assert.deepEqual(parsed.rows[0], ["分包编号", "采购品目", "含税报价明细", "含税报价明细"]);
  assert.deepEqual(parsed.rows[1], ["分包编号", "采购品目", "单价", "总价"]);

  // Body row 1 & 2: PKG-01 repeated into row 2 col 0 so Excel pivot works; amounts stripped cleanly!
  assert.deepEqual(parsed.rows[2], ["PKG-01", "核心交换机", "12500.00", "25000.00"]);
  assert.deepEqual(parsed.rows[3], ["PKG-01", "万兆光模块", "1200.50", "-4800.25"]);

  assert.equal(parsed.cells[2][2].isNumeric, true);
  assert.equal(parsed.cells[2][2].numericValue, 12500);
  assert.equal(parsed.cells[3][3].isNumeric, true);
  assert.equal(parsed.cells[3][3].numericValue, -4800.25);
});

test("Leading-zero invoice codes and >15 digit bank numbers stay preserved as text", () => {
  const inv = cleanCellHtml("0038492019");
  assert.equal(inv.isNumeric, false);
  assert.equal(inv.preserveAsText, true);
  assert.equal(inv.text, "0038492019");

  const bank = cleanCellHtml("6222021001092837465");
  assert.equal(bank.isNumeric, false);
  assert.equal(bank.preserveAsText, true);
  assert.equal(bank.text, "6222021001092837465");

  const euro = cleanCellHtml("€ 3,890.75");
  assert.equal(euro.isNumeric, true);
  assert.equal(euro.numericValue, 3890.75);
});

test("Multi-page vertical merge deduplicates repeated headers across pages", () => {
  const page1 = parseSingleHtmlTable(`
    <table>
      <tr><th>发票代码</th><th>供应商</th><th>结算金额</th></tr>
      <tr><td>00192831</td><td>华东机电</td><td>¥108,000.00</td></tr>
      <tr><td>00192832</td><td>博远科技</td><td>¥52,400.50</td></tr>
    </table>
  `);
  const page2 = parseSingleHtmlTable(`
    <table>
      <tr><th>发票代码</th><th>供应商</th><th>结算金额</th></tr>
      <tr><td>00192833</td><td>瑞信网络</td><td>¥31,900.00</td></tr>
    </table>
  `);

  const merged = mergeCleanTables([page1, page2]);
  assert.equal(merged.duplicateHeadersRemoved, 1);
  assert.equal(merged.rowCount, 4); // 1 header + 3 data rows
  assert.equal(merged.rows[3][0], "00192833");
  assert.equal(merged.cells[3][2].numericValue, 31900);
});

test("CSV (UTF-8 BOM), SpreadsheetML (.xls), and genuine .xlsx exports are well-formed", () => {
  const tbl = parseSingleHtmlTable(`
    <table>
      <tr><th>项目</th><th>发票号</th><th>金额</th></tr>
      <tr><td>服务器采购, A区</td><td>00891234</td><td>¥98,500.00元</td></tr>
    </table>
  `);

  const csv = toCsvWithBom(tbl);
  assert.equal(csv.charCodeAt(0), 0xfeff, "CSV must start with UTF-8 BOM");
  assert.match(csv, /"服务器采购, A区",00891234,98500\.00/);

  const xls = toSpreadsheetMlXls(tbl);
  assert.match(xls, /<Data ss:Type="String">00891234<\/Data>/);
  assert.match(xls, /<Data ss:Type="Number">98500<\/Data>/);

  const xlsx = toXlsxBytes(tbl);
  assert.ok(xlsx instanceof Uint8Array);
  // PK\x03\x04 ZIP magic header
  assert.equal(xlsx[0], 0x50);
  assert.equal(xlsx[1], 0x4b);
  assert.equal(xlsx[2], 0x03);
  assert.equal(xlsx[3], 0x04);
  const rawAscii = Buffer.from(xlsx).toString("utf8");
  assert.match(rawAscii, /xl\/worksheets\/sheet1\.xml/);
  assert.match(rawAscii, /<c r="C2" t="n"><v>98500<\/v><\/c>/);
});

test("Universal WebCrypto Ed25519 verifier validates OPC1 tokens and MV3 bundle exists", async () => {
  assert.equal(PUBLIC_SPKI_BASE64, "MCowBQYDK2VwAyEAP5NCVP7CT0tgaGLSGMe4r87SjYRWTM6gN6igBZYSXys=");

  const { publicKey, privateKey } = crypto.generateKeyPairSync("ed25519");
  const spkiB64 = publicKey.export({ format: "der", type: "spki" }).toString("base64");
  const now = Math.floor(Date.now() / 1000);

  const makeTok = (payload) => {
    const pB64 = Buffer.from(JSON.stringify(payload)).toString("base64url");
    const sB64 = crypto.sign(null, Buffer.from(`OPC1.${pB64}`), privateKey).toString("base64url");
    return `OPC1.${pB64}.${sB64}`;
  };

  const validTok = makeTok({ v: 1, p: "edge-table-cleaner", e: "cfo@corp.com", plan: "pro", iat: now, exp: 0 });
  const okRes = await verifyLicenseUniversal(validTok, "edge-table-cleaner", spkiB64);
  assert.equal(okRes.valid, true);

  const badSig = `${validTok.slice(0, -4)}AAAA`;
  const badRes = await verifyLicenseUniversal(badSig, "edge-table-cleaner", spkiB64);
  assert.equal(badRes.valid, false);

  const wrongProd = makeTok({ v: 1, p: "store-radar-mcp", e: "cfo@corp.com", plan: "pro", iat: now, exp: 0 });
  const mismatchRes = await verifyLicenseUniversal(wrongProd, "edge-table-cleaner", spkiB64);
  assert.equal(mismatchRes.valid, false);
  assert.equal(mismatchRes.reason, "PRODUCT_MISMATCH");

  // Verify MV3 zip & icons exist
  const zipPath = path.join(ROOT, "dist", "edge-table-cleaner-mv3.zip");
  assert.equal(fs.existsSync(zipPath), true, "MV3 zip should be built");
  assert.ok(fs.statSync(zipPath).size > 2000);

  const manifest = JSON.parse(fs.readFileSync(path.join(ROOT, "extension", "manifest.json"), "utf8"));
  assert.equal(manifest.manifest_version, 3);

  // Wildcard All-Access Pass (p="*") token unlocks edge-table-cleaner
  const wildcardTok = makeTok({ v: 1, p: "*", e: "vip@opc.dev", plan: "all-access", iat: now, exp: 0 });
  const wildcardRes = await verifyLicenseUniversal(wildcardTok, "edge-table-cleaner", spkiB64);
  assert.equal(wildcardRes.valid, true);
  assert.equal(wildcardRes.payload.p, "*");
});

test("DOM XSS hardening: escapeHtml neutralizes payloads and extension/popup.js uses zero innerHTML sinks", () => {
  const payload = `<img src=x onerror="alert('xss')"> & <svg onload=fetch('//evil')>'quote'`;
  const escaped = escapeHtml(payload);
  assert.equal(escaped.includes("<img"), false);
  assert.equal(escaped.includes("<svg"), false);
  assert.match(escaped, /&lt;img src=x onerror=&quot;alert\(&#39;xss&#39;\)&quot;&gt;/);

  const popupJs = fs.readFileSync(path.join(ROOT, "extension", "popup.js"), "utf8");
  assert.equal(/\.innerHTML\s*=/.test(popupJs), false, "popup.js must not assign untrusted HTML via innerHTML");
  assert.match(popupJs, /\.textContent\s*=/, "popup.js should assign untrusted table titles via textContent");
});

test("Free tier paywall blocks multi-table merge export while keeping single-table export free", () => {
  const page1 = parseSingleHtmlTable(`
    <table>
      <tr><th>单号</th><th>金额</th></tr>
      <tr><td>00101</td><td>¥1,200.00</td></tr>
    </table>
  `);
  const page2 = parseSingleHtmlTable(`
    <table>
      <tr><th>单号</th><th>金额</th></tr>
      <tr><td>00102</td><td>¥2,800.00</td></tr>
    </table>
  `);

  // 1. Free user with single table -> allowed
  const freeSingle = prepareCleanTableForTier([page1], { proUnlocked: false, enableMultiMerge: false });
  assert.equal(freeSingle.allowed, true);
  assert.equal(freeSingle.table.rowCount, 2);

  // 2. Free user with multiple tables -> strictly blocked from exporting merged result, preview restricted to table #1
  const freeMulti = prepareCleanTableForTier([page1, page2], { proUnlocked: false });
  assert.equal(freeMulti.allowed, false);
  assert.equal(freeMulti.reason, "PRO_REQUIRED");
  assert.equal(freeMulti.table, null);
  assert.equal(freeMulti.previewTable.rowCount, 2, "Preview must only contain first table rows");

  // 3. Free user toggling Pro multi-merge option -> strictly blocked
  const freeToggle = prepareCleanTableForTier([page1], { proUnlocked: false, enableMultiMerge: true });
  assert.equal(freeToggle.allowed, false);
  assert.equal(freeToggle.reason, "PRO_REQUIRED");

  // 4. Pro unlocked user with multiple tables -> allowed and headers deduplicated
  const proMulti = prepareCleanTableForTier([page1, page2], { proUnlocked: true, enableMultiMerge: true });
  assert.equal(proMulti.allowed, true);
  assert.equal(proMulti.table.rowCount, 3);
  assert.equal(proMulti.table.duplicateHeadersRemoved, 1);

  // 5. Verify docs/index.html is 100% free unlocked with 3-way backend monetization & zero OPC1 paywall
  const indexHtml = fs.readFileSync(path.join(ROOT, "docs", "index.html"), "utf8");
  assert.match(indexHtml, /guardAndGetExportTable/);
  assert.match(indexHtml, /let proUnlocked = true;/);
  assert.ok(!indexHtml.includes("OPC1."), "docs/index.html must not contain OPC1. paywall");
  assert.ok(!indexHtml.includes("¥39"), "docs/index.html must not contain ¥39 bundle paywall");
  assert.match(indexHtml, /数创引擎工作室/);
  assert.match(indexHtml, /3152557994@qq\.com/);
  assert.match(indexHtml, /a3152557994@gmail\.com/);
  assert.equal(/¥168|\$49\b/.test(indexHtml), false, "No legacy ¥168/$49 bundle price in edge-table-cleaner");
});
