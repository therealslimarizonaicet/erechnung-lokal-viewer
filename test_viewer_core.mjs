import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import { fileURLToPath } from "node:url";
import {
  parseERechnungXml,
  validateInvoice,
  extractXmlFromPdfBytes,
} from "./erechnung-viewer-core.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ublXml = fs.readFileSync(path.join(__dirname, "samples", "sample_xrechnung_ubl.xml"), "utf8");
const ciiXml = fs.readFileSync(path.join(__dirname, "samples", "sample_zugferd_cii.xml"), "utf8");

let passed = 0;
async function test(name, fn) {
  await fn();
  console.log(`PASS  ${name}`);
  passed++;
}

await test("1. Parse & validate XRechnung UBL 2.1 sample (EN 16931 / BR-DE)", () => {
  const inv = parseERechnungXml(ublXml);
  assert.ok(inv.format.includes("UBL"), `Expected UBL format, got ${inv.format}`);
  assert.ok(inv.invoiceNumber, "invoiceNumber should be present");
  assert.ok(inv.lines.length >= 1, "at least 1 line item");
  const res = validateInvoice(inv);
  assert.equal(res.valid, true, `Expected valid UBL, got errors: ${JSON.stringify(res.errors)}`);
  assert.equal(res.errors.length, 0);
});

await test("2. Parse & validate ZUGFeRD / Factur-X CII sample", () => {
  const inv = parseERechnungXml(ciiXml);
  assert.ok(inv.format.includes("CII"), `Expected CII format, got ${inv.format}`);
  assert.ok(inv.invoiceNumber, "invoiceNumber should be present");
  assert.ok(inv.lines.length >= 1, "at least 1 line item");
  const res = validateInvoice(inv);
  assert.equal(res.valid, true, `Expected valid CII, got errors: ${JSON.stringify(res.errors)}`);
  assert.equal(res.errors.length, 0);
});

await test("3. Extract FlateDecode-compressed embedded XML from synthetic PDF", async () => {
  const compressed = zlib.deflateSync(Buffer.from(ciiXml, "utf8"));
  const prefix = Buffer.from(
    "%PDF-1.7\n1 0 obj\n<< /Type /EmbeddedFile /Subtype /text#2Fxml /Filter /FlateDecode >>\nstream\n",
    "latin1"
  );
  const suffix = Buffer.from("\nendstream\nendobj\n%%EOF\n", "latin1");
  const pdfBytes = Buffer.concat([prefix, compressed, suffix]);

  const extracted = await extractXmlFromPdfBytes(new Uint8Array(pdfBytes));
  assert.ok(extracted.includes("CrossIndustryInvoice"));
  const inv = parseERechnungXml(extracted);
  assert.ok(inv.format.includes("CII"), `Expected CII format, got ${inv.format}`);
  const res = validateInvoice(inv);
  assert.equal(res.valid, true);
});

await test("4. Detect missing required EN 16931 fields on invalid invoice", () => {
  const minimalInvalid = `<?xml version="1.0" encoding="UTF-8"?>
  <ubl:Invoice xmlns:ubl="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2"
               xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
    <cbc:ID></cbc:ID>
    <cbc:IssueDate>2027-01-01</cbc:IssueDate>
    <cbc:DocumentCurrencyCode>EUR</cbc:DocumentCurrencyCode>
  </ubl:Invoice>`;
  const inv = parseERechnungXml(minimalInvalid);
  const res = validateInvoice(inv);
  assert.equal(res.valid, false);
  assert.ok(res.errors.length >= 1, "Should flag missing required fields");
});

console.log(`\nALL ${passed}/${passed} TESTS PASSED`);
