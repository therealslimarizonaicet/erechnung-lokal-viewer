# E-Rechnung Lokal Viewer Core (MIT)

Zero-dependency JavaScript parser, PDF `FlateDecode` XML extractor, and EN 16931 / BR-DE plausibility checker for **XRechnung (UBL 2.1)** and **ZUGFeRD / Factur-X (UN/CEFACT CII)** e-invoices — designed to run 100% locally in the browser or Node.js with zero external packages and zero cloud uploads.

## Features

- **Pure JS XML Parser (`parseXmlTree`, `parseERechnungXml`)** — Normalizes both UBL 2.1 (XRechnung) and UN/CEFACT CII (ZUGFeRD / Factur-X) invoices into a clean JavaScript object.
- **In-Browser PDF XML Extraction (`extractXmlFromPdfBytes`)** — Extracts embedded XML from hybrid ZUGFeRD / Factur-X PDFs, handling both uncompressed and `FlateDecode`-compressed streams via the Web Standard `DecompressionStream` API (with automatic `node:zlib` fallback in Node.js).
- **EN 16931 / BR-DE Plausibility Checks (`validateInvoice`)** — Checks required fields, totals, VAT calculations, and XRechnung metadata (`BT-10`, `BT-34`, `BR-DE-2`, etc.).
- **Zero Dependencies** — Runs offline inside modern browsers (`file:///`) or Node.js 18+.

## Quick Usage

```js
import fs from "node:fs";
import {
  extractXmlFromPdfBytes,
  parseERechnungXml,
  validateInvoice,
} from "./erechnung-viewer-core.js";

// Option A: Read XML directly
const xml = fs.readFileSync("./samples/sample_xrechnung_ubl.xml", "utf8");
const invoice = parseERechnungXml(xml);
const report = validateInvoice(invoice);
console.log(invoice.invoiceNumber, invoice.totals, report.valid, report.errors);

// Option B: Extract embedded XML from a hybrid ZUGFeRD / Factur-X PDF
const pdfBytes = new Uint8Array(fs.readFileSync("./invoice.pdf"));
const embeddedXml = await extractXmlFromPdfBytes(pdfBytes);
const zugferdInvoice = parseERechnungXml(embeddedXml);
```

## Run Tests

```bash
node test_viewer_core.mjs
```

---

## Ready-to-Use Offline Desktop/Browser Apps (No Setup)

Looking for a complete single-file offline app with a **DIN 5008 A4 print layout**?

- **Free Offline Viewer (€0+ Pay What You Want):** Opens XRechnung XML & hybrid ZUGFeRD PDFs locally in one double-click HTML file with EN 16931 / BR-DE plausibility checks and DIN 5008 A4 PDF print view:  
  https://mckartney.gumroad.com/l/erechnung-lokal-studio-free
- **Optional Pro Offline Edition (€29 one-time, no subscription):** Adds unlimited **Excel-CSV (DE) / DATEV-CSV batch export** and a **live split-screen XRechnung 3.0 XML generator** (Merchant of Record: Gumroad Inc.):  
  https://mckartney.gumroad.com/l/erechnung-lokal-studio-pro

*(Kurz auf Deutsch: Diese MIT-Bibliothek enthält den Parser, PDF-`FlateDecode`-Extraktor und EN-16931-/BR-DE-Plausibilitätscheck — 100 % lokal ohne Cloud-Upload. Der fertige kostenlose Offline-Viewer mit DIN-5008-A4-Drucklayout sowie die optionale Pro-Edition mit Excel-/DATEV-Batch-Export & XRechnung-3.0-Generator sind über die Links oben verfügbar.)*

## Disclaimer

Plausibility checks align with **EN 16931 / XRechnung 3.0.2** and do **not** replace official KoSIT validation/certification or tax/legal advice.

## License

MIT — see [LICENSE](./LICENSE).
