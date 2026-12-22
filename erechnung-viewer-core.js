/**
 * erechnung-viewer-core.js — MIT Open-Source Core
 * Zero-dependency parser, PDF FlateDecode XML extractor & EN 16931 / BR-DE
 * plausibility validator for XRechnung (UBL 2.1) & ZUGFeRD / Factur-X (CII).
 *
 * Disclaimer: Plausibility checks align with EN 16931 / XRechnung 3.0.2 and do
 * not replace official KoSIT validation/certification or tax advice.
 */

/**
 * E-Rechnung Lokal Studio — Core Engine (Zero Dependencies)
 * Works identically in modern browsers (ES Module) and Node.js 18+.
 * Supports:
 *  - XRechnung / EN 16931 UBL 2.1 (Invoice & CreditNote)
 *  - ZUGFeRD / Factur-X / UN/CEFACT CII (CrossIndustryInvoice)
 *  - Embedded XML extraction from ZUGFeRD PDF bytes (uncompressed & FlateDecode)
 *  - EN 16931 plausibility validation
 *  - XRechnung 3.0 UBL 2.1 XML generator
 *  - German Excel CSV & DATEV-compatible CSV exporters
 *  - Offline Pro license checksum helper (ready for Lemon Squeezy API swap)
 */

const XML_ENTITIES = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};

export function unescapeXml(str) {
  if (!str) return "";
  return str.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, ent) => {
    if (ent.startsWith("#x")) return String.fromCodePoint(parseInt(ent.slice(2), 16));
    if (ent.startsWith("#")) return String.fromCodePoint(parseInt(ent.slice(1), 10));
    return XML_ENTITIES[ent] ?? `&${ent};`;
  });
}

export function escapeXml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function localName(tagName) {
  const idx = tagName.indexOf(":");
  return idx >= 0 ? tagName.slice(idx + 1) : tagName;
}

/**
 * Pure-JS lightweight XML parser returning a nested element tree.
 * Safe across both browser and Node.js without DOMParser dependencies.
 */
export function parseXmlTree(xmlString) {
  if (typeof xmlString !== "string") {
    throw new Error("XML-Eingabe muss ein Textstring sein.");
  }
  const src = xmlString.replace(/^\uFEFF/, "").trim();
  const root = { tag: "__root__", local: "__root__", attrs: {}, text: "", children: [] };
  const stack = [root];

  let i = 0;
  const len = src.length;
  while (i < len) {
    const lt = src.indexOf("<", i);
    if (lt === -1) {
      const tail = unescapeXml(src.slice(i));
      if (tail.trim()) stack[stack.length - 1].text += tail;
      break;
    }

    if (lt > i) {
      const chunk = unescapeXml(src.slice(i, lt));
      if (chunk.trim()) stack[stack.length - 1].text += chunk;
    }

    // Comment
    if (src.startsWith("<!--", lt)) {
      const end = src.indexOf("-->", lt + 4);
      if (end === -1) break;
      i = end + 3;
      continue;
    }
    // CDATA
    if (src.startsWith("<![CDATA[", lt)) {
      const end = src.indexOf("]]>", lt + 9);
      if (end === -1) break;
      stack[stack.length - 1].text += src.slice(lt + 9, end);
      i = end + 3;
      continue;
    }
    // Processing instruction or DOCTYPE
    if (src.startsWith("<?", lt)) {
      const end = src.indexOf("?>", lt + 2);
      if (end === -1) break;
      i = end + 2;
      continue;
    }
    if (src.startsWith("<!", lt)) {
      const end = src.indexOf(">", lt + 2);
      if (end === -1) break;
      i = end + 1;
      continue;
    }

    const gt = src.indexOf(">", lt + 1);
    if (gt === -1) break;

    const tagContent = src.slice(lt + 1, gt).trim();
    i = gt + 1;

    if (!tagContent) continue;

    // Closing tag
    if (tagContent.startsWith("/")) {
      const closeLocal = localName(tagContent.slice(1).trim());
      for (let s = stack.length - 1; s >= 1; s--) {
        if (stack[s].local === closeLocal) {
          stack.length = s;
          break;
        }
      }
      continue;
    }

    const selfClosing = tagContent.endsWith("/");
    const clean = selfClosing ? tagContent.slice(0, -1).trim() : tagContent;
    const match = clean.match(/^([^\s/]+)([\s\S]*)$/);
    if (!match) continue;

    const tagName = match[1];
    const attrStr = match[2] || "";
    const attrs = {};
    attrStr.replace(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, (_, k, v1, v2) => {
      attrs[k] = unescapeXml(v1 ?? v2 ?? "");
      return "";
    });

    const node = {
      tag: tagName,
      local: localName(tagName),
      attrs,
      text: "",
      children: [],
    };
    stack[stack.length - 1].children.push(node);
    if (!selfClosing) {
      stack.push(node);
    }
  }

  return root.children[0] || null;
}

function child(node, ...names) {
  let cur = node;
  for (const name of names) {
    if (!cur || !cur.children) return null;
    cur = cur.children.find((c) => c.local === name) || null;
  }
  return cur;
}

function children(node, name) {
  if (!node || !node.children) return [];
  return node.children.filter((c) => c.local === name);
}

function textAt(node, ...names) {
  const target = names.length ? child(node, ...names) : node;
  return target ? target.text.trim() : "";
}

function parseNum(value) {
  if (value === null || value === undefined || value === "") return 0;
  const cleaned = String(value).trim().replace(",", ".");
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function round2(n) {
  return Math.round((Number(n) + Number.EPSILON) * 100) / 100;
}

function normalizeDate(raw, formatAttr = "") {
  const s = (raw || "").trim();
  if (!s) return "";
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if (/^\d{8}$/.test(s) || (formatAttr === "102" && /^\d{8}$/.test(s))) {
    return `${s.slice(0, 4)}-${s.slice(4, 6)}-${s.slice(6, 8)}`;
  }
  return s;
}

function parseUblInvoice(root) {
  const isCreditNote = root.local === "CreditNote";
  const lineTag = isCreditNote ? "CreditNoteLine" : "InvoiceLine";
  const qtyTag = isCreditNote ? "CreditedQuantity" : "InvoicedQuantity";

  const sellerParty = child(root, "AccountingSupplierParty", "Party");
  const buyerParty = child(root, "AccountingCustomerParty", "Party");
  const sellerTax = children(sellerParty, "PartyTaxScheme");
  const buyerTax = children(buyerParty, "PartyTaxScheme");

  let sellerVatId = "";
  let sellerTaxNumber = "";
  for (const pts of sellerTax) {
    const schemeId = textAt(pts, "TaxScheme", "ID").toUpperCase();
    const companyId = textAt(pts, "CompanyID");
    if (schemeId === "VAT" || /^DE\d{9}$/i.test(companyId)) {
      sellerVatId = sellerVatId || companyId;
    } else if (companyId) {
      sellerTaxNumber = sellerTaxNumber || companyId;
    }
  }

  let buyerVatId = "";
  for (const pts of buyerTax) {
    const companyId = textAt(pts, "CompanyID");
    if (companyId) {
      buyerVatId = companyId;
      break;
    }
  }

  const payMeans = child(root, "PaymentMeans");
  const payAccount = child(payMeans, "PayeeFinancialAccount");

  const lines = children(root, lineTag).map((ln, idx) => {
    const qtyNode = child(ln, qtyTag);
    const qty = parseNum(qtyNode?.text);
    const unit = qtyNode?.attrs?.unitCode || "H87";
    const unitPrice = parseNum(textAt(ln, "Price", "PriceAmount"));
    const lineTotal = parseNum(textAt(ln, "LineExtensionAmount"));
    const taxRate = parseNum(textAt(ln, "Item", "ClassifiedTaxCategory", "Percent"));
    const name = textAt(ln, "Item", "Name") || textAt(ln, "Item", "Description") || `Position ${idx + 1}`;
    const description = textAt(ln, "Item", "Description");
    return {
      id: textAt(ln, "ID") || String(idx + 1),
      name,
      description,
      quantity: qty,
      unit,
      unitPrice: round2(unitPrice),
      taxRate: round2(taxRate),
      lineTotal: round2(lineTotal),
    };
  });

  const taxBreakdowns = children(child(root, "TaxTotal"), "TaxSubtotal").map((sub) => ({
    taxableAmount: round2(parseNum(textAt(sub, "TaxableAmount"))),
    taxAmount: round2(parseNum(textAt(sub, "TaxAmount"))),
    taxRate: round2(parseNum(textAt(sub, "TaxCategory", "Percent"))),
    categoryCode: textAt(sub, "TaxCategory", "ID") || "S",
  }));

  const monetary = child(root, "LegalMonetaryTotal");
  const currency = textAt(root, "DocumentCurrencyCode") || child(monetary, "TaxExclusiveAmount")?.attrs?.currencyID || "EUR";
  const netTotal = round2(parseNum(textAt(monetary, "TaxExclusiveAmount") || textAt(monetary, "LineExtensionAmount")));
  const grossTotal = round2(parseNum(textAt(monetary, "TaxInclusiveAmount")));
  const taxTotal = round2(parseNum(textAt(root, "TaxTotal", "TaxAmount")) || (grossTotal - netTotal));
  const payableAmount = round2(parseNum(textAt(monetary, "PayableAmount")) || grossTotal);

  return {
    format: "UBL 2.1 (XRechnung)",
    standard: "UBL",
    documentType: isCreditNote ? "Gutschrift" : "Rechnung",
    customizationId: textAt(root, "CustomizationID"),
    profileId: textAt(root, "ProfileID"),
    invoiceNumber: textAt(root, "ID"),
    issueDate: normalizeDate(textAt(root, "IssueDate")),
    dueDate: normalizeDate(textAt(root, "DueDate") || textAt(root, "PaymentMeans", "PaymentDueDate")),
    typeCode: textAt(root, isCreditNote ? "CreditNoteTypeCode" : "InvoiceTypeCode") || "380",
    currency,
    buyerReference: textAt(root, "BuyerReference"),
    orderReference: textAt(root, "OrderReference", "ID"),
    note: textAt(root, "Note"),
    seller: {
      name: textAt(sellerParty, "PartyLegalEntity", "RegistrationName") || textAt(sellerParty, "PartyName", "Name"),
      street: textAt(sellerParty, "PostalAddress", "StreetName"),
      postalCode: textAt(sellerParty, "PostalAddress", "PostalZone"),
      city: textAt(sellerParty, "PostalAddress", "CityName"),
      country: textAt(sellerParty, "PostalAddress", "Country", "IdentificationCode"),
      vatId: sellerVatId,
      taxNumber: sellerTaxNumber,
      endpointId: textAt(sellerParty, "EndpointID"),
      contactName: textAt(sellerParty, "Contact", "Name"),
      phone: textAt(sellerParty, "Contact", "Telephone"),
      email: textAt(sellerParty, "Contact", "ElectronicMail"),
    },
    buyer: {
      name: textAt(buyerParty, "PartyLegalEntity", "RegistrationName") || textAt(buyerParty, "PartyName", "Name"),
      street: textAt(buyerParty, "PostalAddress", "StreetName"),
      postalCode: textAt(buyerParty, "PostalAddress", "PostalZone"),
      city: textAt(buyerParty, "PostalAddress", "CityName"),
      country: textAt(buyerParty, "PostalAddress", "Country", "IdentificationCode"),
      vatId: buyerVatId,
      endpointId: textAt(buyerParty, "EndpointID"),
      email: textAt(buyerParty, "Contact", "ElectronicMail"),
    },
    payment: {
      iban: textAt(payAccount, "ID").replace(/\s+/g, ""),
      bic: textAt(payAccount, "FinancialInstitutionBranch", "ID").replace(/\s+/g, ""),
      accountName: textAt(payAccount, "Name"),
      paymentTerms: textAt(root, "PaymentTerms", "Note"),
      paymentReference: textAt(payMeans, "PaymentID"),
    },
    lines,
    taxBreakdowns,
    totals: {
      netTotal,
      taxTotal,
      grossTotal,
      payableAmount,
    },
  };
}

function parseCiiInvoice(root) {
  const exchanged = child(root, "ExchangedDocument");
  const context = child(root, "ExchangedDocumentContext");
  const tx = child(root, "SupplyChainTradeTransaction");
  const agreement = child(tx, "ApplicableHeaderTradeAgreement");
  const settlement = child(tx, "ApplicableHeaderTradeSettlement");
  const monetary = child(settlement, "SpecifiedTradeSettlementHeaderMonetarySummation");

  const seller = child(agreement, "SellerTradeParty");
  const buyer = child(agreement, "BuyerTradeParty");

  let sellerVatId = "";
  let sellerTaxNumber = "";
  for (const reg of children(seller, "SpecifiedTaxRegistration")) {
    const idNode = child(reg, "ID");
    const scheme = (idNode?.attrs?.schemeID || "").toUpperCase();
    const val = (idNode?.text || "").trim();
    if (scheme === "VA" || /^DE\d{9}$/i.test(val)) {
      sellerVatId = sellerVatId || val;
    } else if (scheme === "FC" || val) {
      sellerTaxNumber = sellerTaxNumber || val;
    }
  }

  let buyerVatId = "";
  for (const reg of children(buyer, "SpecifiedTaxRegistration")) {
    const val = textAt(reg, "ID");
    if (val) {
      buyerVatId = val;
      break;
    }
  }

  const issueNode = child(exchanged, "IssueDateTime", "DateTimeString");
  const dueNode = child(settlement, "SpecifiedTradePaymentTerms", "DueDateDateTime", "DateTimeString");
  const payMeans = child(settlement, "SpecifiedTradeSettlementPaymentMeans");
  const payAccount = child(payMeans, "PayeePartyCreditorFinancialAccount");

  const lines = children(tx, "IncludedSupplyChainTradeLineItem").map((ln, idx) => {
    const doc = child(ln, "AssociatedDocumentLineDocument");
    const prod = child(ln, "SpecifiedTradeProduct");
    const lnAgreement = child(ln, "SpecifiedLineTradeAgreement");
    const lnDelivery = child(ln, "SpecifiedLineTradeDelivery");
    const lnSettlement = child(ln, "SpecifiedLineTradeSettlement");
    const qtyNode = child(lnDelivery, "BilledQuantity");
    const qty = parseNum(qtyNode?.text);
    const unit = qtyNode?.attrs?.unitCode || "H87";
    const unitPrice = parseNum(
      textAt(lnAgreement, "NetPriceProductTradePrice", "ChargeAmount") ||
      textAt(lnAgreement, "GrossPriceProductTradePrice", "ChargeAmount")
    );
    const lineTotal = parseNum(textAt(lnSettlement, "SpecifiedTradeSettlementLineMonetarySummation", "LineTotalAmount"));
    const taxRate = parseNum(textAt(lnSettlement, "ApplicableTradeTax", "RateApplicablePercent"));
    return {
      id: textAt(doc, "LineID") || String(idx + 1),
      name: textAt(prod, "Name") || `Position ${idx + 1}`,
      description: textAt(prod, "Description"),
      quantity: qty,
      unit,
      unitPrice: round2(unitPrice),
      taxRate: round2(taxRate),
      lineTotal: round2(lineTotal),
    };
  });

  const taxBreakdowns = children(settlement, "ApplicableTradeTax").map((tax) => ({
    taxableAmount: round2(parseNum(textAt(tax, "BasisAmount"))),
    taxAmount: round2(parseNum(textAt(tax, "CalculatedAmount"))),
    taxRate: round2(parseNum(textAt(tax, "RateApplicablePercent"))),
    categoryCode: textAt(tax, "CategoryCode") || "S",
  }));

  const netTotal = round2(parseNum(textAt(monetary, "TaxBasisTotalAmount") || textAt(monetary, "LineTotalAmount")));
  const taxTotal = round2(parseNum(textAt(monetary, "TaxTotalAmount")));
  const grossTotal = round2(parseNum(textAt(monetary, "GrandTotalAmount")));
  const payableAmount = round2(parseNum(textAt(monetary, "DuePayableAmount")) || grossTotal);

  const notes = children(exchanged, "IncludedNote").map((n) => textAt(n, "Content")).filter(Boolean).join(" | ");

  return {
    format: "CII / ZUGFeRD",
    standard: "CII",
    documentType: textAt(exchanged, "TypeCode") === "381" ? "Gutschrift" : "Rechnung",
    customizationId: textAt(context, "GuidelineSpecifiedDocumentContextParameter", "ID"),
    profileId: textAt(context, "BusinessProcessSpecifiedDocumentContextParameter", "ID"),
    invoiceNumber: textAt(exchanged, "ID"),
    issueDate: normalizeDate(issueNode?.text, issueNode?.attrs?.format),
    dueDate: normalizeDate(dueNode?.text, dueNode?.attrs?.format),
    typeCode: textAt(exchanged, "TypeCode") || "380",
    currency: textAt(settlement, "InvoiceCurrencyCode") || "EUR",
    buyerReference: textAt(agreement, "BuyerReference"),
    orderReference: textAt(agreement, "BuyerOrderReferencedDocument", "IssuerAssignedID"),
    note: notes,
    seller: {
      name: textAt(seller, "Name"),
      street: textAt(seller, "PostalTradeAddress", "LineOne"),
      postalCode: textAt(seller, "PostalTradeAddress", "PostcodeCode"),
      city: textAt(seller, "PostalTradeAddress", "CityName"),
      country: textAt(seller, "PostalTradeAddress", "CountryID"),
      vatId: sellerVatId,
      taxNumber: sellerTaxNumber,
      email: textAt(seller, "URIUniversalCommunication", "URIID") || textAt(seller, "DefinedTradeContact", "EmailURIUniversalCommunication", "URIID"),
    },
    buyer: {
      name: textAt(buyer, "Name"),
      street: textAt(buyer, "PostalTradeAddress", "LineOne"),
      postalCode: textAt(buyer, "PostalTradeAddress", "PostcodeCode"),
      city: textAt(buyer, "PostalTradeAddress", "CityName"),
      country: textAt(buyer, "PostalTradeAddress", "CountryID"),
      vatId: buyerVatId,
      email: textAt(buyer, "URIUniversalCommunication", "URIID") || textAt(buyer, "DefinedTradeContact", "EmailURIUniversalCommunication", "URIID"),
    },
    payment: {
      iban: textAt(payAccount, "IBANID").replace(/\s+/g, ""),
      bic: textAt(payMeans, "PayeeSpecifiedCreditorFinancialInstitution", "BICID").replace(/\s+/g, ""),
      accountName: textAt(payAccount, "AccountName"),
      paymentTerms: textAt(settlement, "SpecifiedTradePaymentTerms", "Description"),
      paymentReference: textAt(settlement, "PaymentReference"),
    },
    lines,
    taxBreakdowns,
    totals: {
      netTotal,
      taxTotal,
      grossTotal,
      payableAmount,
    },
  };
}

/**
 * Parse an EN 16931 XML invoice (UBL 2.1 or UN/CEFACT CII / ZUGFeRD).
 */
export function parseERechnungXml(xmlString) {
  const root = parseXmlTree(xmlString);
  if (!root) {
    throw new Error("Die Datei enthält kein gültiges XML-Dokument.");
  }

  let parsed;
  if (root.local === "Invoice" || root.local === "CreditNote") {
    parsed = parseUblInvoice(root);
  } else if (root.local === "CrossIndustryInvoice") {
    parsed = parseCiiInvoice(root);
  } else {
    throw new Error(
      `Unbekanntes XML-Root-Element <${root.tag}>. Unterstützt werden XRechnung (UBL Invoice/CreditNote) und ZUGFeRD/CII (CrossIndustryInvoice).`
    );
  }

  parsed.rawXml = xmlString.replace(/^\uFEFF/, "").trim();
  return parsed;
}

/**
 * Validate parsed invoice against essential EN 16931 / XRechnung business rules.
 */
export function validateInvoice(inv) {
  const errors = [];
  const warnings = [];
  const checks = [];

  const addCheck = (code, label, ok, level = "error", detail = "") => {
    checks.push({ code, label, ok, level, detail });
    if (!ok) {
      const msg = detail ? `${code}: ${label} (${detail})` : `${code}: ${label}`;
      if (level === "error") errors.push(msg);
      else warnings.push(msg);
    }
  };

  addCheck("BR-02", "Rechnungsnummer (BT-1) vorhanden", Boolean(inv?.invoiceNumber), "error");
  addCheck("BR-03", "Rechnungsdatum (BT-2) vorhanden", Boolean(inv?.issueDate), "error");
  addCheck("BR-05", "Währungscode (BT-5) gültig (ISO 4217)", /^[A-Z]{3}$/.test(inv?.currency || ""), "error", inv?.currency || "fehlt");
  addCheck("BR-06", "Verkäufername (BT-27) vorhanden", Boolean(inv?.seller?.name), "error");
  addCheck(
    "BR-CO-26",
    "USt-IdNr. oder Steuernummer des Verkäufers vorhanden",
    Boolean(inv?.seller?.vatId || inv?.seller?.taxNumber),
    "error"
  );
  addCheck("BR-07", "Käufername (BT-44) vorhanden", Boolean(inv?.buyer?.name), "error");
  addCheck("BR-08", "Anschrift des Verkäufers (Land) vorhanden", Boolean(inv?.seller?.country), "warning", inv?.seller?.country || "fehlt");
  addCheck("BR-16", "Mindestens eine Rechnungsposition", Array.isArray(inv?.lines) && inv.lines.length > 0, "error");

  const net = round2(inv?.totals?.netTotal ?? 0);
  const tax = round2(inv?.totals?.taxTotal ?? 0);
  const gross = round2(inv?.totals?.grossTotal ?? 0);
  const expectedGross = round2(net + tax);
  const diffGross = Math.abs(gross - expectedGross);

  addCheck(
    "BR-CO-15",
    "Rechenprüfung: Netto + MwSt = Brutto",
    diffGross <= 0.02,
    "error",
    `${net.toFixed(2)} + ${tax.toFixed(2)} = ${expectedGross.toFixed(2)}, angegeben: ${gross.toFixed(2)}`
  );

  if (Array.isArray(inv?.lines) && inv.lines.length > 0) {
    const lineSum = round2(inv.lines.reduce((acc, ln) => acc + parseNum(ln.lineTotal), 0));
    const lineDiff = Math.abs(lineSum - net);
    addCheck(
      "BR-CO-10",
      "Summe der Positionen entspricht Nettobetrag",
      lineDiff <= 0.05,
      "warning",
      `Positionssumme: ${lineSum.toFixed(2)}, Netto: ${net.toFixed(2)}`
    );
  }

  if (inv?.payment?.iban) {
    const ibanOk = /^[A-Z]{2}\d{2}[A-Z0-9]{10,30}$/.test(inv.payment.iban.replace(/\s+/g, "").toUpperCase());
    addCheck("IBAN", "IBAN-Format plausibel", ibanOk, "warning", inv.payment.iban);
  } else {
    addCheck("IBAN", "IBAN / Zahlungsverbindung angegeben", false, "warning", "nicht angegeben");
  }

  addCheck(
    "BT-10",
    "Käuferreferenz / Leitweg-ID vorhanden (BR-DE-15)",
    Boolean(inv?.buyerReference),
    "warning",
    inv?.buyerReference || "nicht gesetzt"
  );

  addCheck(
    "BR-DE-2",
    "Verkäufer-Kontakt (Name/Telefon/E-Mail) angegeben",
    Boolean(inv?.seller?.email && (inv?.seller?.contactName || inv?.seller?.phone)),
    "warning",
    inv?.seller?.email ? "E-Mail vorhanden" : "Kontaktdaten unvollständig"
  );

  addCheck(
    "BT-34",
    "Elektronische Adresse des Verkäufers (EndpointID) vorhanden",
    Boolean(inv?.seller?.endpointId || inv?.seller?.email),
    "warning",
    inv?.seller?.endpointId || inv?.seller?.email || "nicht gesetzt"
  );

  addCheck(
    "BT-49",
    "Elektronische Adresse des Käufers (EndpointID) vorhanden",
    Boolean(inv?.buyer?.endpointId || inv?.buyer?.email),
    "warning",
    inv?.buyer?.endpointId || inv?.buyer?.email || "nicht gesetzt"
  );

  return {
    valid: errors.length === 0,
    errors,
    warnings,
    checks,
  };
}

function isInvoiceXmlCandidate(text) {
  if (!text) return false;
  if (text.includes("x:xmpmeta") || text.includes("rdf:RDF")) return false;
  const hasCii = /<(?:\w+:)?CrossIndustryInvoice[\s>]/.test(text);
  const hasUbl = /<(?:\w+:)?(?:Invoice|CreditNote)[\s>]/.test(text);
  return hasCii || hasUbl;
}

function extractXmlSubstring(text) {
  const ciiMatch = text.match(/<(?:\w+:)?CrossIndustryInvoice[\s>]/);
  const ublMatch = text.match(/<(?:\w+:)?(?:Invoice|CreditNote)[\s>]/);
  const target = ciiMatch || ublMatch;
  if (!target) return null;

  const declIdx = text.lastIndexOf("<?xml", target.index);
  const start = declIdx >= 0 && target.index - declIdx < 300 ? declIdx : target.index;
  const rootEndTag = ciiMatch ? /<\/(?:\w+:)?CrossIndustryInvoice\s*>/ : /<\/(?:\w+:)?(?:Invoice|CreditNote)\s*>/;
  const rest = text.slice(start);
  const endMatch = rootEndTag.exec(rest);
  if (!endMatch) return rest.trim();
  return rest.slice(0, endMatch.index + endMatch[0].length).trim();
}

function findSequence(haystack, needle, fromIndex = 0) {
  outer: for (let i = fromIndex; i <= haystack.length - needle.length; i++) {
    for (let j = 0; j < needle.length; j++) {
      if (haystack[i + j] !== needle[j]) continue outer;
    }
    return i;
  }
  return -1;
}

async function tryInflateBytes(bytes) {
  // Prefer Web Standard DecompressionStream (works in modern browsers & Node 18+)
  if (typeof DecompressionStream !== "undefined") {
    for (const fmt of ["deflate", "deflate-raw"]) {
      try {
        const ds = new DecompressionStream(fmt);
        const writer = ds.writable.getWriter();
        writer.write(bytes);
        writer.close();
        const response = new Response(ds.readable);
        const buf = await response.arrayBuffer();
        return new Uint8Array(buf);
      } catch {
        // try next format
      }
    }
  }
  // Fallback for Node.js environments without DecompressionStream
  try {
    const zlib = await import("node:zlib");
    try {
      return new Uint8Array(zlib.inflateSync(bytes));
    } catch {
      return new Uint8Array(zlib.inflateRawSync(bytes));
    }
  } catch {
    return null;
  }
}

/**
 * Extract embedded ZUGFeRD / Factur-X / XRechnung XML from raw PDF bytes.
 * Handles both uncompressed and FlateDecode-compressed PDF streams.
 */
export async function extractXmlFromPdfBytes(inputBytes) {
  const bytes = inputBytes instanceof Uint8Array ? inputBytes : new Uint8Array(inputBytes);
  const latin1 = new TextDecoder("latin1");
  const utf8 = new TextDecoder("utf-8", { fatal: false });

  // 1) Fast path: uncompressed embedded XML inside PDF
  const rawFull = utf8.decode(bytes);
  if (isInvoiceXmlCandidate(rawFull)) {
    const extracted = extractXmlSubstring(rawFull);
    if (extracted) return extracted;
  }

  // 2) Scan all PDF `stream ... endstream` blocks and try FlateDecode decompression
  const streamToken = new Uint8Array([115, 116, 114, 101, 97, 109]); // "stream"
  const endStreamToken = new Uint8Array([101, 110, 100, 115, 116, 114, 101, 97, 109]); // "endstream"

  let pos = 0;
  while (pos < bytes.length) {
    const sIdx = findSequence(bytes, streamToken, pos);
    if (sIdx === -1) break;

    // Make sure this is not the "endstream" token
    if (sIdx >= 3 && bytes[sIdx - 3] === 101 && bytes[sIdx - 2] === 110 && bytes[sIdx - 1] === 100) {
      pos = sIdx + streamToken.length;
      continue;
    }

    let dataStart = sIdx + streamToken.length;
    if (bytes[dataStart] === 13 && bytes[dataStart + 1] === 10) dataStart += 2;
    else if (bytes[dataStart] === 10 || bytes[dataStart] === 13) dataStart += 1;
    else {
      pos = sIdx + streamToken.length;
      continue;
    }

    const eIdx = findSequence(bytes, endStreamToken, dataStart);
    if (eIdx === -1) break;

    let dataEnd = eIdx;
    while (dataEnd > dataStart && (bytes[dataEnd - 1] === 10 || bytes[dataEnd - 1] === 13)) {
      dataEnd--;
    }

    const dictWindowStart = Math.max(0, sIdx - 320);
    const dictText = latin1.decode(bytes.subarray(dictWindowStart, sIdx));
    const slice = bytes.subarray(dataStart, dataEnd);

    // Check raw slice first
    const sliceText = utf8.decode(slice);
    if (isInvoiceXmlCandidate(sliceText)) {
      const extracted = extractXmlSubstring(sliceText);
      if (extracted) return extracted;
    }

    // Try inflate if marked FlateDecode or looks like zlib stream
    const looksZlib = slice.length > 2 && slice[0] === 0x78 && (slice[1] === 0x9c || slice[1] === 0x01 || slice[1] === 0xda);
    if (dictText.includes("FlateDecode") || looksZlib) {
      const inflated = await tryInflateBytes(slice);
      if (inflated) {
        const text = utf8.decode(inflated);
        if (isInvoiceXmlCandidate(text)) {
          const extracted = extractXmlSubstring(text);
          if (extracted) return extracted;
        }
      }
    }

    pos = eIdx + endStreamToken.length;
  }

  throw new Error(
    "In dieser PDF-Datei wurde keine eingebettete ZUGFeRD-/XRechnung-XML-Datei gefunden. Bitte prüfen Sie, ob es sich um eine echte hybride E-Rechnung (kein normales PDF) handelt."
  );
}
