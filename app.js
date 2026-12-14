// State
let excelWorkbook = null;
let excelFileName = "";
let docFile = null;
let docFileName = "";
let docItems = null;
let exchangeDocItems = [];
let comparisonRows = [];

// DOM Elements
const excelInput = document.getElementById("excelInput");
const excelFileNameSpan = document.getElementById("excelFileName");
const excelStatus = document.getElementById("excelStatus");
const excelDropZone = document.getElementById("excelDropZone");

const docInput = document.getElementById("docInput");
const docFileNameSpan = document.getElementById("docFileName");
const docStatus = document.getElementById("docStatus");
const docDropZone = document.getElementById("docDropZone");

const exchInput = document.getElementById("exchInput");
const exchFileNameSpan = document.getElementById("exchFileName");
const exchStatus = document.getElementById("exchStatus");
const exchDropZone = document.getElementById("exchDropZone");

const compareBtn = document.getElementById("compareBtn");
const downloadBtn = document.getElementById("downloadBtn");

const statsContainer = document.getElementById("statsContainer");
const matchedCountEl = document.getElementById("matchedCount");
const excelUnmatchedCountEl = document.getElementById("excelUnmatchedCount");
const docUnmatchedCountEl = document.getElementById("docUnmatchedCount");
const totalRowCountEl = document.getElementById("totalRowCount");

const filterBar = document.getElementById("filterBar");
const statusFilter = document.getElementById("statusFilter");

const previewSection = document.getElementById("previewSection");
const previewTableBody = document.getElementById("previewTableBody");
const previewTableFoot = document.getElementById("previewTableFoot");
const previewCountBadge = document.getElementById("previewCountBadge");

// Event Listeners
excelInput.addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (file) handleExcelFile(file);
});

docInput.addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (file) handleDocFile(file);
});

if (exchInput) {
  exchInput.addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (file) handleExchangeDocFile(file);
  });
}

setupDragAndDrop(excelDropZone, handleExcelFile);
setupDragAndDrop(docDropZone, handleDocFile);
if (exchDropZone) {
  setupDragAndDrop(exchDropZone, handleExchangeDocFile);
}

function setupDragAndDrop(zone, handler) {
  zone.addEventListener("dragover", (e) => {
    e.preventDefault();
    zone.classList.add("drag-over");
  });
  zone.addEventListener("dragleave", () => {
    zone.classList.remove("drag-over");
  });
  zone.addEventListener("drop", (e) => {
    e.preventDefault();
    zone.classList.remove("drag-over");
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      handler(e.dataTransfer.files[0]);
    }
  });
}

function checkReadyToCompare() {
  if (excelWorkbook && docItems) {
    compareBtn.disabled = false;
  } else {
    compareBtn.disabled = true;
  }
}

function handleExcelFile(file) {
  excelFileName = file.name;
  excelFileNameSpan.textContent = "Change Excel File";
  excelStatus.textContent = `✓ Selected: ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
  excelStatus.className = "file-status active";
  excelDropZone.classList.add("loaded");

  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const data = new Uint8Array(e.target.result);
      excelWorkbook = XLSX.read(data, { type: "array" });
      checkReadyToCompare();
    } catch (err) {
      alert("Error reading Excel file: " + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

function handleDocFile(file) {
  docFile = file;
  docFileName = file.name;
  docItems = null;
  checkReadyToCompare();

  docFileNameSpan.textContent = "Change Sales PDF";
  docStatus.textContent = `⏳ Reading: ${file.name} (${(file.size / 1024).toFixed(1)} KB)...`;
  docStatus.className = "file-status active";
  docDropZone.classList.add("loaded");

  const reader = new FileReader();
  reader.onload = async (e) => {
    try {
      if (!window.pdfjsLib) {
        throw new Error("PDF.js library failed to load.");
      }
      pdfjsLib.GlobalWorkerOptions.workerSrc =
        "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
      const typedArray = new Uint8Array(e.target.result);
      const pdfDoc = await pdfjsLib.getDocument(typedArray).promise;
      docItems = await parseSalesPdf(pdfDoc);
      docStatus.textContent = `✓ Loaded ${docItems.length} items from ${file.name}`;
      checkReadyToCompare();
    } catch (err) {
      docItems = null;
      docStatus.textContent = `✗ Error reading PDF: ${file.name}`;
      docStatus.className = "file-status";
      docDropZone.classList.remove("loaded");
      checkReadyToCompare();
      alert("Error reading Daily Sales PDF: " + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

function handleExchangeDocFile(file) {
  if (exchFileNameSpan) exchFileNameSpan.textContent = "Change Exchange Docx";
  if (exchStatus) {
    exchStatus.textContent = `⏳ Reading: ${file.name} (${(file.size / 1024).toFixed(1)} KB)...`;
    exchStatus.className = "file-status active";
  }
  if (exchDropZone) exchDropZone.classList.add("loaded");

  const reader = new FileReader();
  reader.onload = async (e) => {
    try {
      const zip = await JSZip.loadAsync(e.target.result);
      const docXml = await zip.file("word/document.xml").async("text");
      exchangeDocItems = parseExchangeDocx(docXml);
      if (exchStatus) {
        exchStatus.textContent = `✓ Loaded ${exchangeDocItems.length} blue deleted bill item(s) from ${file.name}`;
      }
    } catch (err) {
      exchangeDocItems = [];
      if (exchStatus) {
        exchStatus.textContent = `✗ Error reading Exchange Docx`;
        exchStatus.className = "file-status";
      }
      if (exchDropZone) exchDropZone.classList.remove("loaded");
      alert("Error reading Exchange Docx: " + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

// Compare & Generate Logic
compareBtn.addEventListener("click", () => {
  if (!excelWorkbook || !docItems) {
    alert("Please upload both the Excel file and Daily Sales PDF (.pdf).");
    return;
  }
  executeComparison();
});

function executeComparison() {
  // 1. Extract and expand Excel Items
  const sheetName = excelWorkbook.SheetNames[0];
  const worksheet = excelWorkbook.Sheets[sheetName];
  const rawRows = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

  let headerRowIndex = -1;
  let colIndices = {
    invoiceNo: -1,
    productName: -1,
    model: -1,
    barcode: -1,
    quantity: -1,
    unitPrice: -1,
    discount: -1,
    billDiscount: -1,
    subTotal: -1,
  };

  for (let r = 0; r < Math.min(rawRows.length, 15); r++) {
    const row = rawRows[r] || [];
    const pIndex = row.findIndex(
      (c) => c && String(c).trim().toLowerCase() === "product name",
    );
    if (pIndex !== -1) {
      headerRowIndex = r;
      row.forEach((cellVal, idx) => {
        if (!cellVal) return;
        const col = String(cellVal).trim().toLowerCase();
        if (col === "product name") colIndices.productName = idx;
        else if (col === "invoice no." || col === "invoice no" || col === "invoiceno") colIndices.invoiceNo = idx;
        else if (col === "model") colIndices.model = idx;
        else if (col === "barcode") colIndices.barcode = idx;
        else if (col === "quantity" || col === "qty") colIndices.quantity = idx;
        else if (col === "unit price" || col === "unitprice")
          colIndices.unitPrice = idx;
        else if (col === "discount" || col === "dis") colIndices.discount = idx;
        else if (col === "bill discount" || col === "billdiscount") colIndices.billDiscount = idx;
        else if (col === "sub total" || col === "subtotal") colIndices.subTotal = idx;
      });
      break;
    }
  }

  if (headerRowIndex === -1 || colIndices.productName === -1) {
    alert("Could not locate 'Product Name' column in the Excel file.");
    return;
  }

  // Pre-pass: Group Excel lines by invoice to determine each invoice's Total Bill Discount and Total Gross/Subtotal
  // In Excel Sales Ledger, multi-item invoices have Invoice No. on the first row, and continuation rows have blank/null Invoice No.
  const rawExcelRows = [];
  let currentInvoiceGroup = 0;
  let currentInvoiceNo = "";

  for (let r = headerRowIndex + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!row || row.length === 0) continue;

    const prodName = colIndices.productName !== -1 && row[colIndices.productName] !== undefined
      ? String(row[colIndices.productName]).trim()
      : "";
    const bcode = colIndices.barcode !== -1 && row[colIndices.barcode] !== undefined
      ? String(row[colIndices.barcode]).trim()
      : "";
    if (!prodName && !bcode) continue;

    const rawInv = colIndices.invoiceNo !== -1 && row[colIndices.invoiceNo] !== undefined
      ? String(row[colIndices.invoiceNo]).trim()
      : "";
    if (rawInv) {
      currentInvoiceNo = rawInv;
      currentInvoiceGroup++;
    }

    let rawQty = 1;
    if (colIndices.quantity !== -1 && row[colIndices.quantity] !== undefined) {
      const parsedQty = parseFloat(row[colIndices.quantity]);
      if (!isNaN(parsedQty) && parsedQty !== 0) rawQty = Math.round(parsedQty);
    }
    const isExchanged = rawQty < 0;
    const qty = Math.abs(rawQty);

    const unitPriceNum = colIndices.unitPrice !== -1 && row[colIndices.unitPrice] !== undefined
      ? (typeof row[colIndices.unitPrice] === "number" ? row[colIndices.unitPrice] : parseFloat(String(row[colIndices.unitPrice]).replace(/,/g, "")) || 0)
      : 0;

    const lineDiscountNum = colIndices.discount !== -1 && row[colIndices.discount] !== undefined
      ? (typeof row[colIndices.discount] === "number" ? row[colIndices.discount] : parseFloat(String(row[colIndices.discount]).replace(/,/g, "")) || 0)
      : 0;

    const lineBillDiscountNum = colIndices.billDiscount !== -1 && row[colIndices.billDiscount] !== undefined
      ? (typeof row[colIndices.billDiscount] === "number" ? row[colIndices.billDiscount] : parseFloat(String(row[colIndices.billDiscount]).replace(/,/g, "")) || 0)
      : 0;

    const lineSubTotalNum = colIndices.subTotal !== -1 && row[colIndices.subTotal] !== undefined
      ? (typeof row[colIndices.subTotal] === "number" ? row[colIndices.subTotal] : parseFloat(String(row[colIndices.subTotal]).replace(/,/g, "")) || 0)
      : (unitPriceNum * qty);

    rawExcelRows.push({
      invoiceGroup: currentInvoiceGroup,
      invoiceNo: currentInvoiceNo,
      row: row,
      qty: qty,
      rawQty: rawQty,
      isExchanged: isExchanged,
      unitPriceNum: unitPriceNum,
      lineDiscountNum: lineDiscountNum,
      lineBillDiscountNum: lineBillDiscountNum,
      lineSubTotalNum: lineSubTotalNum,
    });
  }

  // Calculate total Bill Discount and total SubTotal per invoice group (positive sale rows only)
  const invoiceStats = {};
  for (const item of rawExcelRows) {
    if (item.isExchanged) continue;
    const grp = item.invoiceGroup;
    if (!invoiceStats[grp]) {
      invoiceStats[grp] = { totalBillDiscount: 0, totalSubTotal: 0 };
    }
    if (item.lineBillDiscountNum > 0) {
      invoiceStats[grp].totalBillDiscount += item.lineBillDiscountNum;
    }
    invoiceStats[grp].totalSubTotal += item.lineSubTotalNum;
  }

  const excelItems = [];
  for (const item of rawExcelRows) {
    const row = item.row;
    const productName =
      colIndices.productName !== -1 && row[colIndices.productName] !== undefined
        ? String(row[colIndices.productName]).trim()
        : "";
    const model =
      colIndices.model !== -1 && row[colIndices.model] !== undefined
        ? String(row[colIndices.model]).trim()
        : "";
    const barcode =
      colIndices.barcode !== -1 && row[colIndices.barcode] !== undefined
        ? String(row[colIndices.barcode]).trim()
        : "";

    const grpStats = invoiceStats[item.invoiceGroup] || { totalBillDiscount: 0, totalSubTotal: 0 };
    
    // Split ratio of bill discount:
    // If totalSubTotal > 0 and totalBillDiscount > 0, ratio = totalBillDiscount / totalSubTotal
    let billDiscountRatio = 0;
    if (grpStats.totalSubTotal > 0 && grpStats.totalBillDiscount > 0) {
      billDiscountRatio = grpStats.totalBillDiscount / grpStats.totalSubTotal;
    }

    // Line discount per unit
    const unitLineDiscount = item.qty > 0 ? (item.lineDiscountNum / item.qty) : item.lineDiscountNum;
    // Split of bill discount for 1 unit: (unitPrice * billDiscountRatio)
    const unitBillDiscount = Math.round(item.unitPriceNum * billDiscountRatio * 100) / 100;
    // Total discount per unit = item discount + split ratio of bill discount
    const totalUnitDiscount = Math.round((unitLineDiscount + unitBillDiscount) * 100) / 100;

    // Expand rows for Quantity > 1 (or |Quantity| for negative exchanged rows)
    const effectiveUnitPrice = item.isExchanged
      ? -Math.abs(item.unitPriceNum)
      : (item.unitPriceNum || (row[colIndices.unitPrice] !== undefined ? row[colIndices.unitPrice] : ""));
    const effectiveDiscount = item.isExchanged
      ? -Math.abs(totalUnitDiscount)
      : totalUnitDiscount;

    for (let i = 0; i < item.qty; i++) {
      excelItems.push({
        invoiceNo: item.invoiceNo,
        productName: productName,
        model: model,
        barcode: barcode,
        unitPrice: effectiveUnitPrice,
        discount: effectiveDiscount,
        isExchanged: item.isExchanged,
        rawQty: item.rawQty,
      });
    }
  }

  // 2. Daily Sales PDF items are already parsed into docItems.
  // Merge blue deleted-bill items from EBS Exchange Doc (.docx) ONLY when their Sale Date matches the EBS Daily Sales PDF.
  const ebsSaleDates = new Set(
    docItems.map((d) => normalizeDate(d.saleDate)).filter(Boolean)
  );
  const mergedExchangeItems = (exchangeDocItems || []).filter((ex) => {
    const exDate = normalizeDate(ex.saleDate);
    return exDate && ebsSaleDates.has(exDate);
  });
  const effectiveDocItems = [...docItems, ...mergedExchangeItems];

  // 3. Comparison & Matching by Model
  // Match key: Model (normalized uppercase)
  const docUsed = new Array(effectiveDocItems.length).fill(false);
  let matchedCount = 0;
  let exchangedCount = 0;
  let excelUnmatchedCount = 0;
  comparisonRows = [];

  for (const e of excelItems) {
    // Negative quantity in POS Excel indicates a returned/exchanged item
    if (e.isExchanged) {
      exchangedCount++;
      comparisonRows.push({
        status: "EXCHANGED",
        statusLabel: `Exchanged (Qty ${e.rawQty < 0 ? "-1" : e.rawQty})`,
        docSl: "-",
        excelInvoiceNo: e.invoiceNo || "-",
        pdfBillNo: "-",
        productName: e.productName,
        model: e.model,
        barcode: e.barcode,
        unitPrice: e.unitPrice,
        docUnitPrice: "-",
        priceDiff: "-",
        discount: e.discount,
        docDiscount: "-",
        discDiff: "-",
      });
      continue;
    }

    const eModelKey = (e.model || "").trim().toUpperCase();
    const eModelNorm = normalizeCode(e.model);
    const eBarcodeKey = (e.barcode || "").trim().toUpperCase();
    let matchedDocIdx = -1;
    let isPrefixMismatch = false;

    // PRIMARY KEY 1: Model Match
    // 1A. Exact Model match
    if (eModelKey) {
      for (let i = 0; i < effectiveDocItems.length; i++) {
        if (
          !docUsed[i] &&
          (effectiveDocItems[i].model || "").trim().toUpperCase() === eModelKey
        ) {
          matchedDocIdx = i;
          break;
        }
      }
    }

    // 1B. Normalized Model match (handles spacing/prefix differences e.g. "EF-2634-CPH J" vs "EF-2634-CPHJ" and "EF-26428-FTZF" vs "26428-FTZF")
    if (matchedDocIdx === -1 && eModelNorm) {
      for (let i = 0; i < effectiveDocItems.length; i++) {
        if (!docUsed[i]) {
          const dNorm = normalizeCode(effectiveDocItems[i].model);
          if (
            dNorm &&
            (dNorm === eModelNorm ||
              dNorm.includes(eModelNorm) ||
              eModelNorm.includes(dNorm))
          ) {
            matchedDocIdx = i;
            const dRaw = (effectiveDocItems[i].model || "").trim().toUpperCase();
            if (eModelKey !== dRaw) {
              isPrefixMismatch = true;
            }
            break;
          }
        }
      }
    }

    // PRIMARY KEY 2: Barcode (Excel) <=> Style No. (Doc)
    if (matchedDocIdx === -1 && eBarcodeKey) {
      for (let i = 0; i < effectiveDocItems.length; i++) {
        if (
          !docUsed[i] &&
          (effectiveDocItems[i].barcode || "").trim().toUpperCase() === eBarcodeKey
        ) {
          matchedDocIdx = i;
          const dRaw = (effectiveDocItems[i].model || "").trim().toUpperCase();
          if (eModelKey && dRaw && eModelKey !== dRaw) {
            isPrefixMismatch = true;
          }
          break;
        }
      }
    }

    if (matchedDocIdx !== -1) {
      docUsed[matchedDocIdx] = true;
      matchedCount++;
      const d = effectiveDocItems[matchedDocIdx];

      // Calculate differences
      const uPriceNum =
        typeof e.unitPrice === "number"
          ? e.unitPrice
          : parseFloat(String(e.unitPrice).replace(/,/g, ""));
      const docPriceNum =
        typeof d.unitPrice === "number"
          ? d.unitPrice
          : parseFloat(String(d.unitPrice).replace(/,/g, ""));
      const priceDiff =
        !isNaN(uPriceNum) && !isNaN(docPriceNum)
          ? Math.round((uPriceNum - docPriceNum) * 100) / 100
          : 0;

      const discNum =
        typeof e.discount === "number"
          ? e.discount
          : parseFloat(String(e.discount).replace(/,/g, ""));
      const docDiscNum =
        typeof d.discount === "number"
          ? d.discount
          : parseFloat(String(d.discount).replace(/,/g, ""));
      const discDiff =
        !isNaN(discNum) && !isNaN(docDiscNum)
          ? Math.round((discNum - docDiscNum) * 100) / 100
          : 0;

      const isOnlineVat = Math.abs(priceDiff) > 1;

      comparisonRows.push({
        status: isPrefixMismatch ? "PREFIX_MISMATCH" : "MATCHED",
        statusLabel: isPrefixMismatch ? "Prefix Mismatch" : "Matched",
        isOnlineVat: isOnlineVat,
        docSl: d.docSl || "-",
        excelInvoiceNo: e.invoiceNo || "-",
        pdfBillNo: d.billNo || "-",
        productName: e.productName,
        model: e.model,
        docModel: d.model,
        barcode: e.barcode,
        unitPrice: e.unitPrice,
        docUnitPrice: d.unitPrice,
        priceDiff: priceDiff,
        discount: e.discount,
        docDiscount: d.discount,
        discDiff: discDiff,
        docPaymentType: d.paymentType || "",
      });
    } else {
      // Excel item did NOT match with EBS Daily Sales PDF
      excelUnmatchedCount++;
      comparisonRows.push({
        status: "EXCEL_ONLY",
        statusLabel: "Excel Only",
        docSl: "-",
        excelInvoiceNo: e.invoiceNo || "-",
        pdfBillNo: "NOT MATCHED",
        productName: e.productName,
        model: e.model,
        barcode: e.barcode,
        unitPrice: e.unitPrice,
        docUnitPrice: "NOT MATCHED",
        priceDiff: "NOT MATCHED",
        discount: e.discount,
        docDiscount: "NOT MATCHED",
        discDiff: "NOT MATCHED",
      });
    }
  }

  // Remaining doc items not matched
  let docUnmatchedCount = 0;
  for (let i = 0; i < effectiveDocItems.length; i++) {
    if (!docUsed[i]) {
      docUnmatchedCount++;
      const d = effectiveDocItems[i];
      comparisonRows.push({
        status: "DOC_ONLY",
        statusLabel: "Doc Only",
        docSl: d.docSl || "-",
        excelInvoiceNo: "NOT MATCHED",
        pdfBillNo: d.billNo || "-",
        productName: d.goodsName,
        model: d.model,
        barcode: d.barcode,
        unitPrice: "NOT MATCHED",
        docUnitPrice: d.unitPrice,
        priceDiff: "NOT MATCHED",
        discount: "NOT MATCHED",
        docDiscount: d.discount,
        discDiff: "NOT MATCHED",
        docPaymentType: d.paymentType || "",
      });
    }
  }

  // Calculate Total Doc Cash and Doc Card from all doc items
  let totalDocCash = 0;
  let totalDocCard = 0;
  for (const d of effectiveDocItems) {
    const netVal = (typeof d.unitPrice === "number" ? d.unitPrice : parseFloat(String(d.unitPrice).replace(/,/g, "")) || 0)
      - (typeof d.discount === "number" ? d.discount : parseFloat(String(d.discount).replace(/,/g, "")) || 0);
    const pType = (d.paymentType || "").trim().toUpperCase();
    if (pType === "BDT" || pType === "CASH") {
      totalDocCash += netVal;
    } else {
      totalDocCard += netVal;
    }
  }

  // 4. Update Stats UI
  matchedCountEl.textContent = matchedCount;
  excelUnmatchedCountEl.textContent = excelUnmatchedCount;
  docUnmatchedCountEl.textContent = docUnmatchedCount;
  const exchangedCountEl = document.getElementById("exchangedCount");
  if (exchangedCountEl) exchangedCountEl.textContent = exchangedCount;
  const docCashTotalEl = document.getElementById("docCashTotal");
  if (docCashTotalEl) {
    docCashTotalEl.textContent = Math.round(totalDocCash).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  const docCardTotalEl = document.getElementById("docCardTotal");
  if (docCardTotalEl) {
    docCardTotalEl.textContent = Math.round(totalDocCard).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  totalRowCountEl.textContent = comparisonRows.length;
  statsContainer.style.display = "grid";
  filterBar.style.display = "flex";

  // 5. Render Preview Table
  renderFilteredRows();

  // 6. Show Download Button
  downloadBtn.style.display = "inline-flex";
}

// Helper to normalize DD/MM/YYYY dates for comparison
function normalizeDate(str) {
  const s = String(str || "").trim();
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (!m) return s.toUpperCase();
  const d = m[1].padStart(2, "0");
  const mo = m[2].padStart(2, "0");
  const y = m[3].length === 2 ? "20" + m[3] : m[3];
  return `${d}/${mo}/${y}`;
}

// Helper to detect blue text color hex (e.g. "0000FF")
function isBlueColorHex(hex) {
  const clean = String(hex || "").replace(/^#/, "").trim();
  if (!/^[0-9A-Fa-f]{6}$/.test(clean)) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return b > 150 && b > r + 50 && b > g + 50;
}

// XML parser for EBS Exchange Docx ("Previous Bill Changes Goods Information"):
// Extracts ONLY blue-colored Previous Bill rows (old bills deleted from EBS Daily Sales PDF).
function parseExchangeDocx(xmlStr) {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlStr, "application/xml");
  const pNodes = xmlDoc.getElementsByTagName("w:p");

  const items = [];
  for (let i = 0; i < pNodes.length; i++) {
    const p = pNodes[i];
    const rNodes = p.getElementsByTagName("w:r");
    let lineStr = "";
    let primaryColor = "";

    for (let j = 0; j < rNodes.length; j++) {
      const r = rNodes[j];
      const tabs = r.getElementsByTagName("w:tab");
      for (let t = 0; t < tabs.length; t++) lineStr += "\t";

      let runText = "";
      const tNodes = r.getElementsByTagName("w:t");
      for (let t = 0; t < tNodes.length; t++) {
        runText += tNodes[t].textContent || "";
      }
      lineStr += runText;

      // Capture the color of the first non-empty text run (Sale Date / Bill Number)
      if (!primaryColor && runText.trim()) {
        const colorNodes = r.getElementsByTagName("w:color");
        if (colorNodes.length > 0) {
          primaryColor = colorNodes[0].getAttribute("w:val") || "";
        }
      }
    }

    lineStr = lineStr.trim();
    if (!lineStr || !isBlueColorHex(primaryColor)) continue;

    const parts = lineStr
      .split("\t")
      .map((s) => s.trim())
      .filter(Boolean);

    // Data rows start with Sale Date (e.g. 07/12/2026) and have at least 7 tab columns:
    // Sale Date | Bill Number | Goods Description | Barcode No. | StyleNo. | Unit Price | Unit Dis.. | Pay Type
    if (parts.length >= 7 && /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(parts[0])) {
      const saleDate = parts[0];
      const billNo = parts[1] || "";
      const goodsName = parts[2] || "";
      const styleNo = parts[4] || "";
      const priceNum = parseFloat((parts[5] || "").replace(/,/g, ""));
      const disNum = parseFloat((parts[6] || "").replace(/,/g, ""));
      const paymentType = (parts[7] || "BDT").trim();

      items.push({
        docSl: "EXCH",
        saleDate: saleDate,
        billNo: billNo,
        goodsName: goodsName,
        model: "",
        barcode: styleNo,
        unitPrice: isNaN(priceNum) ? parts[5] : priceNum,
        discount: isNaN(disNum) ? parts[6] : disNum,
        paymentType: paymentType,
      });
    }
  }

  return items;
}

// Join PDF text cells without inserting spaces around hyphens, slashes, or inner parentheses
function joinPdfCells(cells) {
  let out = "";
  for (let i = 0; i < cells.length; i++) {
    const cur = cells[i].str;
    if (i === 0) {
      out = cur;
    } else {
      const prev = cells[i - 1].str;
      const noSpace =
        cur === "-" ||
        prev.endsWith("-") ||
        cur === "/" ||
        prev.endsWith("/") ||
        cur.startsWith(")") ||
        prev.endsWith("(");
      out += (noSpace ? "" : " ") + cur;
    }
  }
  return out.trim();
}

// Helper to normalize model string (removes hyphens, spaces, punctuation for robust comparison)
function normalizeCode(str) {
  return String(str || "")
    .replace(/[^A-Za-z0-9]/g, "")
    .toUpperCase();
}

// PDF parser for Daily Sales Information PDF
async function parseSalesPdf(pdfDoc) {
  const items = [];

  for (let pageNum = 1; pageNum <= pdfDoc.numPages; pageNum++) {
    const page = await pdfDoc.getPage(pageNum);
    const textContent = await page.getTextContent();

    const rawItems = textContent.items
      .filter((it) => it.str && it.str.trim() !== "")
      .map((it) => ({
        x: it.transform[4],
        y: it.transform[5],
        str: it.str.trim(),
      }));

    // Sort top-to-bottom (Y descending)
    rawItems.sort((a, b) => b.y - a.y);

    // Cluster items into visual rows (3.5pt Y tolerance handles minor baseline offsets across columns)
    const rows = [];
    for (const it of rawItems) {
      let targetRow = null;
      for (const row of rows) {
        if (Math.abs(row.y - it.y) <= 3.5) {
          targetRow = row;
          break;
        }
      }
      if (!targetRow) {
        targetRow = { y: it.y, cells: [] };
        rows.push(targetRow);
      }
      targetRow.cells.push(it);
    }

    for (const row of rows) {
      row.cells.sort((a, b) => a.x - b.x);
    }

    // Default column X boundaries (calibrated to Daily Sales Information PDF layout)
    let colX = {
      billNo: 38,
      goodsName: 83,
      styleNo: 231,
      unitPrice: 297,
      uDis: 343,
      paymentType: 374,
      saleDate: 460,
      saleTime: 515,
    };

    // Dynamically refine column boundaries from the table header row
    for (const row of rows) {
      const rowText = row.cells.map((c) => c.str.toLowerCase()).join(" ");
      if (
        rowText.includes("bill number") &&
        rowText.includes("goods name") &&
        rowText.includes("style no")
      ) {
        const findCol = (kw) =>
          row.cells.find((c) => c.str.toLowerCase().includes(kw));
        const cBill = findCol("bill");
        const cGoods = findCol("goods");
        const cStyle = findCol("style");
        const cPrice = findCol("unit");
        const cDis = findCol("u.");
        const cPay = findCol("payment");
        const saleCols = row.cells.filter((c) =>
          c.str.toLowerCase().includes("sale")
        );
        const cDate = saleCols[0] || findCol("date");
        const cTime = saleCols[1] || findCol("time");
        if (cBill && cGoods && cStyle && cPrice && cDis && cPay && cDate) {
          colX = {
            billNo: cBill.x - 5,
            goodsName: Math.min(cBill.x + 48, cGoods.x - 30),
            styleNo: cStyle.x - 15,
            unitPrice: cPrice.x - 10,
            uDis: cDis.x - 10,
            paymentType: (cDis.x + cPay.x) / 2,
            saleDate: cDate.x - 8,
            saleTime: cTime ? cTime.x - 8 : cDate.x + 45,
          };
        }
        break;
      }
    }

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      const rowText = row.cells.map((c) => c.str).join(" ").trim();
      const lowerText = rowText.toLowerCase();

      // Skip headers, page numbers, and summary totals
      if (
        lowerText.includes("daily sales information") ||
        lowerText.includes("bill number") ||
        lowerText.startsWith("from :") ||
        lowerText.startsWith("to :") ||
        lowerText.startsWith("easy -") ||
        lowerText.startsWith("sub total") ||
        lowerText.startsWith("total ") ||
        /^page\s+\d+\s+of\s+\d+$/i.test(rowText)
      ) {
        continue;
      }

      // Wrapped model line in the Goods Name column (e.g. "26941-CJHD", "26936-CTF (C)")
      const isOverflowLine =
        row.cells.length > 0 &&
        row.cells.every((c) => c.x >= colX.goodsName && c.x < colX.styleNo);

      if (isOverflowLine && items.length > 0) {
        const overflowText = joinPdfCells(row.cells);
        const prev = items[items.length - 1];
        if (prev._hadSplitGoods) {
          prev.model = (prev.model ? prev.model + " " : "") + overflowText;
        } else {
          prev.goodsName = prev.goodsName + (prev.model ? " " + prev.model : "");
          prev.model = overflowText;
          prev._hadSplitGoods = true;
        }
        continue;
      }

      if (row.cells.length < 5) continue;

      let billNo = "";
      const goodsCells = [];
      let styleNo = "";
      let priceStr = "";
      let disStr = "";
      const payParts = [];
      let saleDate = "";

      for (const c of row.cells) {
        if (c.x < colX.goodsName) {
          billNo += (billNo ? " " : "") + c.str;
        } else if (c.x < colX.styleNo) {
          goodsCells.push(c);
        } else if (c.x < colX.unitPrice) {
          styleNo += (styleNo ? " " : "") + c.str;
        } else if (c.x < colX.uDis) {
          priceStr = c.str;
        } else if (c.x < colX.paymentType) {
          disStr = c.str;
        } else if (c.x < colX.saleDate) {
          payParts.push(c.str);
        } else if (c.x < colX.saleTime) {
          saleDate += (saleDate ? " " : "") + c.str;
        }
      }

      const goodsField = joinPdfCells(goodsCells);
      const paymentType = payParts.join(" ").trim();

      if (!billNo && !styleNo && !goodsField) continue;

      let model = "";
      let goodsName = goodsField;
      const tokens = goodsField.split(/\s+/);
      if (tokens.length > 1) {
        model = tokens[tokens.length - 1].trim();
        goodsName = tokens.slice(0, -1).join(" ");
      } else {
        model = tokens[0] || "";
      }

      const priceNum = parseFloat(priceStr.replace(/,/g, ""));
      const disNum = parseFloat(disStr.replace(/,/g, ""));

      items.push({
        docSl: items.length + 1,
        saleDate: saleDate.trim(),
        billNo: billNo.trim(),
        goodsName: goodsName,
        model: model,
        barcode: styleNo.trim(),
        unitPrice: isNaN(priceNum) ? priceStr : priceNum,
        discount: isNaN(disNum) ? disStr : disNum,
        paymentType: paymentType,
        _hadSplitGoods: false,
      });
    }
  }

  for (const it of items) {
    delete it._hadSplitGoods;
  }

  return items;
}

// Join PDF text cells without inserting spaces around hyphens, slashes, or inner parentheses
function joinPdfCells(cells) {
  let out = "";
  for (let i = 0; i < cells.length; i++) {
    const cur = cells[i].str;
    if (i === 0) {
      out = cur;
    } else {
      const prev = cells[i - 1].str;
      const noSpace =
        cur === "-" ||
        prev.endsWith("-") ||
        cur === "/" ||
        prev.endsWith("/") ||
        cur.startsWith(")") ||
        prev.endsWith("(");
      out += (noSpace ? "" : " ") + cur;
    }
  }
  return out.trim();
}

// Filter handling
statusFilter.addEventListener("change", () => {
  renderFilteredRows();
});

function renderFilteredRows() {
  const filterVal = statusFilter.value;
  let filtered = comparisonRows;

  if (filterVal === "MATCHED") {
    filtered = comparisonRows.filter((r) => r.status === "MATCHED");
  } else if (filterVal === "EXCHANGED") {
    filtered = comparisonRows.filter((r) => r.status === "EXCHANGED");
  } else if (filterVal === "PREFIX_MISMATCH") {
    filtered = comparisonRows.filter((r) => r.status === "PREFIX_MISMATCH");
  } else if (filterVal === "ONLINE_VAT") {
    filtered = comparisonRows.filter((r) => r.isOnlineVat);
  } else if (filterVal === "UNMATCHED") {
    filtered = comparisonRows.filter(
      (r) => r.status === "EXCEL_ONLY" || r.status === "DOC_ONLY"
    );
  } else if (filterVal === "EXCEL_ONLY") {
    filtered = comparisonRows.filter((r) => r.status === "EXCEL_ONLY");
  } else if (filterVal === "DOC_ONLY") {
    filtered = comparisonRows.filter((r) => r.status === "DOC_ONLY");
  }

  renderPreview(filtered);
}

// Render Preview Table
function renderPreview(rows) {
  previewSection.style.display = "block";
  previewCountBadge.textContent = `${rows.length} rows displayed`;
  previewTableBody.innerHTML = "";

  // Render all rows directly in the browser
  for (let i = 0; i < rows.length; i++) {
    const item = rows[i];
    const tr = document.createElement("tr");

    let rowClass = "row-matched";
    let tagClass = "matched";
    if (item.status === "EXCHANGED") {
      rowClass = "row-pdf-plugged";
      tagClass = "pdf-plugged";
    } else if (item.status === "PREFIX_MISMATCH") {
      rowClass = "row-prefix-mismatch";
      tagClass = "prefix-mismatch";
    } else if (item.status === "EXCEL_ONLY") {
      rowClass = "row-excel-only";
      tagClass = "excel-only";
    } else if (item.status === "DOC_ONLY") {
      rowClass = "row-doc-only";
      tagClass = "doc-only";
    }
    tr.className = rowClass;

    const unitPriceDisplay =
      item.unitPrice === "NOT MATCHED"
        ? `<span class="unmatched-cell">NOT MATCHED</span>`
        : typeof item.unitPrice === "number"
          ? item.unitPrice.toLocaleString()
          : escapeHtml(item.unitPrice);

    const docPriceDisplay =
      item.docUnitPrice === "NOT MATCHED"
        ? `<span class="unmatched-cell">NOT MATCHED</span>`
        : typeof item.docUnitPrice === "number"
          ? item.docUnitPrice.toLocaleString()
          : escapeHtml(item.docUnitPrice);

    const discountDisplay =
      item.discount === "NOT MATCHED"
        ? `<span class="unmatched-cell">NOT MATCHED</span>`
        : escapeHtml(item.discount);

    const docDiscountDisplay =
      item.docDiscount === "NOT MATCHED"
        ? `<span class="unmatched-cell">NOT MATCHED</span>`
        : escapeHtml(item.docDiscount);

    // Format difference values
    let priceDiffDisplay = `<span class="unmatched-cell">NOT MATCHED</span>`;
    let priceDiffClass = "col-diff-cell";
    if (item.priceDiff === "-") {
      priceDiffDisplay = `<span class="unmatched-cell">-</span>`;
      priceDiffClass += " diff-zero";
    } else if (item.priceDiff !== "NOT MATCHED") {
      const diffVal = Number(item.priceDiff);
      const sign = diffVal > 0 ? "+" : "";
      priceDiffDisplay = `${sign}${diffVal.toFixed(2)}`;
      priceDiffClass +=
        diffVal === 0
          ? " diff-zero"
          : diffVal > 0
            ? " diff-positive"
            : " diff-negative";
    }

    let discDiffDisplay = `<span class="unmatched-cell">NOT MATCHED</span>`;
    let discDiffClass = "col-diff-cell";
    if (item.discDiff === "-") {
      discDiffDisplay = `<span class="unmatched-cell">-</span>`;
      discDiffClass += " diff-zero";
    } else if (item.discDiff !== "NOT MATCHED") {
      const diffVal = Number(item.discDiff);
      const sign = diffVal > 0 ? "+" : "";
      discDiffDisplay = `${sign}${diffVal.toFixed(2)}`;
      discDiffClass +=
        diffVal === 0
          ? " diff-zero"
          : diffVal > 0
            ? " diff-positive"
            : " diff-negative";
    }

    let modelDisplay = `<code>${escapeHtml(item.model)}</code>`;
    if (item.status === "PREFIX_MISMATCH" && item.docModel && item.model !== item.docModel) {
      modelDisplay = `<code>${escapeHtml(item.model)}</code><div style="font-size:0.75rem; color:#f59e0b; margin-top:2px;">(Doc: ${escapeHtml(item.docModel)})</div>`;
    }

    let statusColContent = `<span class="status-tag ${tagClass}">${escapeHtml(item.statusLabel)}</span>`;
    if (item.isOnlineVat) {
      statusColContent += `<div><span class="badge-online-vat">Online-15% Vat</span></div>`;
    }

    const excelInvDisplay =
      item.excelInvoiceNo === "NOT MATCHED"
        ? `<span class="unmatched-cell">NOT MATCHED</span>`
        : item.excelInvoiceNo && item.excelInvoiceNo !== "-"
          ? `<code>${escapeHtml(item.excelInvoiceNo)}</code>`
          : `<span class="unmatched-cell">-</span>`;

    const pdfBillDisplay =
      item.pdfBillNo === "NOT MATCHED"
        ? `<span class="unmatched-cell">NOT MATCHED</span>`
        : item.pdfBillNo && item.pdfBillNo !== "-"
          ? `<code>${escapeHtml(item.pdfBillNo)}</code>`
          : `<span class="unmatched-cell">-</span>`;

    tr.innerHTML = `
      <td style="color: var(--text-secondary);">${i + 1}</td>
      <td style="font-weight: 700; color: var(--accent-blue); text-align: center;">${item.docSl !== "-" ? item.docSl : `<span class="unmatched-cell">-</span>`}</td>
      <td>${statusColContent}</td>
      <td>${excelInvDisplay}</td>
      <td style="background: rgba(56, 189, 248, 0.05);">${pdfBillDisplay}</td>
      <td style="font-weight: 600;">${escapeHtml(item.productName)}</td>
      <td>${modelDisplay}</td>
      <td><code>${escapeHtml(item.barcode)}</code></td>
      <td>${unitPriceDisplay}</td>
      <td style="background: rgba(56, 189, 248, 0.05); font-weight: 600;">${docPriceDisplay}</td>
      <td class="${priceDiffClass}">${priceDiffDisplay}</td>
      <td>${discountDisplay}</td>
      <td style="background: rgba(56, 189, 248, 0.05); font-weight: 600;">${docDiscountDisplay}</td>
      <td class="${discDiffClass}">${discDiffDisplay}</td>
    `;
    previewTableBody.appendChild(tr);
  }

  // Calculate and render Sums in Table Footer
  let sumUnitPrice = 0;
  let sumDocUnitPrice = 0;
  let sumPriceDiff = 0;
  let sumDiscount = 0;
  let sumDocDiscount = 0;
  let sumDiscDiff = 0;

  for (const r of rows) {
    if (typeof r.unitPrice === "number") sumUnitPrice += r.unitPrice;
    if (typeof r.docUnitPrice === "number") sumDocUnitPrice += r.docUnitPrice;
    if (typeof r.priceDiff === "number") sumPriceDiff += r.priceDiff;
    if (typeof r.discount === "number") sumDiscount += r.discount;
    if (typeof r.docDiscount === "number") sumDocDiscount += r.docDiscount;
    if (typeof r.discDiff === "number") sumDiscDiff += r.discDiff;
  }

  // Calculate Doc Cash and Doc Card for currently displayed rows
  let rowDocCash = 0;
  let rowDocCard = 0;
  for (const r of rows) {
    if (r.docUnitPrice !== "NOT MATCHED" && r.docUnitPrice !== "-") {
      const pVal = typeof r.docUnitPrice === "number" ? r.docUnitPrice : parseFloat(String(r.docUnitPrice).replace(/,/g, "")) || 0;
      const dVal = (r.docDiscount !== "NOT MATCHED" && r.docDiscount !== "-") ? (typeof r.docDiscount === "number" ? r.docDiscount : parseFloat(String(r.docDiscount).replace(/,/g, "")) || 0) : 0;
      const netVal = pVal - dVal;
      const pType = (r.docPaymentType || "").trim().toUpperCase();
      if (pType === "BDT" || pType === "CASH") {
        rowDocCash += netVal;
      } else if (pType) {
        rowDocCard += netVal;
      }
    }
  }

  if (previewTableFoot) {
    previewTableFoot.innerHTML = `
      <tr>
        <td colspan="8" class="total-label">TOTAL / SUM (${rows.length} rows)</td>
        <td class="sum-value">${sumUnitPrice.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        <td class="sum-value">${sumDocUnitPrice.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        <td class="sum-diff">${sumPriceDiff > 0 ? "+" : ""}${sumPriceDiff.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        <td class="sum-value">${sumDiscount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        <td class="sum-value">${sumDocDiscount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        <td class="sum-diff">${sumDiscDiff > 0 ? "+" : ""}${sumDiscDiff.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
      </tr>
      <tr class="footer-payment-row">
        <td colspan="8" class="total-label" style="color: #94a3b8;">DOC PAYMENT BREAKDOWN:</td>
        <td colspan="3">
          <span class="payment-tag-cash">💵 Doc Cash (BDT): ${rowDocCash.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
        </td>
        <td colspan="3">
          <span class="payment-tag-card">💳 Doc Card (Other): ${rowDocCard.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
        </td>
      </tr>
    `;
  }
}

// Download Excel with Colors, Differences, Doc SL, and Sums row
downloadBtn.addEventListener("click", () => {
  if (comparisonRows.length === 0) return;

  // Prepare worksheet data with requested columns
  const exportData = comparisonRows.map((r) => {
    let statusText = r.statusLabel;
    if (r.isOnlineVat) {
      statusText += " (Online-15% Vat)";
    }
    return {
      Status: statusText,
      "Doc SL": r.docSl,
      "Excel Invoice": r.excelInvoiceNo,
      "PDF Bill No.": r.pdfBillNo,
      "Product Name": r.productName,
      Model: r.model,
      Barcode: r.barcode,
      "Unit price": r.unitPrice,
      "doc u. price": r.docUnitPrice,
      "Price Diff": r.priceDiff,
      Discount: r.discount,
      "doc discount": r.docDiscount,
      "Disc Diff": r.discDiff,
    };
  });

  // Calculate totals for sums row
  let sumUnitPrice = 0;
  let sumDocUnitPrice = 0;
  let sumPriceDiff = 0;
  let sumDiscount = 0;
  let sumDocDiscount = 0;
  let sumDiscDiff = 0;

  for (const r of comparisonRows) {
    if (typeof r.unitPrice === "number") sumUnitPrice += r.unitPrice;
    if (typeof r.docUnitPrice === "number") sumDocUnitPrice += r.docUnitPrice;
    if (typeof r.priceDiff === "number") sumPriceDiff += r.priceDiff;
    if (typeof r.discount === "number") sumDiscount += r.discount;
    if (typeof r.docDiscount === "number") sumDocDiscount += r.docDiscount;
    if (typeof r.discDiff === "number") sumDiscDiff += r.discDiff;
  }

  // Append Total / Sum Row
  exportData.push({
    Status: "TOTAL SUM",
    "Doc SL": "",
    "Excel Invoice": "",
    "PDF Bill No.": "",
    "Product Name": "",
    Model: "",
    Barcode: "",
    "Unit price": Math.round(sumUnitPrice * 100) / 100,
    "doc u. price": Math.round(sumDocUnitPrice * 100) / 100,
    "Price Diff": Math.round(sumPriceDiff * 100) / 100,
    Discount: Math.round(sumDiscount * 100) / 100,
    "doc discount": Math.round(sumDocDiscount * 100) / 100,
    "Disc Diff": Math.round(sumDiscDiff * 100) / 100,
  });

  // Calculate overall Doc Cash and Doc Card for export
  let expDocCash = 0;
  let expDocCard = 0;
  for (const r of comparisonRows) {
    if (r.docUnitPrice !== "NOT MATCHED" && r.docUnitPrice !== "-") {
      const pVal = typeof r.docUnitPrice === "number" ? r.docUnitPrice : parseFloat(String(r.docUnitPrice).replace(/,/g, "")) || 0;
      const dVal = (r.docDiscount !== "NOT MATCHED" && r.docDiscount !== "-") ? (typeof r.docDiscount === "number" ? r.docDiscount : parseFloat(String(r.docDiscount).replace(/,/g, "")) || 0) : 0;
      const netVal = pVal - dVal;
      const pType = (r.docPaymentType || "").trim().toUpperCase();
      if (pType === "BDT" || pType === "CASH") {
        expDocCash += netVal;
      } else if (pType) {
        expDocCard += netVal;
      }
    }
  }

  exportData.push({
    Status: "DOC CASH (BDT)",
    "Doc SL": "",
    "Excel Invoice": "",
    "PDF Bill No.": "",
    "Product Name": "",
    Model: "",
    Barcode: "",
    "Unit price": "",
    "doc u. price": Math.round(expDocCash * 100) / 100,
    "Price Diff": "",
    Discount: "",
    "doc discount": "",
    "Disc Diff": "",
  });

  exportData.push({
    Status: "DOC CARD (OTHER)",
    "Doc SL": "",
    "Excel Invoice": "",
    "PDF Bill No.": "",
    "Product Name": "",
    Model: "",
    Barcode: "",
    "Unit price": "",
    "doc u. price": Math.round(expDocCard * 100) / 100,
    "Price Diff": "",
    Discount: "",
    "doc discount": "",
    "Disc Diff": "",
  });

  const worksheet = XLSX.utils.json_to_sheet(exportData);

  // Set column widths
  worksheet["!cols"] = [
    { wch: 14 }, // Status
    { wch: 10 }, // Doc SL
    { wch: 22 }, // Excel Invoice
    { wch: 14 }, // PDF Bill No.
    { wch: 28 }, // Product Name
    { wch: 18 }, // Model
    { wch: 18 }, // Barcode
    { wch: 14 }, // Unit price
    { wch: 15 }, // doc u. price
    { wch: 14 }, // Price Diff
    { wch: 12 }, // Discount
    { wch: 15 }, // doc discount
    { wch: 14 }, // Disc Diff
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Reconciliation Result");

  XLSX.writeFile(workbook, "Sales_Reconciliation_Comparison.xlsx");
});

function escapeHtml(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
