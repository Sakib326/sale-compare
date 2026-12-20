// State
let excelWorkbook = null;
let excelFileName = "";
let docFile = null;
let docFileName = "";
let docItems = null;
let exchangeDocItems = [];
let posExchangePdfItems = [];
let rawExchangeDocData = { rows: [] };
let alignedDocxBlob = null;
let alignedDocxFileName = "";
let activeView = "CARD";
let viewState = {
  CARD: [],
  CASH: [],
  ALL: [],
  posExchange: [],
  ebsExchange: [],
  posExchangePdf: [],
  suggestions: [],
  stats: {},
};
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
const downloadAlignedDocBtn = document.getElementById("downloadAlignedDocBtn");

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

const viewTabs = document.getElementById("viewTabs");
const tabBadgeCard = document.getElementById("tabBadgeCard");
const tabBadgeCash = document.getElementById("tabBadgeCash");
const tabBadgeExchange = document.getElementById("tabBadgeExchange");
const tabBadgeAll = document.getElementById("tabBadgeAll");

const exchangeSection = document.getElementById("exchangeSection");
const exchangeCountBadge = document.getElementById("exchangeCountBadge");
const posExchangeBody = document.getElementById("posExchangeBody");
const posExchangeFoot = document.getElementById("posExchangeFoot");
const ebsExchangeBody = document.getElementById("ebsExchangeBody");
const ebsExchangeFoot = document.getElementById("ebsExchangeFoot");
const posExchInput = document.getElementById("posExchInput");
const posExchFileNameSpan = document.getElementById("posExchFileName");
const posExchStatus = document.getElementById("posExchStatus");
const posExchDropZone = document.getElementById("posExchDropZone");
const posExchPdfBody = document.getElementById("posExchPdfBody");
const posExchPdfFoot = document.getElementById("posExchPdfFoot");

const suggestionsSection = document.getElementById("suggestionsSection");
const suggestionsList = document.getElementById("suggestionsList");
const suggestionsCountBadge = document.getElementById("suggestionsCountBadge");
const suggestionsSummary = document.getElementById("suggestionsSummary");
const finalDeleteChangeEl = document.getElementById("finalDeleteChange");
const finalAddChangeEl = document.getElementById("finalAddChange");
const finalEditChangeEl = document.getElementById("finalEditChange");
const finalCashChangeEl = document.getElementById("finalCashChange");
const finalCardChangeEl = document.getElementById("finalCardChange");
const finalAmountChangeEl = document.getElementById("finalAmountChange");
const suggestionsFinalBanner = document.getElementById("suggestionsFinalBanner");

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

if (posExchInput) {
  posExchInput.addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (file) handlePosExchangePdfFile(file);
  });
}

setupDragAndDrop(excelDropZone, handleExcelFile);
setupDragAndDrop(docDropZone, handleDocFile);
if (exchDropZone) {
  setupDragAndDrop(exchDropZone, handleExchangeDocFile);
}
if (posExchDropZone) {
  setupDragAndDrop(posExchDropZone, handlePosExchangePdfFile);
}

if (viewTabs) {
  viewTabs.addEventListener("click", (e) => {
    const btn = e.target.closest(".view-tab");
    if (!btn) return;
    const view = btn.getAttribute("data-view");
    if (view) switchView(view);
  });
}

if (downloadAlignedDocBtn) {
  downloadAlignedDocBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    if (!alignedDocxBlob) return;
    const url = URL.createObjectURL(alignedDocxBlob);
    const a = document.createElement("a");
    a.href = url;
    a.download = alignedDocxFileName || "Exchange_Aligned.docx";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  });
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

function readPdfDocumentFromFile(file) {
  return new Promise((resolve, reject) => {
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
        resolve(pdfDoc);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(reader.error || new Error("Failed to read PDF file."));
    reader.readAsArrayBuffer(file);
  });
}

async function handleDocFile(file) {
  docFile = file;
  docFileName = file.name;
  docItems = null;
  checkReadyToCompare();

  docFileNameSpan.textContent = "Change Sales PDF";
  docStatus.textContent = `⏳ Reading: ${file.name} (${(file.size / 1024).toFixed(1)} KB)...`;
  docStatus.className = "file-status active";
  docDropZone.classList.add("loaded");

  try {
    const pdfDoc = await readPdfDocumentFromFile(file);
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
}

async function handlePosExchangePdfFile(file) {
  posExchangePdfItems = [];
  if (posExchFileNameSpan) posExchFileNameSpan.textContent = "Change POS Exch PDF";
  if (posExchStatus) {
    posExchStatus.textContent = `⏳ Reading: ${file.name} (${(file.size / 1024).toFixed(1)} KB)...`;
    posExchStatus.className = "file-status active";
  }
  if (posExchDropZone) posExchDropZone.classList.add("loaded");

  try {
    const pdfDoc = await readPdfDocumentFromFile(file);
    posExchangePdfItems = await parsePosExchangePdf(pdfDoc);
    const pairCount = new Set(posExchangePdfItems.map((r) => r.pairSl).filter(Boolean)).size;
    if (posExchStatus) {
      posExchStatus.textContent = `✓ Loaded ${posExchangePdfItems.length} rows (${pairCount} pair${pairCount === 1 ? "" : "s"}) from ${file.name}`;
    }
  } catch (err) {
    posExchangePdfItems = [];
    if (posExchStatus) {
      posExchStatus.textContent = `✗ Error reading POS Exchange PDF`;
      posExchStatus.className = "file-status";
    }
    if (posExchDropZone) posExchDropZone.classList.remove("loaded");
    alert("Error reading POS Exchange PDF: " + err.message);
  }
}

function handleExchangeDocFile(file) {
  alignedDocxBlob = null;
  alignedDocxFileName = file.name.replace(/\.docx$/i, "") + "_aligned.docx";
  if (downloadAlignedDocBtn) downloadAlignedDocBtn.style.display = "none";
  if (exchFileNameSpan) exchFileNameSpan.textContent = "Change Exchange Docx";
  if (exchStatus) {
    exchStatus.textContent = `⏳ Fixing alignment & reading: ${file.name} (${(file.size / 1024).toFixed(1)} KB)...`;
    exchStatus.className = "file-status active";
  }
  if (exchDropZone) exchDropZone.classList.add("loaded");

  const reader = new FileReader();
  reader.onload = async (e) => {
    try {
      const zip = await JSZip.loadAsync(e.target.result);
      const docXml = await zip.file("word/document.xml").async("text");
      const parsedData = extractExchangeDocxData(docXml);
      rawExchangeDocData = parsedData;
      alignedDocxBlob = await buildAlignedExchangeDocx(zip, docXml, parsedData);
      exchangeDocItems = parsedData.rows
        .filter((r) => r.type === "BLUE")
        .map((r) => ({
          docSl: "EXCH",
          saleDate: r.saleDate,
          billNo: r.billNo,
          goodsName: r.goodsName,
          model: "",
          barcode: r.styleNo,
          unitPrice: r.unitPrice,
          discount: r.discount,
          paymentType: r.paymentType,
        }));
      if (exchStatus) {
        exchStatus.textContent = `✓ Aligned (${parsedData.rows.length} rows) & loaded ${exchangeDocItems.length} blue item(s)`;
      }
      if (downloadAlignedDocBtn && alignedDocxBlob) {
        downloadAlignedDocBtn.style.display = "inline-flex";
      }
    } catch (err) {
      exchangeDocItems = [];
      rawExchangeDocData = { rows: [] };
      alignedDocxBlob = null;
      if (downloadAlignedDocBtn) downloadAlignedDocBtn.style.display = "none";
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
    paymentCash: -1,
    returnAmount: -1,
    paymentPos: -1,
    paymentMfs: -1,
    refundCredit: -1,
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
        else if (col === "payment cash" || col === "received cash") colIndices.paymentCash = idx;
        else if (col === "return amount") colIndices.returnAmount = idx;
        else if (col === "payment pos") colIndices.paymentPos = idx;
        else if (col === "payment mfs") colIndices.paymentMfs = idx;
        else if (col === "paid by refund credit") colIndices.refundCredit = idx;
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

    const parseMoney = (idx) => {
      if (idx === -1 || row[idx] === undefined) return 0;
      return typeof row[idx] === "number" ? row[idx] : parseFloat(String(row[idx]).replace(/,/g, "")) || 0;
    };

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
      paymentCashNum: Math.max(0, parseMoney(colIndices.paymentCash) - parseMoney(colIndices.returnAmount)),
      paymentPosNum: parseMoney(colIndices.paymentPos),
      paymentMfsNum: parseMoney(colIndices.paymentMfs),
      refundCreditNum: parseMoney(colIndices.refundCredit),
    });
  }

  // Stop before Summary rows at the bottom (which have no Product Name / Barcode, already skipped,
  // and compute invoice-level payment totals & exchange flags)
  const invoiceStats = {};
  for (const item of rawExcelRows) {
    const grp = item.invoiceGroup;
    if (!invoiceStats[grp]) {
      invoiceStats[grp] = {
        totalBillDiscount: 0,
        totalSubTotal: 0,
        paymentCash: 0,
        paymentPos: 0,
        paymentMfs: 0,
        refundCredit: 0,
        hasReturnRow: false,
      };
    }
    invoiceStats[grp].paymentCash += item.paymentCashNum;
    invoiceStats[grp].paymentPos += item.paymentPosNum;
    invoiceStats[grp].paymentMfs += item.paymentMfsNum;
    invoiceStats[grp].refundCredit += item.refundCreditNum;
    if (item.isExchanged) {
      invoiceStats[grp].hasReturnRow = true;
      continue;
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

    const cardPaid = grpStats.paymentPos + grpStats.paymentMfs;
    const paymentMode = cardPaid > 0 && cardPaid >= grpStats.paymentCash ? "CARD" : "CASH";
    const isExchangeInvoice = grpStats.refundCredit > 0 || grpStats.hasReturnRow;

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
        paymentMode: paymentMode,
        isExchangeInvoice: isExchangeInvoice,
        refundCredit: i === 0 ? grpStats.refundCredit : 0,
      });
    }
  }

  // 2. Daily Sales PDF items are already parsed into docItems.
  // Merge ONLY blue deleted-bill items from EBS Exchange Doc (.docx) when their Sale Date matches
  // the EBS Daily Sales PDF (Yellow Changed Bills are already in the PDF).
  const ebsSaleDates = new Set(
    docItems.map((d) => normalizeDate(d.saleDate)).filter(Boolean)
  );
  const pdfBillNos = new Set(
    docItems.map((d) => (d.billNo || "").trim().toUpperCase()).filter(Boolean)
  );
  const mergedBlueItems = (exchangeDocItems || []).filter((ex) => {
    const exDate = normalizeDate(ex.saleDate);
    const exBill = (ex.billNo || "").trim().toUpperCase();
    return exDate && ebsSaleDates.has(exDate) && (!exBill || !pdfBillNos.has(exBill));
  });
  const effectiveDocItems = [...docItems, ...mergedBlueItems];

  const getEbsMode = (paymentType) => {
    const pType = (paymentType || "").trim().toUpperCase();
    return !pType || pType === "BDT" || pType === "CASH" ? "CASH" : "CARD";
  };

  // 3. Run bucketed comparisons for CARD and CASH separately
  const cardXl = excelItems.filter((e) => e.paymentMode === "CARD");
  const cashXl = excelItems.filter((e) => e.paymentMode === "CASH");
  const cardDoc = effectiveDocItems.filter((d) => getEbsMode(d.paymentType) === "CARD");
  const cashDoc = effectiveDocItems.filter((d) => getEbsMode(d.paymentType) === "CASH");

  const cardResult = runBucketComparison(cardXl, cardDoc);
  const cashResult = runBucketComparison(cashXl, cashDoc);
  const allRows = [...cardResult.rows, ...cashResult.rows];

  // Build Exchange screen data (POS Exchange invoices + EBS Exchange Doc rows with Blue↔Yellow pairId)
  const posExchange = excelItems.filter((e) => e.isExchangeInvoice);
  let activeExchPairId = 0;
  let lastTypeWasYellow = false;
  const ebsExchange = (rawExchangeDocData.rows || []).map((r) => {
    if (r.type === "BLUE" || (r.type === "YELLOW" && lastTypeWasYellow)) {
      activeExchPairId += 1;
    }
    lastTypeWasYellow = r.type === "YELLOW";
    return {
      ...r,
      pairId: activeExchPairId,
      dateMatched: ebsSaleDates.has(normalizeDate(r.saleDate)),
      inPdf: pdfBillNos.has((r.billNo || "").trim().toUpperCase()),
    };
  });

  const sumDocBucket = (items) => {
    let total = 0;
    for (const d of items) {
      const p = typeof d.unitPrice === "number" ? d.unitPrice : parseFloat(String(d.unitPrice).replace(/,/g, "")) || 0;
      const disc = typeof d.discount === "number" ? d.discount : parseFloat(String(d.discount).replace(/,/g, "")) || 0;
      total += p - disc;
    }
    return total;
  };

  const totalDocCash = sumDocBucket(cashDoc);
  const totalDocCard = sumDocBucket(cardDoc);

  const suggestions = buildPosSuggestions({
    cardRows: cardResult.rows,
    cashRows: cashResult.rows,
    posExchange,
    ebsExchange,
    posExchangePdf: posExchangePdfItems,
    excelItems,
    ebsSaleDates,
  });

  const posPositiveTotal = excelItems.reduce((acc, e) => acc + (!e.isExchanged ? (Number(e.unitPrice) || 0) : 0), 0);
  const posReturnTotal = excelItems.reduce((acc, e) => acc + (e.isExchanged ? (Number(e.unitPrice) || 0) : 0), 0);
  const posNetTotal = posPositiveTotal + posReturnTotal;
  const posCashNetTotal = excelItems.reduce((acc, e) => acc + (e.paymentMode === "CASH" ? (Number(e.unitPrice) || 0) : 0), 0);
  const posCardNetTotal = excelItems.reduce((acc, e) => acc + (e.paymentMode === "CARD" ? (Number(e.unitPrice) || 0) : 0), 0);
  const pdfRowsGross = sumDocBucket(docItems);
  const pdfFooter = docItems.footerTotals || {};
  const ebsPdfGross = typeof pdfFooter.grossAmount === "number" ? pdfFooter.grossAmount : pdfRowsGross;
  const ebsPdfCash = typeof pdfFooter.totalCash === "number" ? pdfFooter.totalCash : sumDocBucket(docItems.filter((d) => getEbsMode(d.paymentType) === "CASH"));
  const ebsPdfCard = typeof pdfFooter.totalCard === "number" ? pdfFooter.totalCard : sumDocBucket(docItems.filter((d) => getEbsMode(d.paymentType) === "CARD"));

  viewState = {
    CARD: cardResult.rows,
    CASH: cashResult.rows,
    ALL: allRows,
    posExchange: posExchange,
    ebsExchange: ebsExchange,
    posExchangePdf: posExchangePdfItems || [],
    suggestions: suggestions,
    posTotals: {
      positive: Math.round(posPositiveTotal * 100) / 100,
      returns: Math.round(posReturnTotal * 100) / 100,
      net: Math.round(posNetTotal * 100) / 100,
      cashNet: Math.round(posCashNetTotal * 100) / 100,
      cardNet: Math.round(posCardNetTotal * 100) / 100,
      ebsPdfGross: Math.round(ebsPdfGross * 100) / 100,
      ebsPdfCash: Math.round(ebsPdfCash * 100) / 100,
      ebsPdfCard: Math.round(ebsPdfCard * 100) / 100,
      ebsMerged: Math.round((totalDocCash + totalDocCard) * 100) / 100,
    },
    stats: {
      CARD: {
        matched: cardResult.matchedCount,
        excelOnly: cardResult.excelUnmatchedCount,
        docOnly: cardResult.docUnmatchedCount,
        exchanged: cardResult.exchangedCount,
        docCash: 0,
        docCard: totalDocCard,
        totalRows: cardResult.rows.length,
      },
      CASH: {
        matched: cashResult.matchedCount,
        excelOnly: cashResult.excelUnmatchedCount,
        docOnly: cashResult.docUnmatchedCount,
        exchanged: cashResult.exchangedCount,
        docCash: totalDocCash,
        docCard: 0,
        totalRows: cashResult.rows.length,
      },
      EXCHANGE: {
        matched: ebsExchange.filter((r) => r.type === "BLUE" && r.dateMatched).length,
        excelOnly: posExchange.filter((r) => !r.isExchanged).length,
        docOnly: ebsExchange.filter((r) => r.type === "YELLOW").length,
        exchanged: posExchange.filter((r) => r.isExchanged).length,
        docCash: posExchange.reduce((acc, r) => acc + (Number(r.unitPrice) || 0), 0),
        docCard: ebsExchange.reduce((acc, r) => {
          const val = Number(r.unitPrice) || 0;
          return acc + (r.type === "YELLOW" ? val : -val);
        }, 0),
        totalRows: posExchange.length + ebsExchange.length + (posExchangePdfItems || []).length,
      },
      ALL: {
        matched: cardResult.matchedCount + cashResult.matchedCount,
        excelOnly: cardResult.excelUnmatchedCount + cashResult.excelUnmatchedCount,
        docOnly: cardResult.docUnmatchedCount + cashResult.docUnmatchedCount,
        exchanged: cardResult.exchangedCount + cashResult.exchangedCount,
        docCash: totalDocCash,
        docCard: totalDocCard,
        totalRows: allRows.length,
      },
    },
  };

  // Update tab count badges
  if (tabBadgeCard) tabBadgeCard.textContent = cardResult.rows.length;
  if (tabBadgeCash) tabBadgeCash.textContent = cashResult.rows.length;
  if (tabBadgeExchange) tabBadgeExchange.textContent = posExchange.length + ebsExchange.length;
  if (tabBadgeAll) tabBadgeAll.textContent = allRows.length;

  // 4. Show Tabs, Stats, Download Button & Render Active Screen
  if (viewTabs) viewTabs.style.display = "flex";
  statsContainer.style.display = "grid";
  downloadBtn.style.display = "inline-flex";

  switchView(activeView || "CARD");
}

// Shared matching helper for a single payment bucket (CARD or CASH)
function runBucketComparison(xlList, docList) {
  const docUsed = new Array(docList.length).fill(false);
  let matchedCount = 0;
  let exchangedCount = 0;
  let excelUnmatchedCount = 0;
  const rows = [];

  for (const e of xlList) {
    if (e.isExchanged) {
      exchangedCount++;
      rows.push({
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

    // 1A. Exact Model match
    if (eModelKey) {
      for (let i = 0; i < docList.length; i++) {
        if (!docUsed[i] && (docList[i].model || "").trim().toUpperCase() === eModelKey) {
          matchedDocIdx = i;
          break;
        }
      }
    }

    // 1B. Normalized Model match
    if (matchedDocIdx === -1 && eModelNorm) {
      for (let i = 0; i < docList.length; i++) {
        if (!docUsed[i]) {
          const dNorm = normalizeCode(docList[i].model);
          if (dNorm && (dNorm === eModelNorm || dNorm.includes(eModelNorm) || eModelNorm.includes(dNorm))) {
            matchedDocIdx = i;
            const dRaw = (docList[i].model || "").trim().toUpperCase();
            if (eModelKey !== dRaw) isPrefixMismatch = true;
            break;
          }
        }
      }
    }

    // 2. Barcode (Excel) <=> Style No. (Doc)
    if (matchedDocIdx === -1 && eBarcodeKey) {
      for (let i = 0; i < docList.length; i++) {
        if (!docUsed[i] && (docList[i].barcode || "").trim().toUpperCase() === eBarcodeKey) {
          matchedDocIdx = i;
          const dRaw = (docList[i].model || "").trim().toUpperCase();
          if (eModelKey && dRaw && eModelKey !== dRaw) isPrefixMismatch = true;
          break;
        }
      }
    }

    if (matchedDocIdx !== -1) {
      docUsed[matchedDocIdx] = true;
      const d = docList[matchedDocIdx];
      matchedCount++;

      const uPriceNum = typeof e.unitPrice === "number" ? e.unitPrice : parseFloat(String(e.unitPrice).replace(/,/g, ""));
      const docPriceNum = typeof d.unitPrice === "number" ? d.unitPrice : parseFloat(String(d.unitPrice).replace(/,/g, ""));
      const priceDiff = !isNaN(uPriceNum) && !isNaN(docPriceNum) ? Math.round((uPriceNum - docPriceNum) * 100) / 100 : 0;

      const discNum = typeof e.discount === "number" ? e.discount : parseFloat(String(e.discount).replace(/,/g, ""));
      const docDiscNum = typeof d.discount === "number" ? d.discount : parseFloat(String(d.discount).replace(/,/g, ""));
      const discDiff = !isNaN(discNum) && !isNaN(docDiscNum) ? Math.round((discNum - docDiscNum) * 100) / 100 : 0;

      rows.push({
        status: isPrefixMismatch ? "PREFIX_MISMATCH" : "MATCHED",
        statusLabel: isPrefixMismatch ? "Prefix Mismatch" : "Matched",
        isOnlineVat: Math.abs(priceDiff) > 1,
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
        paymentMode: e.paymentMode,
        isExchangeInvoice: Boolean(e.isExchangeInvoice),
      });
    } else {
      excelUnmatchedCount++;
      rows.push({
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
        paymentMode: e.paymentMode,
        isExchangeInvoice: Boolean(e.isExchangeInvoice),
      });
    }
  }

  let docUnmatchedCount = 0;
  for (let i = 0; i < docList.length; i++) {
    if (!docUsed[i]) {
      docUnmatchedCount++;
      const d = docList[i];
      rows.push({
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

  return { rows, matchedCount, excelUnmatchedCount, docUnmatchedCount, exchangedCount };
}

function switchView(view) {
  activeView = view;
  if (viewTabs) {
    const btns = viewTabs.querySelectorAll(".view-tab");
    btns.forEach((b) => {
      b.classList.toggle("active", b.getAttribute("data-view") === view);
    });
  }

  const st = viewState.stats[view];
  if (st) {
    const statLabels = statsContainer.querySelectorAll(".stat-label");
    if (view === "EXCHANGE") {
      if (statLabels[0]) statLabels[0].textContent = "EBS Blue (Date Match)";
      if (statLabels[1]) statLabels[1].textContent = "POS New (Exchange)";
      if (statLabels[2]) statLabels[2].textContent = "EBS Yellow (Changed)";
      if (statLabels[3]) statLabels[3].textContent = "POS Return (Qty < 0)";
      if (statLabels[4]) statLabels[4].textContent = "POS Net Exchange";
      if (statLabels[5]) statLabels[5].textContent = "EBS Net Exchange";
    } else {
      if (statLabels[0]) statLabels[0].textContent = "Matched Items";
      if (statLabels[1]) statLabels[1].textContent = "Excel Only (Unmatched)";
      if (statLabels[2]) statLabels[2].textContent = "Doc Only (Unmatched)";
      if (statLabels[3]) statLabels[3].textContent = "Exchanged (Qty < 0)";
      if (statLabels[4]) statLabels[4].textContent = "Doc Cash (BDT)";
      if (statLabels[5]) statLabels[5].textContent = "Doc Card (Other)";
    }

    matchedCountEl.textContent = st.matched;
    excelUnmatchedCountEl.textContent = st.excelOnly;
    docUnmatchedCountEl.textContent = st.docOnly;
    const exchangedCountEl = document.getElementById("exchangedCount");
    if (exchangedCountEl) exchangedCountEl.textContent = st.exchanged;
    const docCashTotalEl = document.getElementById("docCashTotal");
    if (docCashTotalEl) {
      docCashTotalEl.textContent = st.docCash.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    const docCardTotalEl = document.getElementById("docCardTotal");
    if (docCardTotalEl) {
      docCardTotalEl.textContent = st.docCard.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    totalRowCountEl.textContent = st.totalRows;
  }

  if (view === "EXCHANGE") {
    filterBar.style.display = "none";
    previewSection.style.display = "none";
    if (exchangeSection) exchangeSection.style.display = "block";
    renderExchangeView();
  } else {
    if (exchangeSection) exchangeSection.style.display = "none";
    filterBar.style.display = "flex";
    comparisonRows = viewState[view] || [];
    const headerTitle = previewSection.querySelector(".preview-header h2");
    if (headerTitle) {
      headerTitle.textContent =
        view === "CARD"
          ? "Card / MFS Comparison Table"
          : view === "CASH"
            ? "Cash Comparison Table"
            : "All Combined Comparison Table";
    }
    renderFilteredRows();
  }

  renderSuggestions(view);
}

// Build actionable Easy POS fix suggestions (since EBS cannot be modified)
function buildPosSuggestions({ cardRows, cashRows, posExchange, ebsExchange, posExchangePdf, excelItems, ebsSaleDates }) {
  const suggestions = [];
  const pdfExchRows = posExchangePdf || [];

  // Map barcode -> list of all POS Excel invoices carrying that positive item
  const invoicesByBarcode = new Map();
  const excelInvoiceSet = new Set();
  for (const e of excelItems) {
    if (e.invoiceNo) excelInvoiceSet.add(e.invoiceNo.trim().toUpperCase());
    if (e.isExchanged) continue;
    const bc = (e.barcode || "").trim().toUpperCase();
    if (!bc) continue;
    if (!invoicesByBarcode.has(bc)) invoicesByBarcode.set(bc, []);
    if (e.invoiceNo && !invoicesByBarcode.get(bc).includes(e.invoiceNo)) {
      invoicesByBarcode.get(bc).push(e.invoiceNo);
    }
  }

  // Group POS Exchange PDF rows by pairSl (RETURN/REFUND <-> NEW) and index by NEW invoiceNo
  const posPdfByPairSl = new Map();
  for (const row of pdfExchRows) {
    const key = row.pairSl || row.sl || "";
    if (!posPdfByPairSl.has(key)) posPdfByPairSl.set(key, { returns: [], news: [] });
    const grp = posPdfByPairSl.get(key);
    if (row.isReturn) grp.returns.push(row);
    else grp.news.push(row);
  }
  const posPdfNewByInv = new Map();
  for (const grp of posPdfByPairSl.values()) {
    for (const nr of grp.news) {
      const k = (nr.billNo || "").trim().toUpperCase();
      if (!k) continue;
      if (!posPdfNewByInv.has(k)) posPdfNewByInv.set(k, []);
      posPdfNewByInv.get(k).push({ newRow: nr, returnRows: grp.returns });
    }
  }

  // Group EBS Exchange Doc rows by pairId (BLUE <-> YELLOW)
  const ebsYellowByPairId = new Map();
  for (const er of ebsExchange || []) {
    if (er.type === "YELLOW" && er.pairId) {
      ebsYellowByPairId.set(er.pairId, er);
    }
  }

  const cardXlOnly = cardRows.filter((r) => r.status === "EXCEL_ONLY");
  const cashXlOnly = cashRows.filter((r) => r.status === "EXCEL_ONLY");
  const cardDocOnly = cardRows.filter((r) => r.status === "DOC_ONLY");
  const cashDocOnly = cashRows.filter((r) => r.status === "DOC_ONLY");

  const cardXlUsed = new Array(cardXlOnly.length).fill(false);
  const cashXlUsed = new Array(cashXlOnly.length).fill(false);
  const cardDocUsed = new Array(cardDocOnly.length).fill(false);
  const cashDocUsed = new Array(cashDocOnly.length).fill(false);

  const itemsMatchKey = (xl, doc) => {
    const eBar = (xl.barcode || "").trim().toUpperCase();
    const dBar = (doc.barcode || "").trim().toUpperCase();
    if (eBar && dBar && eBar === dBar) return true;
    const eMod = normalizeCode(xl.model);
    const dMod = normalizeCode(doc.model);
    return Boolean(eMod && dMod && (eMod === dMod || eMod.includes(dMod) || dMod.includes(eMod)));
  };

  const formatBnDetail = (issue, change, reason) =>
    `• সমস্যা: ${issue}\n• কী পরিবর্তন করবেন: ${change}\n• কেন করবেন: ${reason}`;

  // 1. Detect cross-bucket Payment Mode mismatches (POS Cash vs EBS Card, or POS Card vs EBS Cash)
  const pairPaymentMismatch = (xlArr, xlUsedArr, xlMode, docArr, docUsedArr, docMode) => {
    for (let xi = 0; xi < xlArr.length; xi++) {
      if (xlUsedArr[xi]) continue;
      for (let di = 0; di < docArr.length; di++) {
        if (!docUsedArr[di] && itemsMatchKey(xlArr[xi], docArr[di])) {
          xlUsedArr[xi] = true;
          docUsedArr[di] = true;
          const xl = xlArr[xi];
          const doc = docArr[di];
          const amt = (typeof xl.unitPrice === "number" ? xl.unitPrice : parseFloat(String(xl.unitPrice).replace(/,/g, "")) || 0)
            - (typeof xl.discount === "number" ? xl.discount : parseFloat(String(xl.discount).replace(/,/g, "")) || 0);
          const cashDelta = docMode === "Cash" ? amt : -amt;
          const cardDelta = docMode === "Card" ? amt : -amt;
          suggestions.push({
            severity: "warn",
            badge: "পেমেন্ট মোড পরিবর্তন",
            actionKind: "PAYMODE",
            scopeLabel: `${xlMode} → ${docMode}`,
            screens: ["CARD", "CASH", "ALL"],
            title: `ইনভয়েস ${xl.excelInvoiceNo} এডিট করুন: পেমেন্ট ${xlMode} → ${docMode} করুন`,
            detail: formatBnDetail(
              `Easy POS-এ "${xl.productName}" (${xl.barcode || xl.model}, ${amt.toFixed(2)} টাকা) ${xlMode}-এ এন্ট্রি হয়েছে, কিন্তু EBS বিল ${doc.pdfBillNo}-এ এটি ${doc.docPaymentType || docMode}-এ আছে।`,
              `Easy POS-এ ${xl.excelInvoiceNo} ইনভয়েস এডিট করে পেমেন্ট মোড ${xlMode} থেকে ${docMode} করুন।`,
              `Cash (${cashDelta >= 0 ? "+" : ""}${cashDelta.toFixed(2)}) ও Card (${cardDelta >= 0 ? "+" : ""}${cardDelta.toFixed(2)}) ব্যালেন্স EBS-এর সাথে মিলানোর জন্য (মোট সেলে পরিবর্তন হবে না)।`
            ),
            invoice: xl.excelInvoiceNo,
            ebsRef: doc.pdfBillNo,
            amount: xl.unitPrice,
            cashDelta,
            cardDelta,
            netDelta: 0,
            changeLabel: `Cash ${cashDelta >= 0 ? "+" : ""}${cashDelta.toFixed(2)} / Card ${cardDelta >= 0 ? "+" : ""}${cardDelta.toFixed(2)}`,
          });
          break;
        }
      }
    }
  };
  pairPaymentMismatch(cashXlOnly, cashXlUsed, "Cash", cardDocOnly, cardDocUsed, "Card");
  pairPaymentMismatch(cardXlOnly, cardXlUsed, "Card", cashDocOnly, cashDocUsed, "Cash");

  // 2. Check unpaired EXCEL_ONLY items against EBS Exchange Doc Yellow bills omitted from PDF, or flag to void/return
  const missingYellow = (ebsExchange || []).filter((r) => r.type === "YELLOW" && r.dateMatched && !r.inPdf);
  const yellowUsed = new Array(missingYellow.length).fill(false);

  const processExcelOnly = (xlArr, xlUsedArr, scope) => {
    for (let xi = 0; xi < xlArr.length; xi++) {
      if (xlUsedArr[xi]) continue;
      const xl = xlArr[xi];
      const xlBar = (xl.barcode || "").trim().toUpperCase();

      // Check if explained by an EBS Yellow Changed Bill omitted from PDF
      let matchedYellowIdx = -1;
      for (let yi = 0; yi < missingYellow.length; yi++) {
        if (!yellowUsed[yi] && (missingYellow[yi].styleNo || "").trim().toUpperCase() === xlBar && xlBar) {
          matchedYellowIdx = yi;
          break;
        }
      }

      if (matchedYellowIdx !== -1) {
        yellowUsed[matchedYellowIdx] = true;
        // Explained by EBS Exchange Doc Changed Bill omitted from PDF — no Easy POS action needed
        continue;
      }

      const allInvs = invoicesByBarcode.get(xlBar) || [xl.excelInvoiceNo];
      const formattedInvs = allInvs.map((inv) => {
        const pairs = posPdfNewByInv.get(inv.trim().toUpperCase());
        if (!pairs || !pairs.length) return inv;
        const retBills = pairs[0].returnRows.map((rr) => rr.billNo).filter(Boolean).join(", ");
        return retBills ? `${inv} [Exch ← ${retBills}]` : `${inv} [Exchange]`;
      });
      const invHint = formattedInvs.length > 1 ? ` এই বারকোডের সব POS ইনভয়েস: ${formattedInvs.join(", ")}।` : "";
      const exchHint = xl.isExchangeInvoice
        ? ` এটি এক্সচেঞ্জ ইনভয়েস ${xl.excelInvoiceNo}-এ আছে; EBS-এ পুরোনো বিল রাখা হয়েছে কিনা যাচাই করুন।`
        : "";
      const screens = xl.isExchangeInvoice ? [scope, "EXCHANGE", "ALL"] : [scope, "ALL"];

      const amt = (typeof xl.unitPrice === "number" ? xl.unitPrice : parseFloat(String(xl.unitPrice).replace(/,/g, "")) || 0)
        - (typeof xl.discount === "number" ? xl.discount : parseFloat(String(xl.discount).replace(/,/g, "")) || 0);
      const netDelta = -amt;
      suggestions.push({
        severity: "action",
        badge: "অতিরিক্ত বিল বাদ / রিটার্ন করুন",
        actionKind: "DELETE",
        scopeLabel: xl.isExchangeInvoice ? `${scope} · Exchange` : scope,
        screens,
        title: `Easy POS থেকে ১ পিস বাদ/রিটার্ন করুন: ${xl.excelInvoiceNo} (${xl.productName})`,
        detail: formatBnDetail(
          `Easy POS-এ ${scope}-এ অতিরিক্ত ১ পিস "${xl.productName}" (${xl.model || "-"} / ${xl.barcode || "-"}, দাম ${xl.unitPrice}) আছে, কিন্তু EBS Daily Sales PDF-এ এটি নেই।${invHint}${exchHint}`,
          `Easy POS থেকে ${xl.excelInvoiceNo} ইনভয়েস (অথবা ওই বারকোডের যেকোনো অতিরিক্ত ১টি বিল) ভয়েড/ডিলিট বা রিটার্ন করুন।`,
          `EBS পরিবর্তন করা যায় না এবং EBS-এ এই সেল/এক্সচেঞ্জটি বাদ আছে; তাই Easy POS থেকে এটি না সরালে POS হিসাব ${amt.toFixed(2)} টাকা বেশি দেখাবে।`
        ),
        invoice: xl.excelInvoiceNo,
        ebsRef: "Not in EBS",
        amount: xl.unitPrice,
        cashDelta: scope === "CASH" ? netDelta : 0,
        cardDelta: scope === "CARD" ? netDelta : 0,
        netDelta,
        changeLabel: `${netDelta.toFixed(2)} (${scope})`,
      });
    }
  };
  processExcelOnly(cardXlOnly, cardXlUsed, "CARD");
  processExcelOnly(cashXlOnly, cashXlUsed, "CASH");

  // 3. Check unpaired DOC_ONLY items (Missing in Easy POS -> Add or Sync Exchange)
  const processDocOnly = (docArr, docUsedArr, scope) => {
    for (let di = 0; di < docArr.length; di++) {
      if (docUsedArr[di]) continue;
      const doc = docArr[di];
      const docNet = (typeof doc.docUnitPrice === "number" ? doc.docUnitPrice : parseFloat(String(doc.docUnitPrice).replace(/,/g, "")) || 0)
        - (typeof doc.docDiscount === "number" ? doc.docDiscount : parseFloat(String(doc.docDiscount).replace(/,/g, "")) || 0);
      if (doc.docSl === "EXCH") {
        suggestions.push({
          severity: "warn",
          badge: "এক্সচেঞ্জ পুরোনো বিল সিঙ্ক",
          actionKind: "ADD",
          scopeLabel: `${scope} · Exchange`,
          screens: [scope, "EXCHANGE", "ALL"],
          title: `Easy POS-এ পুরোনো সেল যোগ/সিঙ্ক করুন: EBS ${doc.pdfBillNo} (${doc.productName})`,
          detail: formatBnDetail(
            `EBS Exchange Doc দেখাচ্ছে একই তারিখে পুরোনো বিল ${doc.pdfBillNo} ("${doc.productName}", ${doc.barcode}, দাম ${doc.docUnitPrice}, ${doc.docPaymentType || scope}) সেল হয়ে এক্সচেঞ্জ হয়েছিল, কিন্তু এই প্রথম সেলটি Easy POS-এ নেই।`,
            `Easy POS-এ EBS ${doc.pdfBillNo}-এর এই ${doc.docUnitPrice} টাকার সেলটি নতুন এন্ট্রি করুন (অথবা এক্সচেঞ্জের রিটার্ন অংশে এই প্রোডাক্ট/দাম ঠিক করুন)।`,
            `মূল সেলটি না থাকলে এবং POS-এ অন্য প্রোডাক্ট রিটার্ন হলে মোট Cash/Sale ${docNet.toFixed(2)} টাকা কম দেখাবে; তাই EBS এক্সচেঞ্জের সাথে ব্যালেন্স মিলাতে এটি যোগ করতে হবে।`
          ),
          invoice: "Add / Sync in POS",
          ebsRef: doc.pdfBillNo,
          amount: doc.docUnitPrice,
          cashDelta: scope === "CASH" ? docNet : 0,
          cardDelta: scope === "CARD" ? docNet : 0,
          netDelta: docNet,
          changeLabel: `+${docNet.toFixed(2)} (${scope})`,
        });
      } else {
        suggestions.push({
          severity: "action",
          badge: "মিসিং বিল যোগ করুন",
          actionKind: "ADD",
          scopeLabel: scope,
          screens: [scope, "ALL"],
          title: `Easy POS-এ মিসিং সেল যোগ করুন: EBS বিল ${doc.pdfBillNo} (${doc.productName})`,
          detail: formatBnDetail(
            `EBS Daily Sales PDF-এ বিল ${doc.pdfBillNo}-এ "${doc.productName}" (${doc.model || "-"} / ${doc.barcode || "-"}, দাম ${doc.docUnitPrice}, পেমেন্ট ${doc.docPaymentType || scope}) সেল হয়েছে, কিন্তু Easy POS-এ এন্ট্রি নেই।`,
            `Easy POS-এ ${scope}-এর অধীনে ১ পিস "${doc.productName}" (${doc.barcode || doc.model}, ${doc.docUnitPrice} টাকা) নতুন বিল হিসেবে এন্ট্রি করুন।`,
            `EBS-এ এই সেল রেকর্ড থাকায় এবং POS-এ না থাকায় POS-এর মোট সেল ${docNet.toFixed(2)} টাকা কম আছে।`
          ),
          invoice: "Add in POS",
          ebsRef: doc.pdfBillNo,
          amount: doc.docUnitPrice,
          cashDelta: scope === "CASH" ? docNet : 0,
          cardDelta: scope === "CARD" ? docNet : 0,
          netDelta: docNet,
          changeLabel: `+${docNet.toFixed(2)} (${scope})`,
        });
      }
    }
  };
  processDocOnly(cardDocOnly, cardDocUsed, "CARD");
  processDocOnly(cashDocOnly, cashDocUsed, "CASH");

  // 4. Price or Discount discrepancies on matched rows (> 1 difference)
  const checkMatchedDiffs = (rows, scope) => {
    for (const r of rows) {
      if (r.status !== "MATCHED" && r.status !== "PREFIX_MISMATCH") continue;
      const pDiff = typeof r.priceDiff === "number" ? r.priceDiff : 0;
      const dDiff = typeof r.discDiff === "number" ? r.discDiff : 0;
      if (Math.abs(pDiff) > 1 || Math.abs(dDiff) > 1) {
        const parts = [];
        if (Math.abs(pDiff) > 1) parts.push(`ইউনিট প্রাইস: POS ${r.unitPrice} vs EBS ${r.docUnitPrice} (${pDiff > 0 ? "+" : ""}${pDiff.toFixed(2)})`);
        if (Math.abs(dDiff) > 1) parts.push(`ডিসকাউন্ট: POS ${r.discount} vs EBS ${r.docDiscount} (${dDiff > 0 ? "+" : ""}${dDiff.toFixed(2)})`);
        const delta = Math.round((dDiff - pDiff) * 100) / 100;
        suggestions.push({
          severity: "warn",
          badge: r.isOnlineVat ? "দাম / অনলাইন ভ্যাট যাচাই" : "দাম / ডিসকাউন্ট সংশোধন",
          actionKind: "EDIT",
          scopeLabel: scope,
          screens: [scope, "ALL"],
          title: `ইনভয়েস ${r.excelInvoiceNo} চেক/এডিট করুন (${r.productName})`,
          detail: formatBnDetail(
            `EBS বিল ${r.pdfBillNo}-এর সাথে দামের গরমিল আছে: ${parts.join(" | ")}।`,
            r.isOnlineVat
              ? `অনলাইন ১৫% ভ্যাটের কারণে এই পার্থক্য হয়েছে কিনা যাচাই করে প্রয়োজনে ${r.excelInvoiceNo} এডিট করুন।`
              : `Easy POS-এ ${r.excelInvoiceNo} ইনভয়েস এডিট করে দাম ও ডিসকাউন্ট EBS বিল ${r.pdfBillNo}-এর সমান করুন।`,
            `দাম/ডিসকাউন্টের এই পার্থক্যের কারণে POS নেট সেলে ${delta >= 0 ? "+" : ""}${delta.toFixed(2)} টাকা গরমিল হচ্ছে।`
          ),
          invoice: r.excelInvoiceNo,
          ebsRef: r.pdfBillNo,
          amount: r.unitPrice,
          cashDelta: scope === "CASH" ? delta : 0,
          cardDelta: scope === "CARD" ? delta : 0,
          netDelta: delta,
          changeLabel: `${delta >= 0 ? "+" : ""}${delta.toFixed(2)} (${scope})`,
        });
      }
    }
  };
  checkMatchedDiffs(cardRows, "CARD");
  checkMatchedDiffs(cashRows, "CASH");

  // 5. Cross-check POS Return (Qty -1) rows against EBS Exchange Doc Blue rows (including old-date exchanges & POS Exchange PDF)
  const posReturns = (posExchange || []).filter((r) => r.isExchanged);
  const ebsBlueAll = (ebsExchange || []).filter((r) => r.type === "BLUE");
  const posRetUsed = new Array(posReturns.length).fill(false);
  const ebsBlueUsed = new Array(ebsBlueAll.length).fill(false);

  const findPdfRetForPosReturn = (pr) => {
    const invKey = (pr.invoiceNo || "").trim().toUpperCase();
    const pairs = posPdfNewByInv.get(invKey) || [];
    const prBar = (pr.barcode || "").trim().toUpperCase();
    for (const pair of pairs) {
      const exactRet = pair.returnRows.find((rr) => (rr.barcode || "").trim().toUpperCase() === prBar && prBar);
      if (exactRet) return { newRow: pair.newRow, retRow: exactRet };
    }
    for (const pair of pairs) {
      if (pair.returnRows.length > 0) return { newRow: pair.newRow, retRow: pair.returnRows[0] };
    }
    return null;
  };

  const evaluateOldDateMismatch = (eb, pr, pdfPair) => {
    if (eb.dateMatched) return { isOldDate: false };
    const pairedYellow = eb.pairId ? ebsYellowByPairId.get(eb.pairId) : null;
    const yellowText = pairedYellow
      ? ` → নতুন বিল ${pairedYellow.billNo} (${pairedYellow.styleNo}, ${Number(pairedYellow.unitPrice || 0).toFixed(2)} টাকা)`
      : "";
    if (pdfPair && pdfPair.retRow) {
      const retBill = pdfPair.retRow.billNo || "";
      const origDate = pdfPair.retRow.billSaleDate || extractBillDate(retBill);
      const normOrig = origDate ? normalizeDate(origDate) : "";
      const normEbs = normalizeDate(eb.saleDate);
      const inTodayExcel = retBill && excelInvoiceSet.has(retBill.trim().toUpperCase());
      const dateDiffers = (normOrig && normEbs && normOrig !== normEbs) || (ebsSaleDates && normOrig && ebsSaleDates.has(normOrig) && !eb.dateMatched) || inTodayExcel;
      return {
        isOldDate: true,
        hasPdfProof: true,
        dateDiffers,
        retBill,
        origDate,
        yellowText,
        pairedYellow,
      };
    }
    return {
      isOldDate: true,
      hasPdfProof: false,
      dateDiffers: true,
      retBill: "",
      origDate: "",
      yellowText,
      pairedYellow,
    };
  };

  const emitOldDateSuggestion = (pr, eb, delta, scope, oldInfo) => {
    const ebAbs = Math.abs(Number(eb.unitPrice) || 0);
    const prAmt = Number(pr.unitPrice) || 0;
    const absPrAmt = Math.abs(prAmt);
    const hasAmtDiff = Math.abs(delta) > 1;
    const amtFixText = hasAmtDiff
      ? ` সাথে রিটার্ন দাম ${prAmt.toFixed(2)} থেকে ${(-ebAbs).toFixed(2)} করুন (${delta >= 0 ? "+" : ""}${delta.toFixed(2)})।`
      : "";
    const oldBillChoiceInstr = `Easy POS-এ ${eb.saleDate} তারিখের আসল পুরোনো বিলটি সিলেক্ট (Choose) করে তার বিপরীতে রিটার্ন/এক্সচেঞ্জ করুন; আর যদি ${eb.saleDate} তারিখের বিল POS-এ খুঁজে না পান, তবে ${eb.saleDate} তারিখে একটি বিল তৈরি (Create) করে সেটি সিলেক্ট করে এক্সচেঞ্জ করুন।${amtFixText}`;

    if (oldInfo.hasPdfProof && oldInfo.dateDiffers) {
      suggestions.push({
        severity: "warn",
        badge: "পুরোনো বিলের তারিখ মিসম্যাচ",
        actionKind: hasAmtDiff ? "EDIT" : "INFO",
        scopeLabel: `${scope} · Exchange`,
        screens: [scope, "EXCHANGE", "ALL"],
        title: `${pr.invoiceNo}-এ পুরোনো বিল (${eb.saleDate}) সিলেক্ট করুন — এখন ${oldInfo.retBill} রিটার্ন করা হয়েছে`,
        detail: formatBnDetail(
          `EBS Exchange Doc অনুযায়ী ${eb.saleDate} তারিখের পুরোনো বিল ${eb.billNo} (${eb.styleNo}, ${ebAbs.toFixed(2)} টাকা) এক্সচেঞ্জ হয়েছে${oldInfo.yellowText}। কিন্তু POS Exchange PDF দেখাচ্ছে ${pr.invoiceNo} ইনভয়েসে আজকের তারিখের বিল ${oldInfo.retBill} (${oldInfo.origDate || "আজ"}, "${pr.productName}", ${pr.barcode}, ${prAmt.toFixed(2)}) রিটার্ন করা হয়েছে।`,
          `আগের রিটার্ন বাতিল/এডিট করে ${oldBillChoiceInstr}`,
          hasAmtDiff
            ? `আজকের অন্য কাস্টমারের বিল রিটার্ন হওয়ায় ইনভয়েস ও ডেট ট্র্যাকিং ভুল হয়েছে এবং রিটার্ন দামে ${delta >= 0 ? "+" : ""}${delta.toFixed(2)} টাকা পার্থক্য রয়েছে।`
            : `পুরোনো প্রোডাক্ট আজকের তারিখের অন্য কাস্টমারের বিলের নামে রিটার্ন করলে বিলের ইতিহাস ও এক্সচেঞ্জ ডেট ভুল দেখায় (রিটার্ন ও নতুন বিলের পার্থক্য ${absPrAmt.toFixed(2)} vs ${ebAbs.toFixed(2)} সমান থাকায় চূড়ান্ত ক্যাশ পরিবর্তন 0.00 থাকবে)।`
        ),
        invoice: pr.invoiceNo,
        ebsRef: `${eb.billNo} (${eb.saleDate})`,
        amount: prAmt,
        cashDelta: scope === "CASH" && hasAmtDiff ? delta : 0,
        cardDelta: scope === "CARD" && hasAmtDiff ? delta : 0,
        netDelta: hasAmtDiff ? delta : 0,
        changeLabel: hasAmtDiff ? `${delta >= 0 ? "+" : ""}${delta.toFixed(2)} (${scope})` : "0.00 (শুধু তারিখ রেফারেন্স)",
      });
    } else if (!oldInfo.hasPdfProof) {
      suggestions.push({
        severity: "warn",
        badge: "পুরোনো তারিখের এক্সচেঞ্জ যাচাই",
        actionKind: hasAmtDiff ? "EDIT" : "INFO",
        scopeLabel: `${scope} · Exchange`,
        screens: [scope, "EXCHANGE", "ALL"],
        title: `${pr.invoiceNo} যাচাই করুন: EBS বিল ${eb.billNo} (${eb.saleDate} তারিখের সেল)`,
        detail: formatBnDetail(
          `EBS Exchange Doc অনুযায়ী ${eb.billNo} (${eb.styleNo}, ${ebAbs.toFixed(2)} টাকা) মূলত ${eb.saleDate} তারিখে সেল হয়েছিল${oldInfo.yellowText}, কিন্তু Easy POS-এ ${pr.invoiceNo}-এ আজ ${pr.barcode} (${prAmt.toFixed(2)}) রিটার্ন হয়েছে।`,
          `Card 4-এ POS Exchange PDF আপলোড করে চেক করুন POS কোন তারিখের বিল রিটার্ন করেছে। যদি ভুল করে আজকের বিল রিটার্ন হয়ে থাকে, তবে ${oldBillChoiceInstr}`,
          hasAmtDiff
            ? `পুরোনো বিলের বদলে ভুল বিল/দাম (${delta >= 0 ? "+" : ""}${delta.toFixed(2)}) রিটার্ন হলে ক্যাশ ও তারিখ দুটোই গরমিল হবে।`
            : `পুরোনো সেলটি সঠিকভাবে ${eb.saleDate} তারিখের বিলের বিপরীতে এক্সচেঞ্জ হয়েছে কিনা নিশ্চিত করার জন্য (অ্যামাউন্ট ঠিক থাকায় ক্যাশ পরিবর্তন 0.00)।`
        ),
        invoice: pr.invoiceNo,
        ebsRef: `${eb.billNo} (${eb.saleDate})`,
        amount: prAmt,
        cashDelta: scope === "CASH" && hasAmtDiff ? delta : 0,
        cardDelta: scope === "CARD" && hasAmtDiff ? delta : 0,
        netDelta: hasAmtDiff ? delta : 0,
        changeLabel: hasAmtDiff ? `${delta >= 0 ? "+" : ""}${delta.toFixed(2)} (${scope})` : "0.00 (তারিখ যাচাই)",
      });
    }
  };

  // Match POS returns to EBS Blue rows by barcode first
  for (let pi = 0; pi < posReturns.length; pi++) {
    const pBar = (posReturns[pi].barcode || "").trim().toUpperCase();
    for (let bi = 0; bi < ebsBlueAll.length; bi++) {
      if (!ebsBlueUsed[bi] && (ebsBlueAll[bi].styleNo || "").trim().toUpperCase() === pBar && pBar) {
        posRetUsed[pi] = true;
        ebsBlueUsed[bi] = true;
        const pr = posReturns[pi];
        const eb = ebsBlueAll[bi];
        const prAmt = Number(pr.unitPrice) || 0;
        const ebAmt = -(Math.abs(Number(eb.unitPrice) || 0));
        const delta = Math.round((ebAmt - prAmt) * 100) / 100;
        const scope = pr.paymentMode || "CASH";
        if (!eb.dateMatched) {
          const pdfPair = findPdfRetForPosReturn(pr);
          const oldInfo = evaluateOldDateMismatch(eb, pr, pdfPair);
          emitOldDateSuggestion(pr, eb, delta, scope, oldInfo);
        } else if (Math.abs(delta) > 5) {
          suggestions.push({
            severity: "warn",
            badge: "রিটার্ন দাম সংশোধন",
            actionKind: "EDIT",
            scopeLabel: `${scope} · Exchange`,
            screens: [scope, "EXCHANGE", "ALL"],
            title: `ইনভয়েস ${pr.invoiceNo}-এ রিটার্নের দাম ঠিক করুন: ${prAmt.toFixed(2)} → ${ebAmt.toFixed(2)}`,
            detail: formatBnDetail(
              `POS-এ "${pr.productName}" (${pr.barcode}) রিটার্ন হয়েছে ${prAmt.toFixed(2)} টাকায়, কিন্তু EBS ${eb.billNo}-এ এটি ${ebAmt.toFixed(2)} টাকা।`,
              `Easy POS-এ ${pr.invoiceNo} ইনভয়েসের রিটার্ন মূল্য পরিবর্তন করে ${ebAmt.toFixed(2)} টাকা করুন।`,
              `দামের এই পার্থক্যের জন্য POS ও EBS-এর মধ্যে ${delta >= 0 ? "+" : ""}${delta.toFixed(2)} টাকার ক্যাশ গরমিল হচ্ছে।`
            ),
            invoice: pr.invoiceNo,
            ebsRef: eb.billNo,
            amount: prAmt,
            cashDelta: scope === "CASH" ? delta : 0,
            cardDelta: scope === "CARD" ? delta : 0,
            netDelta: delta,
            changeLabel: `${delta >= 0 ? "+" : ""}${delta.toFixed(2)} (${scope})`,
          });
        }
        break;
      }
    }
  }

  // Pair remaining unmatched POS returns with remaining EBS Blue rows (same-date first, then old-date)
  const unmatchedPosRetIdx = posReturns.map((_, i) => i).filter((i) => !posRetUsed[i]);
  const unmatchedBlueSameIdx = ebsBlueAll.map((_, i) => i).filter((i) => !ebsBlueUsed[i] && ebsBlueAll[i].dateMatched);
  const unmatchedBlueOldIdx = ebsBlueAll.map((_, i) => i).filter((i) => !ebsBlueUsed[i] && !ebsBlueAll[i].dateMatched);
  const prioritizedBlueIdx = [...unmatchedBlueSameIdx, ...unmatchedBlueOldIdx];

  for (let ui = 0; ui < Math.min(unmatchedPosRetIdx.length, prioritizedBlueIdx.length); ui++) {
    const pi = unmatchedPosRetIdx[ui];
    const bi = prioritizedBlueIdx[ui];
    posRetUsed[pi] = true;
    ebsBlueUsed[bi] = true;
    const pr = posReturns[pi];
    const eb = ebsBlueAll[bi];
    const prAmt = Number(pr.unitPrice) || 0; // negative, e.g. -1354.55
    const ebAmt = -(Math.abs(Number(eb.unitPrice) || 0)); // e.g. -1500
    const delta = Math.round((ebAmt - prAmt) * 100) / 100; // e.g. -1500 - (-1354.55) = -145.45
    const scope = pr.paymentMode || "CASH";
    const pdfPair = findPdfRetForPosReturn(pr);
    const pdfRetHint = pdfPair && pdfPair.retRow ? ` (POS বিল ${pdfPair.retRow.billNo} রিটার্ন করেছে)` : "";
    if (!eb.dateMatched) {
      const oldInfo = evaluateOldDateMismatch(eb, pr, pdfPair);
      emitOldDateSuggestion(pr, eb, delta, scope, oldInfo);
    } else if (Math.abs(delta) > 1) {
      suggestions.push({
        severity: "warn",
        badge: "রিটার্ন বারকোড / দাম সংশোধন",
        actionKind: "EDIT",
        scopeLabel: `${scope} · Exchange`,
        screens: [scope, "EXCHANGE", "ALL"],
        title: `ইনভয়েস ${pr.invoiceNo}-এ রিটার্ন সংশোধন করুন: ${pr.barcode} (${prAmt.toFixed(2)}) → ${eb.styleNo} (${ebAmt.toFixed(2)})`,
        detail: formatBnDetail(
          `Easy POS-এ "${pr.productName}" (${pr.barcode}, ${prAmt.toFixed(2)} টাকা)${pdfRetHint} রিটার্ন করা হয়েছে, কিন্তু EBS Exchange Doc (${eb.billNo}) অনুযায়ী আসল রিটার্ন হওয়া আইটেম হলো "${eb.goodsName}" (${eb.styleNo}, ${ebAmt.toFixed(2)} টাকা)।`,
          `Easy POS-এ ${pr.invoiceNo} ইনভয়েসের রিটার্ন আইটেমটি ${pr.barcode}-এর বদলে ${eb.styleNo} (${ebAmt.toFixed(2)} টাকা) দিয়ে আপডেট করুন।`,
          `ভুল বারকোড ও কম দামে রিটার্ন দেওয়ায় POS এবং EBS-এর মধ্যে ${delta >= 0 ? "+" : ""}${delta.toFixed(2)} টাকার গরমিল তৈরি হয়েছে।`
        ),
        invoice: pr.invoiceNo,
        ebsRef: eb.billNo,
        amount: prAmt,
        cashDelta: scope === "CASH" ? delta : 0,
        cardDelta: scope === "CARD" ? delta : 0,
        netDelta: delta,
        changeLabel: `${delta >= 0 ? "+" : ""}${delta.toFixed(2)} (${scope})`,
      });
    }
  }

  // Flag any leftover old-date EBS Blue rows that have NO return at all in Easy POS
  for (let bi = 0; bi < ebsBlueAll.length; bi++) {
    if (ebsBlueUsed[bi] || ebsBlueAll[bi].dateMatched) continue;
    const eb = ebsBlueAll[bi];
    const ebAbs = Math.abs(Number(eb.unitPrice) || 0);
    const pairedYellow = eb.pairId ? ebsYellowByPairId.get(eb.pairId) : null;
    const scope = (!eb.paymentType || /BDT|CASH/i.test(eb.paymentType)) ? "CASH" : "CARD";
    const needsNetDeduct = pairedYellow && !pairedYellow.inPdf;
    const netDelta = needsNetDeduct ? -ebAbs : 0;
    suggestions.push({
      severity: "warn",
      badge: "পুরোনো বিলের রিটার্ন নেই",
      actionKind: needsNetDeduct ? "EDIT" : "INFO",
      scopeLabel: `${scope} · Exchange`,
      screens: [scope, "EXCHANGE", "ALL"],
      title: `Easy POS-এ ${eb.saleDate} তারিখের বিল ${eb.billNo}-এর এক্সচেঞ্জ রিটার্ন নেই`,
      detail: formatBnDetail(
        `EBS Exchange Doc অনুযায়ী ${eb.saleDate} তারিখের পুরোনো বিল ${eb.billNo} (${eb.styleNo}, ${ebAbs.toFixed(2)} টাকা)${pairedYellow ? ` → ${pairedYellow.billNo} (${pairedYellow.styleNo}, ${pairedYellow.inPdf ? "PDF-এ আছে" : "PDF-এ বাদ"})` : ""} এক্সচেঞ্জ হয়েছে, কিন্তু Easy POS-এ কোনো রিটার্ন (Qty -1) নেই।`,
        `Easy POS-এ ${eb.saleDate} তারিখের আসল বিলটি সিলেক্ট (Choose) করে এক্সচেঞ্জ রিটার্ন এন্ট্রি করুন; পুরোনো তারিখের বিলটি POS-এ না থাকলে ${eb.saleDate} তারিখে একটি বিল তৈরি (Create) করে তার বিপরীতে রিটার্ন (Qty -1) দিন।`,
        needsNetDeduct
          ? `EBS শুধু পার্থক্যের টাকা নিয়েছে, কিন্তু POS-এ রিটার্ন না থাকায় ${ebAbs.toFixed(2)} টাকা বেশি দেখাচ্ছে।`
          : `পুরোনো দিনের এক্সচেঞ্জ রিটার্ন ও স্টক হিসাব ঠিক রাখার জন্য এটি প্রয়োজন।`
      ),
      invoice: "Missing Return in POS",
      ebsRef: `${eb.billNo} (${eb.saleDate})`,
      amount: ebAbs,
      cashDelta: scope === "CASH" ? netDelta : 0,
      cardDelta: scope === "CARD" ? netDelta : 0,
      netDelta,
      changeLabel: needsNetDeduct ? `${netDelta.toFixed(2)} (${scope})` : "0.00 (এক্সচেঞ্জ যাচাই)",
    });
  }

  // 6. Check POS Exchange vs EBS Exchange alignment (when POS has returns without Exchange Doc uploaded)
  const posReturnCount = posReturns.length;
  const ebsBlueSameDate = ebsBlueAll.filter((r) => r.dateMatched).length;
  if (posReturnCount > 0 && ebsBlueSameDate === 0 && (ebsExchange || []).length === 0) {
    suggestions.push({
      severity: "info",
      badge: "Exchange Doc আপলোড করুন",
      scopeLabel: "EXCHANGE",
      screens: ["EXCHANGE", "ALL"],
      title: `POS-এ ${posReturnCount}টি রিটার্ন (Qty -1) আছে, কিন্তু EBS Exchange Doc আপলোড করা হয়নি`,
      detail: formatBnDetail(
        `Easy POS-এ এক্সচেঞ্জ রিটার্ন থাকলেও Card 3-এ EBS Exchange Doc (.docx) দেওয়া হয়নি।`,
        `Card 3 থেকে EBS Exchange Doc (.docx) আপলোড করে পুনরায় Compare করুন।`,
        `EBS-এ এক্সচেঞ্জ হওয়া পুরোনো/ডিলিটেড বিলগুলো POS-এর সাথে সঠিক পরামর্শ দিয়ে মিলানোর জন্য।`
      ),
      invoice: `${posReturnCount} Return(s)`,
      ebsRef: "No Docx",
      amount: "-",
      cashDelta: 0,
      cardDelta: 0,
      netDelta: 0,
      changeLabel: "0.00",
    });
  }

  return suggestions;
}

function formatDeltaValue(val) {
  const num = Math.round((Number(val) || 0) * 100) / 100;
  const sign = num > 0 ? "+" : "";
  return `${sign}${num.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function applyDeltaClass(el, val) {
  if (!el) return;
  el.classList.remove("pos", "neg");
  const num = Math.round((Number(val) || 0) * 100) / 100;
  if (num > 0) el.classList.add("pos");
  else if (num < 0) el.classList.add("neg");
}

function renderSuggestions() {
  if (!suggestionsSection || !suggestionsList) return;
  // Always show ALL suggestions across Card, Cash, and Exchange independent of active tab
  const visible = viewState.suggestions || [];

  suggestionsSection.style.display = "block";
  suggestionsList.innerHTML = "";

  let totalDeleteDelta = 0;
  let totalAddDelta = 0;
  let totalEditDelta = 0;
  let totalCashDelta = 0;
  let totalCardDelta = 0;
  let totalNetDelta = 0;
  for (const s of visible) {
    const nd = Number(s.netDelta) || 0;
    if (s.actionKind === "DELETE") totalDeleteDelta += nd;
    else if (s.actionKind === "ADD") totalAddDelta += nd;
    else if (s.actionKind === "EDIT") totalEditDelta += nd;
    totalCashDelta += Number(s.cashDelta) || 0;
    totalCardDelta += Number(s.cardDelta) || 0;
    totalNetDelta += nd;
  }

  if (finalDeleteChangeEl) {
    finalDeleteChangeEl.textContent = formatDeltaValue(totalDeleteDelta);
    applyDeltaClass(finalDeleteChangeEl, totalDeleteDelta);
  }
  if (finalAddChangeEl) {
    finalAddChangeEl.textContent = formatDeltaValue(totalAddDelta);
    applyDeltaClass(finalAddChangeEl, totalAddDelta);
  }
  if (finalEditChangeEl) {
    finalEditChangeEl.textContent = formatDeltaValue(totalEditDelta);
    applyDeltaClass(finalEditChangeEl, totalEditDelta);
  }
  if (finalCashChangeEl) {
    finalCashChangeEl.textContent = formatDeltaValue(totalCashDelta);
    applyDeltaClass(finalCashChangeEl, totalCashDelta);
  }
  if (finalCardChangeEl) {
    finalCardChangeEl.textContent = formatDeltaValue(totalCardDelta);
    applyDeltaClass(finalCardChangeEl, totalCardDelta);
  }
  if (finalAmountChangeEl) {
    finalAmountChangeEl.textContent = formatDeltaValue(totalNetDelta);
    applyDeltaClass(finalAmountChangeEl, totalNetDelta);
  }

  if (suggestionsFinalBanner) {
    const pt = viewState.posTotals || { positive: 0, returns: 0, net: 0, cashNet: 0, cardNet: 0, ebsPdfGross: 0, ebsPdfCash: 0, ebsPdfCard: 0 };
    const afterNet = Math.round((pt.net + totalNetDelta) * 100) / 100;
    const realGapTotal = Math.round((pt.ebsPdfGross - pt.net) * 100) / 100;
    const realGapCash = Math.round((pt.ebsPdfCash - pt.cashNet) * 100) / 100;
    const fmt = (n) => Number(n || 0).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const roundedNet = Math.round(totalNetDelta * 100) / 100;
    const dirWord = roundedNet > 0 ? "INCREASES" : roundedNet < 0 ? "DECREASES" : "STAYS UNCHANGED";
    const dirClass = roundedNet > 0 ? "pos" : roundedNet < 0 ? "neg" : "";

    suggestionsFinalBanner.style.display = "flex";
    suggestionsFinalBanner.innerHTML = `
      <span>
        After all edits (Delete ${formatDeltaValue(totalDeleteDelta)} · Add ${formatDeltaValue(totalAddDelta)} · Edit ${formatDeltaValue(totalEditDelta)}):
        Easy POS Net Sale <strong class="${dirClass}">${dirWord} by ${formatDeltaValue(roundedNet)}</strong>
        (${fmt(pt.net)} → <strong style="color:#f8fafc;">${fmt(afterNet)}</strong>)
      </span>
      <span style="font-family: monospace; font-size: 0.84rem; color: #94a3b8;">
        EBS PDF Total: <strong style="color:#f8fafc;">${fmt(pt.ebsPdfGross)}</strong> |
        Real Gap (EBS - POS Net): <strong class="${realGapTotal < 0 ? "neg" : "pos"}">${formatDeltaValue(realGapTotal)}</strong>
        (Cash: <strong class="${realGapCash < 0 ? "neg" : "pos"}">${formatDeltaValue(realGapCash)}</strong>)
      </span>
    `;
  }

  if (suggestionsCountBadge) {
    suggestionsCountBadge.textContent = `${visible.length}টি পরামর্শ`;
  }
  if (suggestionsSummary) {
    suggestionsSummary.textContent =
      "Card, Cash এবং Exchange-এর সব Easy POS সংশোধনের তালিকা (সমস্যা, কী পরিবর্তন করবেন ও কেন করবেন)।";
  }

  if (visible.length === 0) {
    const okCard = document.createElement("div");
    okCard.className = "suggestion-card sev-ok";
    okCard.innerHTML = `
      <div class="suggestion-main">
        <div class="suggestion-title-row">
          <span class="suggestion-badge">সব মিলে গেছে</span>
          <span class="suggestion-title">All Clear — Easy POS-এ কোনো পরিবর্তনের প্রয়োজন নেই</span>
        </div>
        <div class="suggestion-detail">• সমস্যা: কোনো গরমিল পাওয়া যায়নি।
• কী পরিবর্তন করবেন: কোনো এডিট বা রিটার্ন করতে হবে না।
• কেন করবেন: Card, Cash এবং Exchange-এর সব হিসাব EBS-এর সাথে সম্পূর্ণ মিলে গেছে।</div>
      </div>
    `;
    suggestionsList.appendChild(okCard);
    return;
  }

  visible.forEach((s, idx) => {
    const card = document.createElement("div");
    card.className = `suggestion-card sev-${s.severity}`;
    const amtText = typeof s.amount === "number"
      ? s.amount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })
      : escapeHtml(s.amount || "-");
    const scopeTag = s.scopeLabel ? `<span class="scope-pill">${escapeHtml(s.scopeLabel)}</span>` : "";
    card.innerHTML = `
      <div class="suggestion-main">
        <div class="suggestion-title-row">
          <span class="suggestion-badge">${idx + 1}. ${escapeHtml(s.badge)}</span>
          ${scopeTag}
          <span class="suggestion-title">${escapeHtml(s.title)}</span>
        </div>
        <div class="suggestion-detail">${escapeHtml(s.detail)}</div>
      </div>
      <div class="suggestion-meta">
        <span>POS: <strong>${escapeHtml(s.invoice)}</strong></span>
        <span>EBS: <strong>${escapeHtml(s.ebsRef)}</strong></span>
        <span>Amt: <strong>${amtText}</strong></span>
        <span>Change: <strong>${escapeHtml(s.changeLabel || "0.00")}</strong></span>
      </div>
    `;
    suggestionsList.appendChild(card);
  });
}

function renderExchangeView() {
  const posRows = viewState.posExchange || [];
  const ebsRows = viewState.ebsExchange || [];
  const posPdfRows = viewState.posExchangePdf || [];
  if (exchangeCountBadge) {
    exchangeCountBadge.textContent = `${posRows.length} POS / ${ebsRows.length} EBS / ${posPdfRows.length} Exch PDF`;
  }

  if (posExchangeBody) {
    posExchangeBody.innerHTML = "";
    let posNetSum = 0;
    let posRefSum = 0;
    posRows.forEach((r, idx) => {
      const priceVal = Number(r.unitPrice) || 0;
      const refVal = Number(r.refundCredit) || 0;
      posNetSum += priceVal;
      posRefSum += refVal;
      const tr = document.createElement("tr");
      tr.className = r.isExchanged ? "row-pdf-plugged" : "row-matched";
      tr.innerHTML = `
        <td style="color: var(--text-secondary);">${idx + 1}</td>
        <td><span class="status-tag ${r.isExchanged ? "pdf-plugged" : "matched"}">${r.isExchanged ? "Return (Qty -1)" : "New (Exchange)"}</span></td>
        <td><code>${escapeHtml(r.invoiceNo)}</code></td>
        <td style="font-weight: 600;">${escapeHtml(r.productName)}</td>
        <td><code>${escapeHtml(r.model)}</code></td>
        <td><code>${escapeHtml(r.barcode)}</code></td>
        <td style="text-align: center; font-weight: 700;">${r.rawQty}</td>
        <td style="font-weight: 600;">${priceVal.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        <td>${refVal > 0 ? refVal.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : "-"}</td>
      `;
      posExchangeBody.appendChild(tr);
    });
    if (posExchangeFoot) {
      posExchangeFoot.innerHTML = `
        <tr>
          <td colspan="7" class="total-label">POS EXCHANGE NET (${posRows.length} rows)</td>
          <td class="sum-value">${posNetSum.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
          <td class="sum-diff">${posRefSum.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        </tr>
      `;
    }
  }

  if (ebsExchangeBody) {
    ebsExchangeBody.innerHTML = "";
    let blueSum = 0;
    let yellowSum = 0;
    ebsRows.forEach((r, idx) => {
      const isBlue = r.type === "BLUE";
      const priceVal = Number(r.unitPrice) || 0;
      if (isBlue) blueSum += priceVal;
      else yellowSum += priceVal;
      const tr = document.createElement("tr");
      tr.className = isBlue ? "row-doc-only" : "row-prefix-mismatch";
      tr.innerHTML = `
        <td style="color: var(--text-secondary);">${idx + 1}</td>
        <td><span class="status-tag ${isBlue ? "exch-blue" : "exch-yellow"}">${isBlue ? "Previous (Blue)" : "Changed (Yellow)"}</span></td>
        <td><code>${escapeHtml(r.saleDate)}</code></td>
        <td><span class="status-tag ${r.dateMatched ? "matched" : "doc-only"}">${r.dateMatched ? "✓ Same Date" : "✗ Diff Date"}</span></td>
        <td><code>${escapeHtml(r.billNo)}</code></td>
        <td style="font-weight: 600;">${escapeHtml(r.goodsName)}</td>
        <td><code>${escapeHtml(r.styleNo)}</code></td>
        <td style="font-weight: 600;">${priceVal.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        <td>${escapeHtml(r.paymentType)}</td>
        <td><span class="status-tag ${r.inPdf ? "matched" : "excel-only"}">${r.inPdf ? "✓ In PDF" : "Not in PDF"}</span></td>
      `;
      ebsExchangeBody.appendChild(tr);
    });
    if (ebsExchangeFoot) {
      const netEbsEx = yellowSum - blueSum;
      ebsExchangeFoot.innerHTML = `
        <tr>
          <td colspan="7" class="total-label">EBS EXCHANGE NET (Yellow ${yellowSum.toLocaleString()} - Blue ${blueSum.toLocaleString()})</td>
          <td colspan="3" class="sum-diff">${netEbsEx > 0 ? "+" : ""}${netEbsEx.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        </tr>
      `;
    }
  }

  if (posExchPdfBody) {
    posExchPdfBody.innerHTML = "";
    let pdfRetSum = 0;
    let pdfNewSum = 0;
    let pdfEstExclNet = 0;
    if (posPdfRows.length === 0) {
      const emptyTr = document.createElement("tr");
      emptyTr.innerHTML = `<td colspan="10" style="text-align:center; color: var(--text-secondary); padding: 18px;">No POS Exchange Report PDF uploaded (optional — upload Card 4 to inspect RETURN ↔ NEW bill pairs).</td>`;
      posExchPdfBody.appendChild(emptyTr);
    } else {
      posPdfRows.forEach((r) => {
        const tot = Number(r.totalInclVat) || 0;
        const est = Number(r.estExclVat) || 0;
        if (r.isReturn) {
          pdfRetSum += tot;
          pdfEstExclNet -= est;
        } else {
          pdfNewSum += tot;
          pdfEstExclNet += est;
        }
        const tr = document.createElement("tr");
        tr.className = r.isReturn ? "row-pdf-plugged" : "row-matched";
        tr.innerHTML = `
          <td style="color: var(--text-secondary);">${escapeHtml(r.sl)}</td>
          <td><code>${escapeHtml(r.exDate)}</code></td>
          <td><span class="status-tag ${r.isReturn ? "pdf-plugged" : "matched"}">${escapeHtml(r.type)}</span></td>
          <td><code>${escapeHtml(r.billNo)}</code></td>
          <td><code>${escapeHtml(r.billSaleDate || "-")}</code></td>
          <td style="font-weight: 600;">${escapeHtml(r.productName)} (Qty: ${r.qty})</td>
          <td><code>${escapeHtml(r.barcode)}</code></td>
          <td>${(Number(r.discount) || 0).toFixed(2)}</td>
          <td style="font-weight: 600;">${r.isReturn ? "-" : ""}${tot.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
          <td>${r.isReturn ? "-" : ""}${est.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
        `;
        posExchPdfBody.appendChild(tr);
      });
    }
    if (posExchPdfFoot) {
      const netInclVat = pdfNewSum - pdfRetSum;
      posExchPdfFoot.innerHTML = posPdfRows.length
        ? `
          <tr>
            <td colspan="8" class="total-label">POS EXCHANGE PDF NET (New ${pdfNewSum.toLocaleString()} - Return ${pdfRetSum.toLocaleString()})</td>
            <td class="sum-value">${netInclVat >= 0 ? "+" : ""}${netInclVat.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
            <td class="sum-diff">${pdfEstExclNet >= 0 ? "+" : ""}${pdfEstExclNet.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>
          </tr>
        `
        : "";
    }
  }
}

// Helper to normalize DD/MM/YYYY or YYYY-MM-DD dates for comparison
function normalizeDate(str) {
  const s = String(str || "").trim();
  let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (m) {
    const d = m[1].padStart(2, "0");
    const mo = m[2].padStart(2, "0");
    const y = m[3].length === 2 ? "20" + m[3] : m[3];
    return `${d}/${mo}/${y}`;
  }
  m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
  if (m) {
    return `${m[3].padStart(2, "0")}/${m[2].padStart(2, "0")}/${m[1]}`;
  }
  return s.toUpperCase();
}

// Extract sale date (DD/MM/YYYY) encoded inside Easy POS bill numbers like ED-25-20261213-00018
function extractBillDate(billNo) {
  const m = String(billNo || "").match(/(?:^|[-/])(20\d{2})(\d{2})(\d{2})(?:[-/]|$)/);
  if (!m) return "";
  return `${m[3]}/${m[2]}/${m[1]}`;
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

// Helper to detect yellow text color hex (e.g. "FFFF00")
function isYellowColorHex(hex) {
  const clean = String(hex || "").replace(/^#/, "").trim();
  if (!/^[0-9A-Fa-f]{6}$/.test(clean)) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return r > 180 && g > 180 && b < 100;
}

function escapeXml(str) {
  return String(str === null || str === undefined ? "" : str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

// Extract structured rows (both Blue Previous Bill and Yellow Changed Bill) and metadata
// from either a Word table (<w:tbl>) or tab-delimited paragraphs (<w:p>, separate or interleaved).
function extractExchangeDocxData(xmlStr) {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlStr, "application/xml");

  const rows = [];
  let storeName = "";
  let fromText = "";
  let toText = "";
  let summaryText = "";

  // Case 1: Already aligned Word table (<w:tbl>)
  const tables = xmlDoc.getElementsByTagName("w:tbl");
  if (tables.length > 0) {
    const pAll = xmlDoc.getElementsByTagName("w:p");
    for (let i = 0; i < pAll.length; i++) {
      // Only inspect top-level paragraphs outside tables for metadata
      if (pAll[i].parentNode && pAll[i].parentNode.nodeName === "w:body") {
        const txt = (pAll[i].textContent || "").trim();
        for (const seg of txt.split("|").map((s) => s.trim()).filter(Boolean)) {
          if (/From\s*:/i.test(seg)) fromText = seg;
          else if (/To\s*:/i.test(seg)) toText = seg;
          else if (/Refund\s*=/i.test(seg) || /Total\s*Bill/i.test(seg)) summaryText = seg;
          else if (/Easy\s*-/i.test(seg)) storeName = seg;
        }
      }
    }

    const trs = tables[0].getElementsByTagName("w:tr");
    for (let r = 0; r < trs.length; r++) {
      const tcs = trs[r].getElementsByTagName("w:tc");
      if (tcs.length < 8) continue;
      const cellTexts = [];
      for (let c = 0; c < tcs.length; c++) {
        cellTexts.push((tcs[c].textContent || "").trim());
      }
      // Skip header row
      if (cellTexts.some((t) => /sale\s*date/i.test(t))) continue;

      // 9-column format: Type | Sale Date | Bill Number | Goods | Barcode | Style No. | Price | Dis | Pay Type
      const offset = tcs.length >= 9 ? 1 : 0;
      const typeLabel = offset ? cellTexts[0].toUpperCase() : "";
      const saleDate = cellTexts[offset] || "";
      if (!/^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(saleDate)) continue;

      let rowType = "BLUE";
      if (typeLabel.includes("CHANGED") || typeLabel.includes("YELLOW") || typeLabel.includes("NEW")) {
        rowType = "YELLOW";
      } else if (!typeLabel) {
        const colors = trs[r].getElementsByTagName("w:color");
        for (let k = 0; k < colors.length; k++) {
          const val = colors[k].getAttribute("w:val") || "";
          if (isYellowColorHex(val)) { rowType = "YELLOW"; break; }
          if (isBlueColorHex(val)) { rowType = "BLUE"; break; }
        }
      }

      const priceNum = parseFloat((cellTexts[offset + 5] || "").replace(/,/g, ""));
      const disNum = parseFloat((cellTexts[offset + 6] || "").replace(/,/g, ""));
      rows.push({
        type: rowType,
        saleDate: saleDate,
        billNo: cellTexts[offset + 1] || "",
        goodsName: cellTexts[offset + 2] || "",
        barcodeNo: cellTexts[offset + 3] || "",
        styleNo: cellTexts[offset + 4] || "",
        unitPrice: isNaN(priceNum) ? (cellTexts[offset + 5] || "") : priceNum,
        discount: isNaN(disNum) ? (cellTexts[offset + 6] || "") : disNum,
        paymentType: (cellTexts[offset + 7] || "Cash").trim(),
      });
    }
    return { storeName, fromText, toText, summaryText, rows };
  }

  // Case 2: Paragraph/tab format (separate or interleaved Yellow + Blue in same <w:p>)
  const pNodes = xmlDoc.getElementsByTagName("w:p");
  for (let i = 0; i < pNodes.length; i++) {
    const p = pNodes[i];
    const rNodes = p.getElementsByTagName("w:r");

    let allText = "";
    let blueStr = "";
    let yellowStr = "";
    let hasBlue = false;
    let hasYellow = false;

    for (let j = 0; j < rNodes.length; j++) {
      const r = rNodes[j];
      const tabs = r.getElementsByTagName("w:tab");
      for (let t = 0; t < tabs.length; t++) {
        allText += "\t";
        blueStr += "\t";
        yellowStr += "\t";
      }

      let runText = "";
      const tNodes = r.getElementsByTagName("w:t");
      for (let t = 0; t < tNodes.length; t++) {
        runText += tNodes[t].textContent || "";
      }
      if (!runText) continue;
      allText += runText;

      const colorNodes = r.getElementsByTagName("w:color");
      const colorVal = colorNodes.length > 0 ? (colorNodes[0].getAttribute("w:val") || "") : "";

      if (isBlueColorHex(colorVal)) {
        blueStr += runText;
        hasBlue = true;
      } else if (isYellowColorHex(colorVal)) {
        yellowStr += runText;
        hasYellow = true;
      }
    }

    const cleanAll = allText.replace(/\t+/g, " ").replace(/\s+/g, " ").trim();
    if (!cleanAll) continue;

    if (/From\s*:/i.test(cleanAll)) {
      const m = cleanAll.match(/From\s*:.*$/i);
      if (m) fromText = m[0].trim();
    }
    if (/To\s*:/i.test(cleanAll)) {
      const m = cleanAll.match(/To\s*:.*$/i);
      if (m) toText = m[0].trim();
    }
    if (/Easy\s*-/i.test(cleanAll)) {
      const m = cleanAll.match(/Easy\s*-\s*[^\t]+?(?=\s+To\s*:|$)/i);
      if (m) storeName = m[0].trim();
    }
    if (/Refund\s*=/i.test(cleanAll) || /Total\s*Bill\s*=/i.test(cleanAll)) {
      summaryText = cleanAll;
      continue;
    }

    const bFields = hasBlue ? blueStr.split("\t").map((s) => s.trim()).filter(Boolean) : [];
    const yFields = hasYellow ? yellowStr.split("\t").map((s) => s.trim()).filter(Boolean) : [];

    const isBlueData = bFields.length >= 7 && /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(bFields[0]);
    const isYellowData = yFields.length >= 7 && /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(yFields[0]);

    if (isBlueData) {
      const priceNum = parseFloat((bFields[5] || "").replace(/,/g, ""));
      const disNum = parseFloat((bFields[6] || "").replace(/,/g, ""));
      rows.push({
        type: "BLUE",
        saleDate: bFields[0],
        billNo: bFields[1] || "",
        goodsName: bFields[2] || "",
        barcodeNo: bFields[3] || "",
        styleNo: bFields[4] || "",
        unitPrice: isNaN(priceNum) ? bFields[5] : priceNum,
        discount: isNaN(disNum) ? bFields[6] : disNum,
        paymentType: (bFields[7] || "Cash").trim(),
      });
    }

    if (isYellowData) {
      const priceNum = parseFloat((yFields[5] || "").replace(/,/g, ""));
      const disNum = parseFloat((yFields[6] || "").replace(/,/g, ""));
      // In interleaved Crystal Reports exports, both Pay Type tokens may share the blue color run
      const yellowPay = yFields[7] || (isBlueData && bFields.length >= 9 ? bFields[8] : "") || (isBlueData ? bFields[7] : "") || "Cash";
      rows.push({
        type: "YELLOW",
        saleDate: yFields[0],
        billNo: yFields[1] || "",
        goodsName: yFields[2] || "",
        barcodeNo: yFields[3] || "",
        styleNo: yFields[4] || "",
        unitPrice: isNaN(priceNum) ? yFields[5] : priceNum,
        discount: isNaN(disNum) ? yFields[6] : disNum,
        paymentType: yellowPay.trim(),
      });
    }
  }

  return { storeName, fromText, toText, summaryText, rows };
}

// Rebuild a clean, aligned .docx (Word table layout) preserving the original package & section settings
async function buildAlignedExchangeDocx(zip, originalXml, parsedData) {
  const docOpenMatch = originalXml.match(/<w:document\b[^>]*>/);
  const docOpenTag = docOpenMatch
    ? docOpenMatch[0]
    : '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">';
  const sectPrMatch = originalXml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/);
  const sectPrXml = sectPrMatch
    ? sectPrMatch[0]
    : '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="540" w:right="540" w:bottom="540" w:left="540"/></w:sectPr>';

  const colWidths = [1050, 1150, 1200, 2500, 1550, 1450, 860, 650, 750];
  const headers = [
    "Type",
    "Sale Date",
    "Bill No.",
    "Goods Description",
    "Barcode No.",
    "Style No.",
    "Unit Price",
    "Dis.",
    "Pay Type",
  ];

  const makeCell = (text, width, opts = {}) => {
    const align = opts.align || "left";
    const color = opts.color || "1E293B";
    const fill = opts.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${opts.fill}"/>` : "";
    const bold = opts.bold ? "<w:b/><w:bCs/>" : "";
    const sz = opts.sz || 17;
    return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${fill}<w:tcMar><w:top w:w="80" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:left w:w="90" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tcMar><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/><w:jc w:val="${align}"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>${bold}<w:color w:val="${color}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p></w:tc>`;
  };

  const titleXml = `<w:p><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:b/><w:color w:val="0F172A"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>Previous Bill Changes Goods Information</w:t></w:r></w:p>`;

  const metaParts = [parsedData.storeName, parsedData.fromText, parsedData.toText].filter(Boolean).join("   |   ");
  const metaXml = metaParts
    ? `<w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:color w:val="475569"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${escapeXml(metaParts)}</w:t></w:r></w:p>`
    : "";

  const legendXml = `<w:p><w:pPr><w:spacing w:before="0" w:after="140"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:b/><w:color w:val="0000FF"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">■ Previous Bill (Blue = Old Deleted Bill)     </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:b/><w:color w:val="B45309"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>■ Changed Bill (Yellow = New Bill)</w:t></w:r></w:p>`;

  const gridColsXml = colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
  const headerCellsXml = headers
    .map((h, idx) =>
      makeCell(h, colWidths[idx], {
        align: idx >= 6 && idx <= 7 ? "right" : idx === 8 || idx <= 1 ? "center" : "left",
        color: "FFFFFF",
        fill: "1E293B",
        bold: true,
        sz: 17,
      })
    )
    .join("");
  const headerRowXml = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${headerCellsXml}</w:tr>`;

  const dataRowsXml = parsedData.rows
    .map((r) => {
      const isBlue = r.type === "BLUE";
      const fill = isBlue ? "EFF6FF" : "FEF9C3";
      const color = isBlue ? "0000FF" : "854D0E";
      const typeText = isBlue ? "Previous" : "Changed";
      const vals = [
        typeText,
        r.saleDate,
        r.billNo,
        r.goodsName,
        r.barcodeNo,
        r.styleNo,
        String(r.unitPrice),
        String(r.discount),
        r.paymentType,
      ];
      const cellsXml = vals
        .map((val, idx) =>
          makeCell(val, colWidths[idx], {
            align: idx >= 6 && idx <= 7 ? "right" : idx === 8 || idx <= 1 ? "center" : "left",
            color,
            fill,
            bold: idx === 0 || idx === 2,
            sz: 17,
          })
        )
        .join("");
      return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cellsXml}</w:tr>`;
    })
    .join("");

  const tblXml = `<w:tbl><w:tblPr><w:tblW w:w="11160" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/></w:tblBorders></w:tblPr><w:tblGrid>${gridColsXml}</w:tblGrid>${headerRowXml}${dataRowsXml}</w:tbl>`;

  const summaryXml = parsedData.summaryText
    ? `<w:p><w:pPr><w:spacing w:before="140" w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:b/><w:color w:val="0F172A"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${escapeXml(parsedData.summaryText)}</w:t></w:r></w:p>`
    : "";

  const newDocXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${docOpenTag}<w:body>${titleXml}${metaXml}${legendXml}${tblXml}${summaryXml}${sectPrXml}</w:body></w:document>`;

  zip.file("word/document.xml", newDocXml);
  return await zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
  });
}

// XML parser for EBS Exchange Docx ("Previous Bill Changes Goods Information"):
// Extracts ONLY blue-colored Previous Bill rows (old bills deleted from EBS Daily Sales PDF).
function parseExchangeDocx(xmlStr) {
  const { rows } = extractExchangeDocxData(xmlStr);
  return rows
    .filter((r) => r.type === "BLUE")
    .map((r) => ({
      docSl: "EXCH",
      saleDate: r.saleDate,
      billNo: r.billNo,
      goodsName: r.goodsName,
      model: "",
      barcode: r.styleNo,
      unitPrice: r.unitPrice,
      discount: r.discount,
      paymentType: r.paymentType,
    }));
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

// Shared helper to extract visual rows sorted top-to-bottom and left-to-right from any PDF
async function extractPdfVisualRows(pdfDoc) {
  const pages = [];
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

    rawItems.sort((a, b) => b.y - a.y);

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
    pages.push({ pageNum, rows });
  }
  return pages;
}

// PDF parser for Daily Sales Information PDF
async function parseSalesPdf(pdfDoc) {
  const items = [];
  const footerTotals = { grossAmount: null, totalCash: null, totalCard: null };
  const pages = await extractPdfVisualRows(pdfDoc);

  for (const { rows } of pages) {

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

      // Capture footer totals before skipping summary lines
      if (lowerText.startsWith("sub total") || lowerText.startsWith("total ")) {
        const grossMatch = rowText.match(/Gross\s*Amount\s*=\s*([\d,]+(?:\.\d+)?)/i);
        if (grossMatch) footerTotals.grossAmount = parseFloat(grossMatch[1].replace(/,/g, ""));
        const cashMatch = rowText.match(/Total\s*Cash\s*=\s*([\d,]+(?:\.\d+)?)/i);
        if (cashMatch) footerTotals.totalCash = parseFloat(cashMatch[1].replace(/,/g, ""));
        const cardMatch = rowText.match(/Total\s*Card\s*=\s*([\d,]+(?:\.\d+)?)/i);
        if (cardMatch) footerTotals.totalCard = parseFloat(cardMatch[1].replace(/,/g, ""));
        continue;
      }

      // Skip headers, page numbers, and summary totals
      if (
        lowerText.includes("daily sales information") ||
        lowerText.includes("bill number") ||
        lowerText.startsWith("from :") ||
        lowerText.startsWith("to :") ||
        lowerText.startsWith("easy -") ||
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

  items.footerTotals = footerTotals;
  return items;
}

// PDF parser for Easy POS Exchange Report Summary PDF
async function parsePosExchangePdf(pdfDoc) {
  const items = [];
  const summary = { fromDate: "", toDate: "", branch: "", totalRefund: 0, totalReturn: 0, totalNew: 0, netAmount: 0 };
  const pages = await extractPdfVisualRows(pdfDoc);

  // Default column boundaries calibrated from Easy POS Exchange Report Summary layout
  let colX = {
    exDate: 45,
    billNo: 105,
    type: 205,
    product: 255,
    barcode: 410,
    disc: 492,
    total: 534,
  };
  let currentPairSl = 0;
  let hasSeenTableHeader = false;
  let pastFooter = false;

  for (const { rows } of pages) {
    for (const row of rows) {
      const rowText = row.cells.map((c) => c.str).join(" ");
      const low = rowText.toLowerCase();

      // Parse metadata / summary values
      const rangeM = rowText.match(/From:\s*([0-9\-\/]+)\s*To:\s*([0-9\-\/]+)/i);
      if (rangeM) {
        summary.fromDate = normalizeDate(rangeM[1]);
        summary.toDate = normalizeDate(rangeM[2]);
      }
      const brM = rowText.match(/Branch Name:\s*([^|]+?)(?:\s+From:|$)/i);
      if (brM) summary.branch = brM[1].trim();
      const refM = rowText.match(/Total Refund Amount:\s*(?:Tk\s*)?([0-9,]+\.?\d*)/i);
      if (refM) summary.totalRefund = parseFloat(refM[1].replace(/,/g, "")) || 0;
      const retM = rowText.match(/Total Return Amount:\s*(?:Tk\s*)?([0-9,]+\.?\d*)/i);
      if (retM) summary.totalReturn = parseFloat(retM[1].replace(/,/g, "")) || 0;
      const newM = rowText.match(/Total New Bill Amount:\s*(?:Tk\s*)?([0-9,]+\.?\d*)/i);
      if (newM) summary.totalNew = parseFloat(newM[1].replace(/,/g, "")) || 0;
      const netM = rowText.match(/Net (?:Amount|Balance):\s*(?:Tk\s*)?([+\-]?[0-9,]+\.?\d*)/i);
      if (netM) summary.netAmount = parseFloat(netM[1].replace(/,/g, "")) || 0;

      // Dynamically refine column boundaries from table header row
      if (low.includes("bill number") && low.includes("barcode")) {
        hasSeenTableHeader = true;
        pastFooter = false;
        const findCol = (kw) => row.cells.find((c) => c.str.toLowerCase().includes(kw));
        const cDate = findCol("date");
        const cBill = findCol("bill");
        const cType = findCol("type");
        const cProd = findCol("product");
        const cBar = findCol("barcode");
        const cDisc = findCol("disc");
        const cTot = findCol("total");
        if (cDate && cBill && cType && cProd && cBar && cTot) {
          colX = {
            exDate: cDate.x - 6,
            billNo: cBill.x - 8,
            type: cType.x - 10,
            product: cProd.x - 10,
            barcode: cBar.x - 12,
            disc: cDisc ? cDisc.x - 12 : cBar.x + 70,
            total: cTot.x - 10,
          };
        }
        continue;
      }

      if (!hasSeenTableHeader || pastFooter) continue;
      if (/^(total\s+(refund|return|bill)|net\s+balance)/i.test(low.trim())) {
        pastFooter = true;
        continue;
      }

      const cols = { sl: [], exDate: [], billNo: [], type: [], product: [], barcode: [], disc: [], total: [] };
      for (const c of row.cells) {
        if (c.x < colX.exDate) cols.sl.push(c);
        else if (c.x < colX.billNo) cols.exDate.push(c);
        else if (c.x < colX.type) cols.billNo.push(c);
        else if (c.x < colX.product) cols.type.push(c);
        else if (c.x < colX.barcode) cols.product.push(c);
        else if (c.x < colX.disc) cols.barcode.push(c);
        else if (c.x < colX.total) cols.disc.push(c);
        else cols.total.push(c);
      }

      const slStr = joinPdfCells(cols.sl);
      const exDateStr = joinPdfCells(cols.exDate);
      const billNoStr = joinPdfCells(cols.billNo);
      const typeStr = joinPdfCells(cols.type).toUpperCase();
      const prodStr = joinPdfCells(cols.product);
      const barStr = joinPdfCells(cols.barcode);
      const discStr = joinPdfCells(cols.disc);
      const totStr = joinPdfCells(cols.total);

      if (/^\d+$/.test(slStr)) {
        currentPairSl = parseInt(slStr, 10);
      }

      if (typeStr === "RETURN" || typeStr === "REFUND" || typeStr === "NEW") {
        let productName = prodStr;
        let qty = 1;
        const qtyM = prodStr.match(/^(.*?)\s*\(Qty:\s*(\d+)\)\s*$/i);
        if (qtyM) {
          productName = qtyM[1].trim();
          qty = parseInt(qtyM[2], 10) || 1;
        }
        const totalInclVat = parseFloat(totStr.replace(/,/g, "")) || 0;
        const discount = parseFloat(discStr.replace(/,/g, "")) || 0;
        const estExclVat = Math.round((totalInclVat / 1.1) * 100) / 100;
        const isReturn = typeStr === "RETURN" || typeStr === "REFUND";

        items.push({
          sl: slStr || String(currentPairSl || items.length + 1),
          pairSl: currentPairSl || items.length + 1,
          exDate: normalizeDate(exDateStr),
          billNo: billNoStr,
          billSaleDate: extractBillDate(billNoStr),
          type: typeStr,
          isReturn,
          productName,
          qty,
          signedQty: isReturn ? -qty : qty,
          barcode: barStr,
          discount,
          totalInclVat,
          estExclVat,
        });
      } else if (!typeStr && !billNoStr && !barStr && prodStr && items.length > 0) {
        // Wrapped continuation line of previous product description
        const last = items[items.length - 1];
        const merged = `${last.productName} ${prodStr}`.trim();
        const qtyM = merged.match(/^(.*?)\s*\(Qty:\s*(\d+)\)\s*$/i);
        if (qtyM) {
          last.productName = qtyM[1].trim();
          last.qty = parseInt(qtyM[2], 10) || last.qty;
          last.signedQty = last.isReturn ? -last.qty : last.qty;
        } else {
          last.productName = merged;
        }
      }
    }
  }

  items.summary = summary;
  return items;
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

function buildComparisonWorksheet(rows) {
  const exportData = rows.map((r) => {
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

  let expDocCash = 0;
  let expDocCard = 0;
  for (const r of rows) {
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
  worksheet["!cols"] = [
    { wch: 16 }, // Status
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
  return worksheet;
}

// Download Excel with separate sheets for Card, Cash, Exchange, and All Combined
downloadBtn.addEventListener("click", () => {
  if (!viewState.ALL || viewState.ALL.length === 0) return;

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, buildComparisonWorksheet(viewState.CARD), "Card");
  XLSX.utils.book_append_sheet(workbook, buildComparisonWorksheet(viewState.CASH), "Cash");

  const exchExport = [];
  for (const r of viewState.posExchange || []) {
    exchExport.push({
      Source: "POS Excel",
      Type: r.isExchanged ? "Return (Qty -1)" : "New (Exchange)",
      "Sale Date": "",
      "Date Match": "",
      "Invoice / Bill No.": r.invoiceNo,
      "Product / Goods": r.productName,
      Model: r.model,
      Barcode: r.barcode,
      Qty: r.rawQty,
      "Unit Price": r.unitPrice,
      "Refund Credit": r.refundCredit || 0,
      "Pay Type / Status": r.paymentMode,
    });
  }
  for (const r of viewState.ebsExchange || []) {
    exchExport.push({
      Source: "EBS Exchange Doc",
      Type: r.type === "BLUE" ? "Previous (Blue)" : "Changed (Yellow)",
      "Sale Date": r.saleDate,
      "Date Match": r.dateMatched ? "Same Date" : "Diff Date",
      "Invoice / Bill No.": r.billNo,
      "Product / Goods": r.goodsName,
      Model: "",
      Barcode: r.styleNo,
      Qty: r.type === "BLUE" ? -1 : 1,
      "Unit Price": r.unitPrice,
      "Refund Credit": "",
      "Pay Type / Status": `${r.paymentType} (${r.inPdf ? "In PDF" : "Not in PDF"})`,
    });
  }
  for (const r of viewState.posExchangePdf || []) {
    exchExport.push({
      Source: "POS Exchange PDF",
      Type: r.type,
      "Sale Date": r.billSaleDate || "",
      "Date Match": r.exDate,
      "Invoice / Bill No.": r.billNo,
      "Product / Goods": r.productName,
      Model: "",
      Barcode: r.barcode,
      Qty: r.signedQty,
      "Unit Price": r.isReturn ? -r.totalInclVat : r.totalInclVat,
      "Refund Credit": r.discount || 0,
      "Pay Type / Status": `Incl VAT (Est Excl: ${(r.isReturn ? -r.estExclVat : r.estExclVat).toFixed(2)})`,
    });
  }
  const exchSheet = XLSX.utils.json_to_sheet(exchExport.length ? exchExport : [{ Source: "No Exchange Rows" }]);
  exchSheet["!cols"] = [
    { wch: 16 }, { wch: 18 }, { wch: 12 }, { wch: 12 }, { wch: 22 },
    { wch: 26 }, { wch: 16 }, { wch: 16 }, { wch: 8 }, { wch: 14 }, { wch: 14 }, { wch: 24 },
  ];
  XLSX.utils.book_append_sheet(workbook, exchSheet, "Exchange");
  XLSX.utils.book_append_sheet(workbook, buildComparisonWorksheet(viewState.ALL), "All Combined");

  const suggList = viewState.suggestions || [];
  const suggExport = suggList.map((s, idx) => ({
    "#": idx + 1,
    Severity: s.severity.toUpperCase(),
    Action: s.badge,
    Scope: s.scopeLabel || s.screens.join(", "),
    "POS Invoice": s.invoice,
    "EBS Bill Ref": s.ebsRef,
    Amount: s.amount,
    "Cash Change": Math.round((Number(s.cashDelta) || 0) * 100) / 100,
    "Card Change": Math.round((Number(s.cardDelta) || 0) * 100) / 100,
    "Final Amount Change": Math.round((Number(s.netDelta) || 0) * 100) / 100,
    "Suggestion Title": s.title,
    Details: s.detail,
  }));
  if (suggExport.length > 0) {
    const sumCashD = suggList.reduce((a, s) => a + (Number(s.cashDelta) || 0), 0);
    const sumCardD = suggList.reduce((a, s) => a + (Number(s.cardDelta) || 0), 0);
    const sumNetD = suggList.reduce((a, s) => a + (Number(s.netDelta) || 0), 0);
    suggExport.push({
      "#": "",
      Severity: "",
      Action: "FINAL AMOUNT CHANGE",
      Scope: "ALL",
      "POS Invoice": "",
      "EBS Bill Ref": "",
      Amount: "",
      "Cash Change": Math.round(sumCashD * 100) / 100,
      "Card Change": Math.round(sumCardD * 100) / 100,
      "Final Amount Change": Math.round(sumNetD * 100) / 100,
      "Suggestion Title": "Total net impact on Easy POS after applying suggestions",
      Details: "",
    });
  }
  const suggSheet = XLSX.utils.json_to_sheet(
    suggExport.length ? suggExport : [{ "#": 1, Action: "Matched", "Final Amount Change": 0, Details: "No changes needed in Easy POS." }]
  );
  suggSheet["!cols"] = [
    { wch: 6 }, { wch: 10 }, { wch: 24 }, { wch: 18 }, { wch: 22 },
    { wch: 16 }, { wch: 12 }, { wch: 14 }, { wch: 14 }, { wch: 18 }, { wch: 44 }, { wch: 64 },
  ];
  XLSX.utils.book_append_sheet(workbook, suggSheet, "Easy POS Suggestions");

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
