// State
let excelWorkbook = null;
let excelFileName = "";
let docFile = null;
let docFileName = "";
let docItems = null;
let exchangeDocItems = [];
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

setupDragAndDrop(excelDropZone, handleExcelFile);
setupDragAndDrop(docDropZone, handleDocFile);
if (exchDropZone) {
  setupDragAndDrop(exchDropZone, handleExchangeDocFile);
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
        else if (col === "payment cash") colIndices.paymentCash = idx;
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
      paymentCashNum: parseMoney(colIndices.paymentCash),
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

  // Build Exchange screen data (POS Exchange invoices + EBS Exchange Doc rows)
  const posExchange = excelItems.filter((e) => e.isExchangeInvoice);
  const ebsExchange = (rawExchangeDocData.rows || []).map((r) => ({
    ...r,
    dateMatched: ebsSaleDates.has(normalizeDate(r.saleDate)),
    inPdf: pdfBillNos.has((r.billNo || "").trim().toUpperCase()),
  }));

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
    excelItems,
  });

  const posPositiveTotal = excelItems.reduce((acc, e) => acc + (!e.isExchanged ? (Number(e.unitPrice) || 0) : 0), 0);
  const posReturnTotal = excelItems.reduce((acc, e) => acc + (e.isExchanged ? (Number(e.unitPrice) || 0) : 0), 0);
  const posNetTotal = posPositiveTotal + posReturnTotal;

  viewState = {
    CARD: cardResult.rows,
    CASH: cashResult.rows,
    ALL: allRows,
    posExchange: posExchange,
    ebsExchange: ebsExchange,
    suggestions: suggestions,
    posTotals: {
      positive: Math.round(posPositiveTotal * 100) / 100,
      returns: Math.round(posReturnTotal * 100) / 100,
      net: Math.round(posNetTotal * 100) / 100,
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
        totalRows: posExchange.length + ebsExchange.length,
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
function buildPosSuggestions({ cardRows, cashRows, posExchange, ebsExchange, excelItems }) {
  const suggestions = [];

  // Map barcode -> list of all POS Excel invoices carrying that positive item
  const invoicesByBarcode = new Map();
  for (const e of excelItems) {
    if (e.isExchanged) continue;
    const bc = (e.barcode || "").trim().toUpperCase();
    if (!bc) continue;
    if (!invoicesByBarcode.has(bc)) invoicesByBarcode.set(bc, []);
    if (e.invoiceNo && !invoicesByBarcode.get(bc).includes(e.invoiceNo)) {
      invoicesByBarcode.get(bc).push(e.invoiceNo);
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
            badge: "Payment Mode Fix",
            actionKind: "PAYMODE",
            scopeLabel: `${xlMode} → ${docMode}`,
            screens: ["CARD", "CASH", "ALL"],
            title: `Edit Invoice ${xl.excelInvoiceNo} in Easy POS: Change ${xlMode} → ${docMode}`,
            detail: `POS recorded "${xl.productName}" (${xl.barcode || xl.model}) as ${xlMode}, while EBS bill ${doc.pdfBillNo} recorded it as ${doc.docPaymentType || docMode}. Update payment type in Easy POS to match EBS.`,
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
      const invHint = allInvs.length > 1 ? ` All POS invoices with this barcode: ${allInvs.join(", ")}.` : "";
      const exchHint = xl.isExchangeInvoice
        ? ` This item is on exchange invoice ${xl.excelInvoiceNo}; verify whether EBS kept the original bill instead of adding this item.`
        : "";
      const screens = xl.isExchangeInvoice ? [scope, "EXCHANGE", "ALL"] : [scope, "ALL"];

      const amt = (typeof xl.unitPrice === "number" ? xl.unitPrice : parseFloat(String(xl.unitPrice).replace(/,/g, "")) || 0)
        - (typeof xl.discount === "number" ? xl.discount : parseFloat(String(xl.discount).replace(/,/g, "")) || 0);
      const netDelta = -amt;
      suggestions.push({
        severity: "action",
        badge: "Void / Return in Easy POS",
        actionKind: "DELETE",
        scopeLabel: xl.isExchangeInvoice ? `${scope} · Exchange` : scope,
        screens,
        title: `Edit or Return 1 pc in Easy POS: ${xl.excelInvoiceNo} (${xl.productName})`,
        detail: `Easy POS has 1 extra "${xl.productName}" (${xl.model || "-"} / ${xl.barcode || "-"}, Price: ${xl.unitPrice}) under ${scope} that is not in EBS.${invHint}${exchHint}`,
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
          badge: "Exchange Sync (Blue Old Bill)",
          actionKind: "ADD",
          scopeLabel: `${scope} · Exchange`,
          screens: [scope, "EXCHANGE", "ALL"],
          title: `Add / Sync Old Bill in Easy POS: EBS ${doc.pdfBillNo} (${doc.productName})`,
          detail: `EBS Exchange Doc shows old bill ${doc.pdfBillNo} (${doc.barcode}, Price: ${doc.docUnitPrice}, ${doc.docPaymentType || scope}) was sold and exchanged on the same date, and is missing from Easy POS. Add/sync this sale (or update the exchange return barcode) in Easy POS.`,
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
          badge: "Add Bill in Easy POS",
          actionKind: "ADD",
          scopeLabel: scope,
          screens: [scope, "ALL"],
          title: `Add Missing Sale in Easy POS: EBS Bill ${doc.pdfBillNo} (${doc.productName})`,
          detail: `EBS Daily Sales PDF has "${doc.productName}" (${doc.model || "-"} / ${doc.barcode || "-"}, Price: ${doc.docUnitPrice}, Payment: ${doc.docPaymentType || scope}) on bill ${doc.pdfBillNo}, which is missing from Easy POS. Add this 1 pc sale in Easy POS under ${scope}.`,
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
        if (Math.abs(pDiff) > 1) parts.push(`Unit Price: POS ${r.unitPrice} vs EBS ${r.docUnitPrice} (${pDiff > 0 ? "+" : ""}${pDiff.toFixed(2)})`);
        if (Math.abs(dDiff) > 1) parts.push(`Discount: POS ${r.discount} vs EBS ${r.docDiscount} (${dDiff > 0 ? "+" : ""}${dDiff.toFixed(2)})`);
        const delta = Math.round((dDiff - pDiff) * 100) / 100;
        suggestions.push({
          severity: "warn",
          badge: r.isOnlineVat ? "Price / Online VAT Check" : "Price / Discount Fix",
          actionKind: "EDIT",
          scopeLabel: scope,
          screens: [scope, "ALL"],
          title: `Check/Edit Invoice ${r.excelInvoiceNo} in Easy POS (${r.productName})`,
          detail: `${parts.join(" | ")} against EBS bill ${r.pdfBillNo}.${r.isOnlineVat ? " (Verify if Online-15% VAT accounts for the price difference.)" : " Update Easy POS to match EBS."}`,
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

  // 5. Check POS Exchange vs EBS Exchange alignment (when POS has returns without matching Blue, or vice versa)
  const posReturnCount = (posExchange || []).filter((r) => r.isExchanged).length;
  const ebsBlueSameDate = (ebsExchange || []).filter((r) => r.type === "BLUE" && r.dateMatched).length;
  if (posReturnCount > 0 && ebsBlueSameDate === 0 && (ebsExchange || []).length === 0) {
    suggestions.push({
      severity: "info",
      badge: "Upload Exchange Doc",
      scopeLabel: "EXCHANGE",
      screens: ["EXCHANGE", "ALL"],
      title: `POS has ${posReturnCount} Return (Qty -1) row(s), but no EBS Exchange Doc uploaded`,
      detail: `Upload the EBS Exchange Doc (.docx) in Card 3 to verify old deleted EBS bills against Easy POS returns.`,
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
    const pt = viewState.posTotals || { positive: 0, returns: 0, net: 0, ebsMerged: 0 };
    const afterPos = Math.round((pt.positive + totalNetDelta) * 100) / 100;
    const afterNet = Math.round((pt.net + totalNetDelta) * 100) / 100;
    const fmt = (n) => Number(n || 0).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const roundedNet = Math.round(totalNetDelta * 100) / 100;
    const dirWord = roundedNet > 0 ? "INCREASES" : roundedNet < 0 ? "DECREASES" : "STAYS UNCHANGED";
    const dirClass = roundedNet > 0 ? "pos" : roundedNet < 0 ? "neg" : "";

    suggestionsFinalBanner.style.display = "flex";
    suggestionsFinalBanner.innerHTML = `
      <span>
        After all edits (Delete ${formatDeltaValue(totalDeleteDelta)} · Add ${formatDeltaValue(totalAddDelta)} · Edit ${formatDeltaValue(totalEditDelta)}):
        Easy POS Total Sale <strong class="${dirClass}">${dirWord} by ${formatDeltaValue(roundedNet)}</strong>
      </span>
      <span style="font-family: monospace; font-size: 0.85rem; color: #94a3b8;">
        POS Sales: ${fmt(pt.positive)} → <strong style="color:#f8fafc;">${fmt(afterPos)}</strong>
        ${pt.returns !== 0 ? ` | Net (after returns): ${fmt(pt.net)} → <strong style="color:#f8fafc;">${fmt(afterNet)}</strong>` : ""}
      </span>
    `;
  }

  if (suggestionsCountBadge) {
    suggestionsCountBadge.textContent = `${visible.length} action${visible.length === 1 ? "" : "s"}`;
  }
  if (suggestionsSummary) {
    suggestionsSummary.textContent =
      "Complete list of Easy POS edits across Card, Cash, and Exchange (independent of tab selection).";
  }

  if (visible.length === 0) {
    const okCard = document.createElement("div");
    okCard.className = "suggestion-card sev-ok";
    okCard.innerHTML = `
      <div class="suggestion-main">
        <div class="suggestion-title-row">
          <span class="suggestion-badge">Matched</span>
          <span class="suggestion-title">All Clear — No changes needed in Easy POS</span>
        </div>
        <div class="suggestion-detail">Every Card, Cash, and Exchange item reconciles cleanly with EBS.</div>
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
  if (exchangeCountBadge) {
    exchangeCountBadge.textContent = `${posRows.length} POS / ${ebsRows.length} EBS rows`;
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
