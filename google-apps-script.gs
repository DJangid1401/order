/**
 * ERP Hub — Google Sheets 2-Way Sync (Company-Wise Tabs & Complete 9-Step Process)
 * Target Spreadsheet ID: 1wudFT2dl2Tvoe8tXGcrba4BW9idgZfF0FeJ-z2_bzvI
 *
 * Tabs created at bottom:
 * 1. Swati Enterprise  (Orders 9-Step Process + Swati Retail Sales)
 * 2. Sudhi Impex       (Orders 9-Step Process + Sudhi Retail Sales)
 * 3. Vilaano           (Orders 9-Step Process + Vilaano E-Com + Vilaano Sales)
 * 4. Siona Plasto      (All Floor Production + 25kg Bag QR Registry + Machine Roster)
 * 5. Sync_Snapshot     (Full JSON backup for 2-way Pull across devices)
 */

const SPREADSHEET_ID = "1wudFT2dl2Tvoe8tXGcrba4BW9idgZfF0FeJ-z2_bzvI";

const PROCESS_HEADERS = [
  "Order ID",
  "Company",
  "Order Date",
  "Target Date",
  "Item Code",
  "Item Name",
  "Ordered Qty",
  "Unit",
  "1. Current Status",
  "2. Q1 Powder (kg)",
  "2. Q2 Powder (kg)",
  "2. Q3 Powder (kg)",
  "2. Total Powder (kg)",
  "2. Bags Used (25kg)",
  "3. Machine",
  "3. Aaj Ka Operator",
  "4. Total Shots",
  "4. Per Shot (g)",
  "4. Mould KVT",
  "4. Actual KVT",
  "5. Outsourced?",
  "5. Vendor / Karigar",
  "6. Return Pcs Wt (kg)",
  "6. Return Runner Wt (kg)",
  "Yield Per 10kg (kg)",
  "7. QC Status",
  "7. QC OK (kg)",
  "7. QC Rejected (kg)",
  "7. QC Inspector",
  "8. Stock In Hand",
  "8. Stored in Siona",
  "9. Dispatched Qty",
  "9. Challan / LR No",
  "9. Vehicle No",
  "9. Driver",
  "Updated By",
  "Updated At",
  "Audit History"
];

function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function buildOrderProcessRows(orders, companyFilter) {
  const rows = [];
  (orders || []).forEach((o) => {
    if (companyFilter && o.company !== companyFilter) return;
    (o.items || []).forEach((it) => {
      const q1 = Number(it.q1 || 0);
      const q2 = Number(it.q2 || 0);
      const q3 = Number(it.q3 || 0);
      const totPow = q1 + q2 + q3;
      const bagsUsed = Number((totPow / 25).toFixed(2));
      const retPcs = Number(it.returnPcsKg || 0);
      const per10Kg = totPow > 0 ? Number(((retPcs / totPow) * 10).toFixed(2)) : 0;
      const auditText = (it.auditLog || [])
        .map((a) => `[${a.at}] ${a.status} (${a.by}): ${a.note}`)
        .join(" | ");

      rows.push([
        o.id,
        o.company,
        o.orderDate || "",
        o.targetDate || "",
        it.code || "",
        it.name || "",
        Number(it.orderedQty || 0),
        it.unit || "",
        it.status || "",
        q1,
        q2,
        q3,
        totPow,
        bagsUsed,
        it.machine || "",
        it.operator || "",
        Number(it.shots || 0),
        Number(it.shotWeight || 0),
        Number(it.mouldKvt || 0),
        Number(it.actualKvt || 0),
        it.outsourced || "No",
        it.vendor || "",
        retPcs,
        Number(it.returnRunnerKg || 0),
        per10Kg,
        it.qcStatus || "Pending",
        Number(it.qcOkKg || 0),
        Number(it.qcRejKg || 0),
        it.qcInspector || "",
        Number(it.stockInHand || 0),
        Number(it.storedQty || 0),
        Number(it.dispatchQty || 0),
        it.challan || "",
        it.vehicle || "",
        it.driver || "",
        it.updatedBy || "",
        it.updatedAt || "",
        auditText
      ]);
    });
  });
  return rows;
}

function writeSectionedSheet(ss, sheetName, headerColor, sections) {
  const sheet = getOrCreateSheet(ss, sheetName);
  sheet.clearContents();
  sheet.clearFormats();

  let currentRow = 1;
  sections.forEach((sec, idx) => {
    if (idx > 0) currentRow += 1; // blank separator row

    // Section Title
    sheet.getRange(currentRow, 1).setValue(sec.title).setFontWeight("bold").setFontSize(11);
    currentRow += 1;

    // Headers
    sheet.getRange(currentRow, 1, 1, sec.headers.length)
      .setValues([sec.headers])
      .setFontWeight("bold")
      .setBackground(headerColor);
    currentRow += 1;

    // Data rows
    if (sec.rows && sec.rows.length > 0) {
      sheet.getRange(currentRow, 1, sec.rows.length, sec.headers.length).setValues(sec.rows);
      currentRow += sec.rows.length;
    } else {
      sheet.getRange(currentRow, 1).setValue("No records yet").setFontStyle("italic");
      currentRow += 1;
    }
  });
  sheet.setFrozenRows(2);
}

function doGet(e) {
  try {
    const ss = getSpreadsheet();
    const snapSheet = ss.getSheetByName("Sync_Snapshot");
    let stateJson = null;
    let updatedAt = null;
    if (snapSheet && snapSheet.getLastRow() >= 2) {
      stateJson = snapSheet.getRange(2, 1).getValue();
      updatedAt = snapSheet.getRange(2, 2).getValue();
    }
    return ContentService.createTextOutput(
      JSON.stringify({
        ok: true,
        updatedAt: updatedAt || null,
        state: stateJson ? JSON.parse(stateJson) : null,
      })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, error: String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    const raw = e && e.postData ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);
    const state = payload.state || payload;
    const ss = getSpreadsheet();
    const now = new Date().toISOString();

    const salesHeaders = ["Invoice #", "Company", "Customer", "Item", "Qty", "Rate (INR)", "Total Incl. GST (INR)", "Date"];
    const salesRowsFor = (comp) =>
      (state.retailSales || [])
        .filter((s) => s.company === comp)
        .map((s) => [s.inv, s.company, s.customer, s.item, s.qty, s.rate, s.total, s.date]);

    // 1. Swati Enterprise Tab
    writeSectionedSheet(ss, "Swati Enterprise", "#fef3c7", [
      {
        title: "SWATI ENTERPRISE — COMPLETE 9-STEP PRODUCTION & DISPATCH TRACKER",
        headers: PROCESS_HEADERS,
        rows: buildOrderProcessRows(state.orders, "Swati Enterprise"),
      },
      {
        title: "SWATI ENTERPRISE — RETAIL & B2B SALES INVOICES",
        headers: salesHeaders,
        rows: salesRowsFor("Swati Enterprise"),
      },
    ]);

    // 2. Sudhi Impex Tab
    writeSectionedSheet(ss, "Sudhi Impex", "#d1fae5", [
      {
        title: "SUDHI IMPEX — COMPLETE 9-STEP PRODUCTION & DISPATCH TRACKER",
        headers: PROCESS_HEADERS,
        rows: buildOrderProcessRows(state.orders, "Sudhi Impex"),
      },
      {
        title: "SUDHI IMPEX — RETAIL & B2B SALES INVOICES",
        headers: salesHeaders,
        rows: salesRowsFor("Sudhi Impex"),
      },
    ]);

    // 3. Vilaano Tab (Production + E-Commerce + Sales)
    const ecomHeaders = [
      "E-Com Order ID", "Channel", "Date", "Customer", "SKU", "Item Name",
      "Qty (Pcs)", "Amount (INR)", "Payment", "Courier", "AWB", "Status", "Linked Prod Order", "Updated At"
    ];
    const ecomRows = (state.ecommerceOrders || []).map((eo) => [
      eo.ecomId, eo.channel, eo.date, eo.customer, eo.sku, eo.itemName,
      eo.qtyPcs, eo.amount, eo.payment, eo.courier, eo.awb, eo.status,
      eo.linkedProdOrder || "", eo.updatedAt || ""
    ]);
    writeSectionedSheet(ss, "Vilaano", "#f3e8ff", [
      {
        title: "VILAANO — COMPLETE 9-STEP PRODUCTION & DISPATCH TRACKER",
        headers: PROCESS_HEADERS,
        rows: buildOrderProcessRows(state.orders, "Vilaano"),
      },
      {
        title: "VILAANO E-COMMERCE ORDERS (AMAZON, FLIPKART, MEESHO, VILAANO.IN)",
        headers: ecomHeaders,
        rows: ecomRows,
      },
      {
        title: "VILAANO — RETAIL & B2B SALES INVOICES",
        headers: salesHeaders,
        rows: salesRowsFor("Vilaano"),
      },
    ]);

    // 4. Siona Plasto Tab (Consolidated Floor Queue + 25kg Bags + Machines)
    const bagHeaders = ["QR Code", "Quality", "Initial (kg)", "Remaining (kg)", "Status", "Vendor", "Date", "Usage Logs"];
    const bagRows = (state.bags || []).map((b) => [
      b.qr, b.quality, b.initialKg, b.remainingKg, b.status, b.vendor, b.date, (b.logs || []).join(" | ")
    ]);
    const machHeaders = ["Machine ID", "Machine Name", "Status", "Aaj Ka Operator", "Shift", "Active Order", "Assigned At"];
    const machRows = (state.machines || []).map((m) => [
      m.id, m.name, m.status, m.operator, m.shift, m.activeOrder, m.assignedAt
    ]);
    writeSectionedSheet(ss, "Siona Plasto", "#dbeafe", [
      {
        title: "SIONA PLASTO — ALL-BRAND FLOOR 9-STEP PRODUCTION QUEUE",
        headers: PROCESS_HEADERS,
        rows: buildOrderProcessRows(state.orders, null),
      },
      {
        title: "SIONA PLASTO — 25 KG RAW MATERIAL BAG QR REGISTRY",
        headers: bagHeaders,
        rows: bagRows,
      },
      {
        title: "SIONA PLASTO — MACHINE & OPERATOR ROSTER",
        headers: machHeaders,
        rows: machRows,
      },
    ]);

    // 5. Sync_Snapshot (Full JSON for 2-way Pull)
    const snapSheet = getOrCreateSheet(ss, "Sync_Snapshot");
    snapSheet.clearContents();
    snapSheet.getRange(1, 1, 2, 2).setValues([
      ["StateJSON", "LastSyncedAt"],
      [JSON.stringify(state), now],
    ]);

    return ContentService.createTextOutput(
      JSON.stringify({ ok: true, syncedAt: now })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, error: String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}
