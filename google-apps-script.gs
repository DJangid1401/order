/**
 * ERP Hub — Google Sheets 2-Way Sync (Company-Wise Tabs & Complete 9-Step Process)
 * Target Spreadsheet ID: 1wudFT2dl2Tvoe8tXGcrba4BW9idgZfF0FeJ-z2_bzvI
 *
 * Exact Bottom Tabs:
 * 1. Swati         (Swati Enterprise orders + Siona 9-step updates + Swati Retail Sales)
 * 2. Sudhi         (Sudhi Impex orders + Siona 9-step updates + Sudhi Retail Sales)
 * 3. Vilaano       (Vilaano orders + Siona 9-step updates + Vilaano E-Com + Vilaano Sales)
 * 4. Siona Plasto  (Siona team master view of all brand orders + 25kg Bag QR + Machine Roster)
 * 5. Sync_Snapshot (Full JSON backup for 2-way Pull across devices)
 */

const SPREADSHEET_ID = "1wudFT2dl2Tvoe8tXGcrba4BW9idgZfF0FeJ-z2_bzvI";

const PROCESS_HEADERS = [
  "Order ID",
  "Brand / Company",
  "Customer Name",
  "Priority",
  "Order Date",
  "Target Date",
  "Item Code",
  "Item Name",
  "Ordered Qty",
  "Unit",
  "Siona Stock Available",
  "Shortfall / Extra Needed",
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
  "4. QC-1 (After Shots)",
  "4. QC-1 Inspector",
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
  "Balance in Production",
  "9. Challan / LR No",
  "9. Vehicle No",
  "9. Driver",
  "Updated By (Siona / Brand)",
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

function priorityRank(p) {
  if (p === "Critical") return 0;
  if (p === "High") return 1;
  return 2;
}

function buildOrderProcessRows(orders, companyFilter, sionaStockMap) {
  const rows = [];
  const sortedOrders = [...(orders || [])].sort(
    (a, b) => priorityRank(a.priority) - priorityRank(b.priority)
  );
  sortedOrders.forEach((o) => {
    if (companyFilter && o.company !== companyFilter) return;
    (o.items || []).forEach((it) => {
      const ordQty = Number(it.orderedQty || 0);
      const availStock = sionaStockMap && sionaStockMap[it.code] !== undefined
        ? Number(sionaStockMap[it.code])
        : Number(it.sionaStockAtOrder || 0);
      const shortfall = Math.max(0, ordQty - availStock);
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
        o.customerName || "",
        o.priority || "Normal",
        o.orderDate || "",
        o.targetDate || "",
        it.code || "",
        it.name || "",
        ordQty,
        it.unit || "",
        availStock,
        shortfall,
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
        it.shotsQcStatus || "Pending",
        it.shotsQcInspector || "",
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
        Math.max(0, ordQty - Number(it.dispatchQty || 0)),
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
    if (idx > 0) currentRow += 1;

    sheet.getRange(currentRow, 1).setValue(sec.title).setFontWeight("bold").setFontSize(11);
    currentRow += 1;

    sheet.getRange(currentRow, 1, 1, sec.headers.length)
      .setValues([sec.headers])
      .setFontWeight("bold")
      .setBackground(headerColor);
    currentRow += 1;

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

    // 1. Swati Tab (exact sheet name: Swati)
    writeSectionedSheet(ss, "Swati", "#fef3c7", [
      {
        title: "SWATI ENTERPRISE — ORDERS TO SIONA & LIVE 9-STEP UPDATES",
        headers: PROCESS_HEADERS,
        rows: buildOrderProcessRows(state.orders, "Swati Enterprise", state.sionaStock),
      },
      {
        title: "SWATI ENTERPRISE — RETAIL & B2B SALES INVOICES",
        headers: salesHeaders,
        rows: salesRowsFor("Swati Enterprise"),
      },
    ]);

    // 2. Sudhi Tab (exact sheet name: Sudhi)
    writeSectionedSheet(ss, "Sudhi", "#d1fae5", [
      {
        title: "SUDHI IMPEX — ORDERS TO SIONA & LIVE 9-STEP UPDATES",
        headers: PROCESS_HEADERS,
        rows: buildOrderProcessRows(state.orders, "Sudhi Impex", state.sionaStock),
      },
      {
        title: "SUDHI IMPEX — RETAIL & B2B SALES INVOICES",
        headers: salesHeaders,
        rows: salesRowsFor("Sudhi Impex"),
      },
    ]);

    // 3. Vilaano Tab (exact sheet name: Vilaano)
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
        title: "VILAANO — ORDERS TO SIONA & LIVE 9-STEP UPDATES",
        headers: PROCESS_HEADERS,
        rows: buildOrderProcessRows(state.orders, "Vilaano", state.sionaStock),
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

    // 4. Siona Plasto Tab (Siona Team Master View across all brands)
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
        title: "SIONA PLASTO — ALL BRANDS 9-STEP FLOOR PRODUCTION QUEUE",
        headers: PROCESS_HEADERS,
        rows: buildOrderProcessRows(state.orders, null, state.sionaStock),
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

    // 5. Session_Logs Tab (All User & Floor Session Logs)
    const logHeaders = ["Timestamp", "User / Operator", "Company / Brand", "Module", "Action", "Details"];
    const logRows = (state.sessionLogs || []).map((l) => [
      l.timestamp || "", l.user || "", l.company || "", l.module || "", l.action || "", l.details || ""
    ]);
    writeSectionedSheet(ss, "Session_Logs", "#e2e8f0", [
      {
        title: "ERP HUB — SESSION & ACTIVITY AUDIT LOGS",
        headers: logHeaders,
        rows: logRows,
      },
    ]);

    // 6. Sync_Snapshot (Full JSON for 2-way Pull)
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
