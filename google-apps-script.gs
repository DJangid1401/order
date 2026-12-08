/**
 * ERP Hub — Google Sheets 2-Way Sync Script
 * Target Spreadsheet ID: 1wudFT2dl2Tvoe8tXGcrba4BW9idgZfF0FeJ-z2_bzvI
 *
 * Setup:
 * 1. Open your Google Sheet -> Extensions -> Apps Script
 * 2. Paste this entire code and Save
 * 3. Click Deploy -> New deployment -> Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web App URL and paste it in ERP Hub -> "Google Sheet" button
 */

const SPREADSHEET_ID = "1wudFT2dl2Tvoe8tXGcrba4BW9idgZfF0FeJ-z2_bzvI";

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

function writeTable(ss, sheetName, headers, rows) {
  const sheet = getOrCreateSheet(ss, sheetName);
  sheet.clearContents();
  const data = [headers, ...rows];
  sheet.getRange(1, 1, data.length, headers.length).setValues(data);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#eef2ff");
  sheet.setFrozenRows(1);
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

    // 1. Save full JSON snapshot for 2-way Pull across devices
    const snapSheet = getOrCreateSheet(ss, "Sync_Snapshot");
    snapSheet.clearContents();
    snapSheet.getRange(1, 1, 2, 2).setValues([
      ["StateJSON", "LastSyncedAt"],
      [JSON.stringify(state), now],
    ]);

    // 2. Orders sheet
    const orderRows = [];
    (state.orders || []).forEach((o) => {
      (o.items || []).forEach((it) => {
        const totPow = Number(it.q1 || 0) + Number(it.q2 || 0) + Number(it.q3 || 0);
        orderRows.push([
          o.id,
          o.company,
          o.orderDate || "",
          o.targetDate || "",
          it.code,
          it.name,
          it.orderedQty,
          it.unit,
          it.status,
          it.machine || "",
          it.operator || "",
          Number(it.q1 || 0),
          Number(it.q2 || 0),
          Number(it.q3 || 0),
          totPow,
          Number(it.returnPcsKg || 0),
          it.qcStatus || "",
          Number(it.dispatchQty || 0),
          it.challan || "",
          it.updatedBy || "",
          it.updatedAt || "",
        ]);
      });
    });
    writeTable(
      ss,
      "Orders",
      [
        "Order ID", "Company", "Order Date", "Target Date", "Item Code", "Item Name",
        "Ordered Qty", "Unit", "Status", "Machine", "Operator",
        "Q1 (kg)", "Q2 (kg)", "Q3 (kg)", "Total Powder (kg)",
        "Return Pcs (kg)", "QC Status", "Dispatch Qty", "Challan", "Updated By", "Updated At"
      ],
      orderRows
    );

    // 3. 25kg Bags sheet
    const bagRows = (state.bags || []).map((b) => [
      b.qr,
      b.quality,
      b.initialKg,
      b.remainingKg,
      b.status,
      b.vendor,
      b.date,
    ]);
    writeTable(
      ss,
      "Bags_25kg",
      ["QR Code", "Quality", "Initial (kg)", "Remaining (kg)", "Status", "Vendor", "Date"],
      bagRows
    );

    // 4. Vilaano E-Commerce sheet
    const ecomRows = (state.ecommerceOrders || []).map((eo) => [
      eo.ecomId,
      eo.channel,
      eo.date,
      eo.customer,
      eo.sku,
      eo.itemName,
      eo.qtyPcs,
      eo.amount,
      eo.payment,
      eo.courier,
      eo.awb,
      eo.status,
      eo.linkedProdOrder || "",
      eo.updatedAt || "",
    ]);
    writeTable(
      ss,
      "Ecommerce",
      [
        "E-Com Order ID", "Channel", "Date", "Customer", "SKU", "Item Name",
        "Qty (Pcs)", "Amount (INR)", "Payment", "Courier", "AWB", "Status", "Linked Prod Order", "Updated At"
      ],
      ecomRows
    );

    // 5. Retail Sales sheet
    const saleRows = (state.retailSales || []).map((s) => [
      s.inv,
      s.company,
      s.customer,
      s.item,
      s.qty,
      s.rate,
      s.total,
      s.date,
    ]);
    writeTable(
      ss,
      "Retail_Sales",
      ["Invoice #", "Company", "Customer", "Item", "Qty", "Rate", "Total (Incl. GST)", "Date"],
      saleRows
    );

    return ContentService.createTextOutput(
      JSON.stringify({ ok: true, syncedAt: now })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, error: String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}
