/**
 * ══════════════════════════════════════════════════════════════
 *  INVENTORY MANAGEMENT SYSTEM — Google Apps Script
 *  Paste this entire file into Extensions → Apps Script in
 *  your Google Sheet, then deploy as a Web App.
 * ══════════════════════════════════════════════════════════════
 *
 *  SETUP STEPS:
 *  1. Open your Google Sheet → Extensions → Apps Script
 *  2. Delete any existing code and paste this file
 *  3. Save (Ctrl+S) → name the project "Inventory Script"
 *  4. Deploy → New Deployment
 *     - Type: Web App
 *     - Execute as: Me
 *     - Who has access: Anyone
 *  5. Authorize permissions when prompted
 *  6. Copy the Web App URL → paste into the QR Scanner app settings
 *
 *  TO DEBUG: After a failed scan, go to Apps Script editor →
 *  Executions (left sidebar) → click the latest run → read the log
 * ══════════════════════════════════════════════════════════════
 */

// ── Config ────────────────────────────────────────────────────────
const TXN_SHEET_NAME  = "Transactions";
const PROD_SHEET_NAME = "Products";
const PROD_COL_SKU    = 1;
const PROD_COL_STOCK  = 5;

// ── doPost: entry point for scanner submissions ───────────────────
function doPost(e) {
  try {
    console.log("=== doPost called ===");
    console.log("e.postData:", JSON.stringify(e.postData));
    console.log("e.parameter:", JSON.stringify(e.parameter));

    let data = null;

    // Method 1: e.parameter.data is already correctly parsed by Apps Script
    if (e.parameter && e.parameter.data) {
      console.log("Parsing via e.parameter.data");
      data = JSON.parse(e.parameter.data);

    // Method 2: raw body is form-encoded as "data=%7B...%7D" — decode manually
    } else if (e.postData && e.postData.contents) {
      const raw = e.postData.contents;
      console.log("e.parameter.data was empty. Raw body:", raw);

      if (raw.indexOf("data=") === 0) {
        // Strip "data=" prefix, then URL-decode the remainder
        const encoded = raw.substring(5);
        const decoded = decodeURIComponent(encoded);
        console.log("Manually decoded body:", decoded);
        data = JSON.parse(decoded);
      } else {
        // Body might just be raw JSON with no "data=" wrapper at all
        data = JSON.parse(raw);
      }

    } else {
      throw new Error("No data received in request.");
    }

    console.log("Parsed data:", JSON.stringify(data));
    const result = logTransaction(data);
    console.log("Success:", JSON.stringify(result));
    return buildResponse({ success: true, txnId: result.txnId, newStock: result.newStock });

  } catch (err) {
    console.error("doPost error:", err.message, err.stack);
    return buildResponse({ success: false, error: err.message });
  }
}

// ── doGet: health check + echo back query params for testing ──────
function doGet(e) {
  console.log("doGet called, params:", JSON.stringify(e.parameter));
  return buildResponse({ status: "ok", message: "Inventory API is running", received: e.parameter });
}

// ── buildResponse ─────────────────────────────────────────────────
function buildResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── logTransaction ────────────────────────────────────────────────
function logTransaction(data) {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const txnSheet  = ss.getSheetByName(TXN_SHEET_NAME);
  const prodSheet = ss.getSheetByName(PROD_SHEET_NAME);

  if (!txnSheet)  throw new Error("Tab '" + TXN_SHEET_NAME + "' not found. Check tab name matches exactly.");
  if (!prodSheet) throw new Error("Tab '" + PROD_SHEET_NAME + "' not found. Check tab name matches exactly.");

  const qty   = Math.max(1, parseInt(data.quantity) || 1);
  const type  = (data.type || "IN").toUpperCase();
  const delta = (type === "IN") ? qty : -qty;

  // Update stock in Products tab
  const prodData   = prodSheet.getDataRange().getValues();
  let newStock     = null;
  let productRow   = -1;
  let locationVal  = "";

  for (let i = 1; i < prodData.length; i++) {
    if (String(prodData[i][PROD_COL_SKU - 1]).trim() === String(data.sku).trim()) {
      productRow  = i + 1;
      locationVal = prodData[i][8] || "";
      const current = Number(prodData[i][PROD_COL_STOCK - 1]) || 0;
      newStock = Math.max(0, current + delta);
      prodSheet.getRange(productRow, PROD_COL_STOCK).setValue(newStock);
      console.log("Updated stock for", data.sku, ":", current, "→", newStock);
      break;
    }
  }

  if (productRow === -1) {
    console.warn("SKU not found in Products tab:", data.sku);
  }

  // Generate transaction ID
  const lastRow = txnSheet.getLastRow();
  const txnNum  = lastRow;  // row 2 = first data row = TXN-0002, etc.
  const txnId   = "TXN-" + String(txnNum).padStart(4, "0");

  // Append to Transactions tab
  const ts = data.timestamp ? new Date(data.timestamp) : new Date();
  txnSheet.appendRow([
    txnId,
    ts,
    data.sku       || "",
    data.product   || "",
    type,
    qty,
    data.user      || "Unknown",
    data.reference || "",
    locationVal,
    data.notes     || ""
  ]);

  // Colour the Type cell green (IN) or red (OUT)
  const newRowIndex = txnSheet.getLastRow();
  txnSheet.getRange(newRowIndex, 2).setNumberFormat("yyyy-mm-dd hh:mm");
  const typeCell = txnSheet.getRange(newRowIndex, 5);
  if (type === "IN") {
    typeCell.setBackground("#DCFCE7").setFontColor("#16A34A").setFontWeight("bold");
  } else {
    typeCell.setBackground("#FEE2E2").setFontColor("#DC2626").setFontWeight("bold");
  }

  // Low stock alert email
  if (newStock !== null && productRow > 0) {
    const minStock = Number(prodData[productRow - 2][5]) || 0;
    if (newStock <= minStock) {
      try {
        const email = Session.getActiveUser().getEmail();
        if (email) {
          MailApp.sendEmail({
            to: email,
            subject: "⚠️ Low Stock: " + data.product + " (" + data.sku + ")",
            body: data.product + " is down to " + newStock + " units (min: " + minStock + "). Please reorder.\n\n— Inventory System"
          });
        }
      } catch(mailErr) {
        console.warn("Email alert failed:", mailErr.message);
      }
    }
  }

  return { txnId, newStock };
}

// ── Manual: recalculate all stock from transaction history ────────
function recalculateAllStock() {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const txnSheet  = ss.getSheetByName(TXN_SHEET_NAME);
  const prodSheet = ss.getSheetByName(PROD_SHEET_NAME);
  const txns      = txnSheet.getDataRange().getValues();
  const prods     = prodSheet.getDataRange().getValues();

  const stockMap = {};
  for (let i = 2; i < txns.length; i++) {
    const sku  = String(txns[i][2]).trim();
    const type = String(txns[i][4]).trim().toUpperCase();
    const qty  = Number(txns[i][5]) || 0;
    if (!sku) continue;
    stockMap[sku] = (stockMap[sku] || 0) + (type === "IN" ? qty : -qty);
  }

  for (let i = 1; i < prods.length; i++) {
    const sku = String(prods[i][0]).trim();
    if (sku && stockMap[sku] !== undefined) {
      prodSheet.getRange(i + 1, PROD_COL_STOCK).setValue(Math.max(0, stockMap[sku]));
    }
  }
  SpreadsheetApp.getUi().alert("✅ Stock recalculated from all transactions.");
}

// ── Custom menu ───────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("📦 Inventory")
    .addItem("Recalculate All Stock", "recalculateAllStock")
    .addSeparator()
    .addItem("Show Web App URL", "showWebAppUrl")
    .addToUi();
}

function showWebAppUrl() {
  const url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().alert("Web App URL",
    url || "Not deployed yet. Go to Deploy → New deployment.",
    SpreadsheetApp.getUi().ButtonSet.OK);
}
