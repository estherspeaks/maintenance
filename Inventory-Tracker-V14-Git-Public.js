// ============================================================
//  INVENTORY TRACKING PILOT — Deployment 2 (v3)
//  Changes from v2:
//    1. Light theme — warm off-white #fafaf7 on all pages
//    2. Zero stock shows "Out of Stock" page, not error page
//    3. Dropdown values use underscores (no spaces / no %20)
//    4. QR codes: generate new codes pointing to new deploy URL
//       Format: https://script.google.com/.../exec?item=ITEM_ID
// ============================================================
 
const SHEET_NAME    = "Inventory";
const LOG_SHEET     = "ScanLog";
const ID_COL        = 1;  // A — Item ID
const NAME_COL      = 2;  // B — Item Name
const STOCK_COL     = 3;  // C — Stock
const THRESHOLD_COL = 4;  // D — Reorder Threshold
const IMAGE_COL     = 5;  // E — Image URL (optional)
const NOTIFY_EMAIL  = "email.com";
 
// ── Staff List ────────────────────────────────────────────
// Values use underscores so they appear cleanly in URLs
const STAFF_LIST = [
  { label: "Staff Name 01",       value: "Staff _Name_01" },
  { label: "Staff Name 02",       value: "Staff _Name_02 },
  { label: "Staff Name 03",         value: "Staff _Name_03},
  { label: "Staff Name 04",         value: "Staff _Name_04 },
  { label: "Staff Name 05",       value: "Staff _Name_05 },
  { label: "Staff Name 06",value: "Staff _Name_06 },
  { label: "Staff Name 07",          value: "Staff _Name_07 },
  { label: "Staff Name 08",        value: "Staff _Name_08 },
  { label: "Staff Name 09",          value: "Staff _Name_09 },
  { label: "Staff Name 10",      value: "Staff _Name_10 }
  // ← Add more staff here in the same { label, value } format
];
 
// ── MCST / Property List ──────────────────────────────────
const MCST_LIST = [
  { label: "South Tower",    value: "South_Tower" },
  { label: "Shopping Centre",     value: "MCST" },
  { label: "North Tower",   value: "North_Tower" }
];
 
// ── Level List ────────────────────────────────────────────
const LEVEL_LIST = [
  "Level_01","Level_02","Level_03","Level_04","Level_05",
  "Level_06","Level_07","Level_08","Level_09","Level_10",
  "Level_11","Level_12","Level_13","Level_14","Level_15",
  "Level_16","Level_17","Level_18","Level_19","Level_20",
  "Level_21","Level_22"
];
 
// ── Room / Area List ──────────────────────────────────────
// All spaces replaced with underscores for clean URLs
const ROOM_LIST = [
  "Lobby",
  "Studio_1",
  "Studio_2",
  "Dining",
  "Lounge",
  "Bar",
  "Service_Area_1",
  "Service_Area_2",
  "Pool-01",
  "Pool-02",
  "Room_01","Room_02","Room_03","Room_04","Room_05",
  "Room_06","Room_07","Room_08","Room_09","Room_10",
  "Room_11","Room_12","Room_13","Room_14","Room_15",
  "Room_16","Room_17","Room_18","Room_19","Room_20",
  "Room_21","Room_22","Room_23"
];
 
// ============================================================
//  doGet — single entry point
//    no stage  → show allocation form
//    stage=log → deduct stock, log, show result
// ============================================================
function doGet(e) {
  const p     = e.parameter;
  const stage = p.stage || "";
  if (stage === "log") return handleLog(p);
  return handleForm(p);
}
 
// ============================================================
//  handleForm — look up item, show allocation form
// ============================================================
function handleForm(p) {
  const itemId = p.item;
  if (!itemId) return HtmlService.createHtmlOutput(errorPage("No item ID provided."));
 
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data  = sheet.getDataRange().getValues();
 
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][ID_COL - 1]) === String(itemId)) {
      const itemName  = data[i][NAME_COL - 1];
      const stock     = data[i][STOCK_COL - 1];
      const threshold = data[i][THRESHOLD_COL - 1];
      const imageUrl  = data[i][IMAGE_COL - 1] || "";
 
      // ── OUT OF STOCK — dedicated page, not generic error ──
      if (stock <= 0) {
        return HtmlService.createHtmlOutput(outOfStockPage(itemName));
      }
 
      const scriptUrl = ScriptApp.getService().getUrl();
      return HtmlService
        .createHtmlOutput(confirmPage(scriptUrl, itemId, itemName, stock, threshold, imageUrl))
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
  }
 
  return HtmlService.createHtmlOutput(errorPage(`Item ID "${itemId}" not found.`));
}
 
// ============================================================
//  handleLog — deduct stock, write ScanLog, show result
// ============================================================
function handleLog(p) {
  const itemId = p.item;
  const staff  = p.staff;
  const mcst   = p.mcst;
  const level  = p.level;
  const room   = p.room;
 
  if (!itemId || !staff || !mcst || !level || !room) {
    return HtmlService.createHtmlOutput(
      errorPage("Incomplete submission — please go back and fill all fields.")
    );
  }
 
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data  = sheet.getDataRange().getValues();
 
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][ID_COL - 1]) === String(itemId)) {
      const itemName  = data[i][NAME_COL - 1];
      const stock     = data[i][STOCK_COL - 1];
      const threshold = data[i][THRESHOLD_COL - 1];
 
      if (stock <= 0) return HtmlService.createHtmlOutput(outOfStockPage(itemName));
 
      const newStock = stock - 1;
      sheet.getRange(i + 1, STOCK_COL).setValue(newStock);
      logScan(itemId, itemName, staff, mcst, level, room, newStock);
 
      if (newStock < threshold && stock >= threshold) sendLowStockAlert(itemName, newStock);
 
      // Decode underscores back to spaces for display only
      const display = (v) => v.replace(/_/g, " ");
      return HtmlService
        .createHtmlOutput(successPage(
          itemName, newStock, threshold,
          display(staff), display(mcst), display(level), display(room)
        ))
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
  }
 
  return HtmlService.createHtmlOutput(errorPage(`Item ID "${itemId}" not found.`));
}
 
// ============================================================
//  logScan — append to ScanLog (auto-created if missing)
// ============================================================
function logScan(itemId, itemName, staff, mcst, level, room, newStock) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName(LOG_SHEET);
  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_SHEET);
    logSheet.appendRow([
      "Timestamp","Item ID","Item Name","Staff",
      "MCST / Property","Level","Room / Area","Stock After Scan"
    ]);
    logSheet.getRange(1,1,1,8).setFontWeight("bold");
  }
  // Store with spaces for readability in the sheet
  logSheet.appendRow([
    new Date(), itemId, itemName,
    staff.replace(/_/g," "),
    mcst.replace(/_/g," "),
    level.replace(/_/g," "),
    room.replace(/_/g," "),
    newStock
  ]);
}
 
// ============================================================
//  sendLowStockAlert
// ============================================================
function sendLowStockAlert(itemName, currentStock) {
  MailApp.sendEmail(
    NOTIFY_EMAIL,
    `⚠️ Low Stock Alert: ${itemName}`,
    `This is an automated alert from your inventory system.\n\n` +
    `"${itemName}" has dropped to ${currentStock} units — below the minimum threshold.\n\n` +
    `Please initiate a reorder.`
  );
}
 
// ============================================================
//  HTML: Allocation / Confirmation Form  (light theme)
// ============================================================
function confirmPage(scriptUrl, itemId, itemName, stock, threshold, imageUrl) {
  const isLow = (stock - 1) < threshold;
 
  // Build <option> tags — label shown to user, value is underscore-safe
  const optsLV = (list) => list.map(item =>
    typeof item === "object"
      ? `<option value="${item.value}">${item.label}</option>`
      : `<option value="${item}">${item.replace(/_/g," ")}</option>`
  ).join("\n");
 
  const imgHtml = imageUrl
    ? `<img src="${imageUrl}" alt="${itemName}" class="item-img">`
    : `<div class="img-placeholder">📦</div>`;
 
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Log Item Usage</title>
  <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600&family=DM+Mono:wght@500&display=swap" rel="stylesheet">
  <style>
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
    :root {
      --bg:      #fafaf7;
      --card:    #ffffff;
      --border:  #e2e4e0;
      --accent:  #2563eb;
      --accent2: #7c3aed;
      --text:    #1a1c18;
      --muted:   #6b7280;
      --warn:    #d97706;
      --inp:     #f4f4f1;
      --shadow:  rgba(0,0,0,0.08);
    }
    body {
      font-family: 'DM Sans', sans-serif;
      background: var(--bg); color: var(--text);
      min-height: 100vh; display: flex;
      align-items: flex-start; justify-content: center;
      padding: 24px 16px 48px;
    }
    .card {
      background: var(--card); border: 1px solid var(--border);
      border-radius: 20px; width: 100%; max-width: 440px;
      overflow: hidden; box-shadow: 0 8px 32px var(--shadow);
      animation: up 0.3s cubic-bezier(0.16,1,0.3,1);
    }
    @keyframes up {
      from { opacity:0; transform:translateY(16px); }
      to   { opacity:1; transform:translateY(0); }
    }
    .card-header {
      padding: 16px 20px;
      display: flex; align-items: center; justify-content: space-between;
      border-bottom: 1px solid var(--border);
      background: var(--inp);
    }
    .scan-badge {
      font-family: 'DM Mono', monospace; font-size: 11px;
      font-weight: 500; letter-spacing: 0.08em; text-transform: uppercase;
      color: var(--accent); background: rgba(37,99,235,0.08);
      border: 1px solid rgba(37,99,235,0.2); border-radius: 20px; padding: 4px 12px;
    }
    .close-btn {
      width: 30px; height: 30px; border-radius: 50%;
      border: 1px solid var(--border); background: var(--card);
      color: var(--muted); font-size: 20px; cursor: pointer;
      display: flex; align-items: center; justify-content: center;
      transition: all 0.2s; line-height: 1;
    }
    .close-btn:hover { background: var(--inp); color: var(--text); }
 
    .item-section {
      padding: 18px 20px; display: flex; gap: 14px; align-items: center;
      border-bottom: 1px solid var(--border);
    }
    .item-img {
      width: 68px; height: 68px; object-fit: cover;
      border-radius: 10px; border: 1px solid var(--border); flex-shrink: 0;
    }
    .img-placeholder {
      width: 68px; height: 68px; border-radius: 10px;
      border: 1px dashed var(--border); background: var(--inp);
      display: flex; align-items: center; justify-content: center;
      font-size: 26px; flex-shrink: 0;
    }
    .item-name { font-size: 1.05em; font-weight: 600; margin-bottom: 5px; color: var(--text); }
    .stock-row { display: flex; align-items: center; gap: 8px; }
    .stock-val { font-size: 0.82em; color: var(--muted); }
    .stock-val strong { color: var(--text); }
    .low-tag {
      font-size: 0.72em; font-weight: 600; color: var(--warn);
      background: rgba(217,119,6,0.08); border: 1px solid rgba(217,119,6,0.2);
      border-radius: 20px; padding: 2px 8px;
    }
 
    .form-section { padding: 18px 20px 22px; }
    .field { margin-bottom: 13px; }
    .field label {
      display: block; font-size: 0.75em; font-weight: 600;
      letter-spacing: 0.07em; text-transform: uppercase;
      color: var(--muted); margin-bottom: 6px;
    }
    .field select {
      width: 100%; padding: 10px 36px 10px 13px;
      background: var(--inp); border: 1px solid var(--border);
      border-radius: 10px; color: var(--text);
      font-family: 'DM Sans', sans-serif; font-size: 0.91em;
      appearance: none; cursor: pointer; transition: border-color 0.2s;
      background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath fill='%236b7280' d='M6 8L0 0h12z'/%3E%3C/svg%3E");
      background-repeat: no-repeat; background-position: right 13px center;
    }
    .field select:focus { outline: none; border-color: var(--accent); }
 
    .divider { height: 1px; background: var(--border); margin: 16px 0; }
    .btn-row { display: flex; gap: 10px; }
    .btn {
      flex: 1; padding: 12px; border-radius: 12px; border: none;
      font-family: 'DM Sans', sans-serif; font-size: 0.93em;
      font-weight: 600; cursor: pointer; transition: all 0.2s;
    }
    .btn-cancel {
      background: var(--inp); border: 1px solid var(--border); color: var(--muted);
    }
    .btn-cancel:hover { color: var(--text); border-color: var(--muted); }
    .btn-save {
      background: linear-gradient(135deg, var(--accent), var(--accent2));
      color: #fff; box-shadow: 0 4px 14px rgba(37,99,235,0.25);
    }
    .btn-save:hover { transform: translateY(-1px); box-shadow: 0 6px 20px rgba(37,99,235,0.35); }
    .btn-save:active { transform: translateY(0); }
  </style>
</head>
<body>
<div class="card">
  <div class="card-header">
    <span class="scan-badge">📷 Item Scanned</span>
    <button class="close-btn" onclick="window.close()" title="Close">×</button>
  </div>
  <div class="item-section">
    ${imgHtml}
    <div>
      <div class="item-name">${itemName}</div>
      <div class="stock-row">
        <span class="stock-val">Stock: <strong>${stock}</strong></span>
        ${isLow ? '<span class="low-tag">⚠ Low</span>' : ''}
      </div>
    </div>
  </div>
  <div class="form-section">
    <form id="scanForm" method="get" action="${scriptUrl}">
      <input type="hidden" name="stage" value="log">
      <input type="hidden" name="item"  value="${itemId}">
 
      <div class="field">
        <label>Staff Member</label>
        <select name="staff" required>
          <option value="" disabled selected>Select staff name…</option>
          ${optsLV(STAFF_LIST)}
        </select>
      </div>
      <div class="field">
        <label>MCST / Property</label>
        <select name="mcst" required>
          <option value="" disabled selected>Select property…</option>
          ${optsLV(MCST_LIST)}
        </select>
      </div>
      <div class="field">
        <label>Level</label>
        <select name="level" required>
          <option value="" disabled selected>Select level…</option>
          ${optsLV(LEVEL_LIST)}
        </select>
      </div>
      <div class="field">
        <label>Room / Area</label>
        <select name="room" required>
          <option value="" disabled selected>Select room or area…</option>
          ${optsLV(ROOM_LIST)}
        </select>
      </div>
 
      <div class="divider"></div>
      <div class="btn-row">
        <button type="button" class="btn btn-cancel" onclick="window.close()">Cancel</button>
        <button type="submit" class="btn btn-save" id="saveBtn">Save &amp; Log ✓</button>
      </div>
    </form>
  </div>
</div>
<script>
  document.getElementById('scanForm').addEventListener('submit', function(ev) {
    const selects = this.querySelectorAll('select[required]');
    for (const s of selects) {
      if (!s.value) { s.focus(); ev.preventDefault(); return; }
    }
    const btn = document.getElementById('saveBtn');
    btn.textContent = 'Saving…';
    btn.style.opacity = '0.6';
    btn.style.pointerEvents = 'none';
  });
</script>
</body>
</html>`;
}
 
// ============================================================
//  HTML: Success Page  (light theme)
// ============================================================
function successPage(itemName, newStock, threshold, staff, mcst, level, room) {
  const isLow = newStock < threshold;
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Logged</title>
  <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600&family=DM+Mono:wght@500&display=swap" rel="stylesheet">
  <style>
    *, *::before, *::after { box-sizing:border-box; margin:0; padding:0; }
    :root {
      --bg:#fafaf7; --card:#ffffff; --border:#e2e4e0;
      --success:#16a34a; --warn:#d97706; --text:#1a1c18; --muted:#6b7280;
    }
    body {
      font-family:'DM Sans',sans-serif; background:var(--bg); color:var(--text);
      min-height:100vh; display:flex; align-items:center;
      justify-content:center; padding:24px;
    }
    .card {
      background:var(--card); border:1px solid var(--border);
      border-radius:20px; width:100%; max-width:400px; padding:36px 28px;
      text-align:center; box-shadow:0 8px 32px rgba(0,0,0,0.08);
      animation:pop 0.35s cubic-bezier(0.16,1,0.3,1);
    }
    @keyframes pop { from{opacity:0;transform:scale(0.94);} to{opacity:1;transform:scale(1);} }
    .icon {
      width:60px; height:60px; border-radius:50%; margin:0 auto 14px;
      background:rgba(22,163,74,0.1); border:1px solid rgba(22,163,74,0.25);
      display:flex; align-items:center; justify-content:center; font-size:26px;
    }
    h1 { font-size:1.45em; font-weight:600; color:var(--success); margin-bottom:3px; }
    .item-name { font-size:1em; color:var(--muted); margin-bottom:22px; }
    .stock-big {
      font-family:'DM Mono',monospace; font-size:3.4em; font-weight:500; line-height:1;
      color:${isLow ? 'var(--warn)' : 'var(--text)'};
    }
    .stock-label { font-size:0.82em; color:var(--muted); margin-top:4px; margin-bottom:20px; }
    .detail-box {
      background:#f9fafb; border:1px solid var(--border);
      border-radius:12px; padding:12px 15px; text-align:left; margin-bottom:14px;
    }
    .dr {
      display:flex; justify-content:space-between; align-items:flex-start;
      font-size:0.84em; padding:5px 0; border-bottom:1px solid var(--border);
    }
    .dr:last-child { border-bottom:none; }
    .dk { color:var(--muted); min-width:72px; flex-shrink:0; }
    .dv { color:var(--text); text-align:right; font-weight:500; word-break:break-word; padding-left:8px; }
    .low-alert {
      background:rgba(217,119,6,0.07); border:1px solid rgba(217,119,6,0.2);
      border-radius:10px; padding:10px 14px;
      font-size:0.83em; color:var(--warn); font-weight:500;
    }
  </style>
</head>
<body>
<div class="card">
  <div class="icon">✓</div>
  <h1>Logged</h1>
  <div class="item-name">${itemName}</div>
  <div class="stock-big">${newStock}</div>
  <div class="stock-label">units remaining</div>
  <div class="detail-box">
    <div class="dr"><span class="dk">Staff</span><span class="dv">${staff}</span></div>
    <div class="dr"><span class="dk">Property</span><span class="dv">${mcst}</span></div>
    <div class="dr"><span class="dk">Level</span><span class="dv">${level}</span></div>
    <div class="dr"><span class="dk">Room</span><span class="dv">${room}</span></div>
  </div>
  ${isLow ? `<div class="low-alert">⚠️ Stock below minimum threshold — restocking alert sent.</div>` : ''}
</div>
</body>
</html>`;
}
 
// ============================================================
//  HTML: Out of Stock Page  (replaces generic error for zero stock)
// ============================================================
function outOfStockPage(itemName) {
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Out of Stock</title>
  <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600&family=DM+Mono:wght@500&display=swap" rel="stylesheet">
  <style>
    *, *::before, *::after { box-sizing:border-box; margin:0; padding:0; }
    body {
      font-family:'DM Sans',sans-serif; background:#fafaf7; color:#1a1c18;
      min-height:100vh; display:flex; align-items:center;
      justify-content:center; padding:24px;
    }
    .card {
      background:#fff; border:1px solid #e2e4e0; border-radius:20px;
      max-width:400px; width:100%; padding:40px 28px; text-align:center;
      box-shadow:0 8px 32px rgba(0,0,0,0.08);
      animation:pop 0.35s cubic-bezier(0.16,1,0.3,1);
    }
    @keyframes pop { from{opacity:0;transform:scale(0.94);} to{opacity:1;transform:scale(1);} }
    .icon {
      width:72px; height:72px; border-radius:50%; margin:0 auto 18px;
      background:#fef3c7; border:1px solid #fcd34d;
      display:flex; align-items:center; justify-content:center; font-size:32px;
    }
    h1 { font-size:1.5em; font-weight:700; color:#b45309; margin-bottom:8px; }
    .item { font-size:1.1em; font-weight:600; color:#1a1c18; margin-bottom:12px; }
    .msg {
      font-size:0.93em; color:#6b7280; line-height:1.65; margin-bottom:24px;
    }
    .reorder-badge {
      display:inline-flex; align-items:center; gap:8px;
      background:#fef9c3; border:1px solid #fde68a;
      border-radius:12px; padding:10px 18px;
      font-size:0.88em; font-weight:600; color:#92400e;
    }
  </style>
</head>
<body>
<div class="card">
  <div class="icon">📦</div>
  <h1>Out of Stock</h1>
  <div class="item">${itemName}</div>
  <p class="msg">
    This item has reached zero units.<br>
    Restock is required before it can be logged again.
  </p>
  <div class="reorder-badge">🔔 Please Re-Order This Item</div>
</div>
</body>
</html>`;
}
 
// ============================================================
//  HTML: Generic Error Page  (light theme)
// ============================================================
function errorPage(message) {
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Error</title>
  <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;600&display=swap" rel="stylesheet">
  <style>
    body {
      font-family:'DM Sans',sans-serif; background:#fafaf7; color:#1a1c18;
      display:flex; align-items:center; justify-content:center;
      min-height:100vh; padding:24px;
    }
    .card {
      background:#fff; border:1px solid #e2e4e0; border-radius:20px;
      max-width:400px; width:100%; padding:36px 28px; text-align:center;
      box-shadow:0 8px 32px rgba(0,0,0,0.08);
    }
    .icon { font-size:36px; margin-bottom:14px; }
    h1 { color:#dc2626; font-size:1.35em; margin-bottom:10px; }
    p  { color:#6b7280; font-size:0.93em; line-height:1.6; }
  </style>
</head>
<body>
<div class="card">
  <div class="icon">⚠️</div>
  <h1>Something went wrong</h1>
  <p>${message}</p>
</div>
</body>
</html>`;
}
 
