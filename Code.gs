/**
 * ═══════════════════════════════════════════════════════════
 * JAINCO BUILDCON PVT LTD — MRF Management System
 * Google Apps Script Backend (Code.gs)
 * ═══════════════════════════════════════════════════════════
 *
 * This script serves as the backend for the MRF Management
 * System. Deploy as a Web App and paste the URL into the
 * HTML frontend's Settings page.
 *
 * SHEETS REQUIRED:
 *   MRF_Master, Stock_Local, Stock_Central, Contractors,
 *   Sites, Users, Config, EmailLog
 *
 * Run setupDummyData() once to populate all sheets.
 * ═══════════════════════════════════════════════════════════
 */

// ─── CONFIGURATION ───────────────────────────────────
const SS_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
const COMPANY_NAME = 'Jainco Buildcon Pvt Ltd';
const ADMIN_EMAIL = 'admin@jainco.com'; // Change to real email

// ─── WEB APP ENTRY POINTS ────────────────────────────

/**
 * Handles GET requests — used for data fetching and approval links
 */
function doGet(e) {
  const action = e.parameter.action || '';
  let result;

  try {
    switch (action) {
      case 'getMRFList':
        result = getMRFList(e.parameter);
        break;
      case 'getStock':
        result = getStock(e.parameter);
        break;
      case 'getContractors':
        result = getContractors();
        break;
      case 'getSites':
        result = getSites(e.parameter);
        break;
      case 'getUsers':
        result = getUsers();
        break;
      case 'approvalLink':
        result = handleApprovalLink(e.parameter);
        return HtmlService.createHtmlOutput(result);
      default:
        result = { success: false, error: 'Unknown action: ' + action };
    }
  } catch (err) {
    result = { success: false, error: err.toString() };
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Handles POST requests — used for data submission and updates
 */
function doPost(e) {
  let result;

  try {
    const data = JSON.parse(e.postData.contents);
    const action = e.parameter.action || data.action || '';

    switch (action) {
      case 'submitMRF':
        result = submitMRF(data);
        break;
      case 'approveMRF':
        result = approveMRF(data);
        break;
      case 'rejectMRF':
        result = rejectMRF(data);
        break;
      case 'dispatchMRF':
        result = dispatchMRF(data);
        break;
      default:
        result = { success: false, error: 'Unknown POST action: ' + action };
    }
  } catch (err) {
    result = { success: false, error: err.toString() };
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── MRF OPERATIONS ──────────────────────────────────

/**
 * Get list of MRFs, optionally filtered by location or status
 */
function getMRFList(params) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('MRF_Master');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);

  let mrfs = rows.map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    // Parse items JSON
    if (obj.Items) {
      try { obj.items = JSON.parse(obj.Items); } catch(e) { obj.items = []; }
    }
    return obj;
  });

  // Filter by location if provided
  if (params.location) {
    mrfs = mrfs.filter(m => m.Location === params.location);
  }
  // Filter by status if provided
  if (params.status) {
    mrfs = mrfs.filter(m => m.Status === params.status);
  }

  return { success: true, data: mrfs };
}

/**
 * Submit a new MRF
 */
function submitMRF(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('MRF_Master');

  // Generate MRF Number
  const today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyyMMdd');
  const lastRow = sheet.getLastRow();
  const counter = lastRow; // Simple counter
  const mrfNo = 'MRF-' + today + '-' + ('0000' + counter).slice(-4);

  // Append to MRF_Master
  sheet.appendRow([
    mrfNo,
    data.contractor || '',
    data.site || '',
    data.location || '',
    JSON.stringify(data.items || []),
    data.priority || 'Normal',
    data.date || Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd'),
    data.deliveryDate || '',
    data.requestedBy || '',
    data.mobile || '',
    'Pending',
    data.remarks || '',
    '', // Reject Reason
    new Date() // Timestamp
  ]);

  // Create a sub-sheet for this MRF
  createMRFSubSheet(ss, mrfNo, data);

  // Send email notification
  sendMRFEmail(mrfNo, data);

  return { success: true, mrfNo: mrfNo };
}

/**
 * Create a sub-sheet tab for each MRF with full details
 */
function createMRFSubSheet(ss, mrfNo, data) {
  try {
    const subSheet = ss.insertSheet(mrfNo);
    subSheet.appendRow(['MRF Number', mrfNo]);
    subSheet.appendRow(['Contractor', data.contractor]);
    subSheet.appendRow(['Site', data.site]);
    subSheet.appendRow(['Location', data.location]);
    subSheet.appendRow(['Requested By', data.requestedBy]);
    subSheet.appendRow(['Mobile', data.mobile]);
    subSheet.appendRow(['Date', data.date]);
    subSheet.appendRow(['Delivery Date', data.deliveryDate]);
    subSheet.appendRow(['Priority', data.priority]);
    subSheet.appendRow(['Status', 'Pending']);
    subSheet.appendRow(['Remarks', data.remarks]);
    subSheet.appendRow([]);
    subSheet.appendRow(['Item Name', 'Quantity', 'Source']);
    if (data.items) {
      data.items.forEach(item => {
        subSheet.appendRow([item.name, item.qty, item.source]);
      });
    }
    // Format header column
    subSheet.getRange('A1:A11').setFontWeight('bold');
    subSheet.setColumnWidth(1, 150);
    subSheet.setColumnWidth(2, 250);
  } catch (e) {
    Logger.log('Error creating sub-sheet: ' + e);
  }
}

/**
 * Approve an MRF
 */
function approveMRF(data) {
  return updateMRFStatus(data.mrfNo, 'Approved');
}

/**
 * Reject an MRF with reason
 */
function rejectMRF(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('MRF_Master');
  const dataRange = sheet.getDataRange().getValues();
  const headers = dataRange[0];
  const mrfCol = headers.indexOf('MRF_No');
  const statusCol = headers.indexOf('Status');
  const rejectCol = headers.indexOf('Reject_Reason');

  for (let i = 1; i < dataRange.length; i++) {
    if (dataRange[i][mrfCol] === data.mrfNo) {
      sheet.getRange(i + 1, statusCol + 1).setValue('Rejected');
      if (rejectCol >= 0) {
        sheet.getRange(i + 1, rejectCol + 1).setValue(data.reason || '');
      }
      return { success: true, message: data.mrfNo + ' rejected' };
    }
  }
  return { success: false, error: 'MRF not found' };
}

/**
 * Dispatch an MRF
 */
function dispatchMRF(data) {
  const result = updateMRFStatus(data.mrfNo, 'Dispatched');
  if (result.success) {
    // Send dispatch notification email
    sendDispatchEmail(data);
  }
  return result;
}

/**
 * Helper: update MRF status in MRF_Master sheet
 */
function updateMRFStatus(mrfNo, newStatus) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('MRF_Master');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const mrfCol = headers.indexOf('MRF_No');
  const statusCol = headers.indexOf('Status');

  for (let i = 1; i < data.length; i++) {
    if (data[i][mrfCol] === mrfNo) {
      sheet.getRange(i + 1, statusCol + 1).setValue(newStatus);
      return { success: true, message: mrfNo + ' → ' + newStatus };
    }
  }
  return { success: false, error: 'MRF not found: ' + mrfNo };
}

// ─── STOCK OPERATIONS ────────────────────────────────

/**
 * Get stock data, optionally filtered by location
 */
function getStock(params) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const localSheet = ss.getSheetByName('Stock_Local');
  const centralSheet = ss.getSheetByName('Stock_Central');

  const localData = sheetToObjects(localSheet);
  const centralData = sheetToObjects(centralSheet);

  // Merge local and central stock
  const merged = localData.map(item => {
    const centralItem = centralData.find(c => c.Item_Name === item.Item_Name) || {};
    return {
      name: item.Item_Name,
      category: item.Category,
      localStock: parseInt(item[params.location || 'Location_A'] || 0),
      centralStock: parseInt(centralItem.Stock || 0),
      unit: item.Unit,
      updated: item.Last_Updated
    };
  });

  return { success: true, data: merged };
}

// ─── LOOKUP DATA ─────────────────────────────────────

function getContractors() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Contractors');
  const data = sheetToObjects(sheet);
  return { success: true, data: data.map(d => d.Name) };
}

function getSites(params) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sites');
  let data = sheetToObjects(sheet);
  if (params && params.location) {
    data = data.filter(s => s.Location === params.location);
  }
  return { success: true, data: data };
}

function getUsers() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const data = sheetToObjects(sheet);
  // Remove passwords from response
  data.forEach(u => delete u.Password);
  return { success: true, data: data };
}

// ─── EMAIL FUNCTIONS ─────────────────────────────────

/**
 * Send styled HTML email on MRF submission with approval link
 */
function sendMRFEmail(mrfNo, mrfData) {
  try {
    const config = getConfig();
    const recipientEmails = config.NotifyEmails || ADMIN_EMAIL;
    const webAppUrl = ScriptApp.getService().getUrl();
    const approvalLink = webAppUrl + '?action=approvalLink&mrfNo=' + mrfNo + '&decision=approve';

    const itemsHtml = (mrfData.items || []).map(item =>
      '<tr><td style="padding:8px;border:1px solid #ddd;">' + item.name +
      '</td><td style="padding:8px;border:1px solid #ddd;text-align:center;">' + item.qty +
      '</td><td style="padding:8px;border:1px solid #ddd;text-align:center;">' + item.source + '</td></tr>'
    ).join('');

    const priorityColor = mrfData.priority === 'Urgent' ? '#ef5350' :
                          mrfData.priority === 'Normal' ? '#ffa726' : '#66bb6a';

    const htmlBody = `
      <div style="font-family:Arial,sans-serif;max-width:650px;margin:0 auto;">
        <div style="background:linear-gradient(135deg,#1a1a2e,#16213e);padding:24px;text-align:center;border-radius:12px 12px 0 0;">
          <h1 style="color:#4fc3f7;margin:0;font-size:22px;">🏗️ ${COMPANY_NAME}</h1>
          <p style="color:#a0a0b8;margin:4px 0 0;">Material Requisition Form</p>
        </div>
        <div style="padding:24px;background:#ffffff;border:1px solid #e0e0e0;">
          <h2 style="color:#333;margin-top:0;">New MRF Submitted: ${mrfNo}</h2>
          <table style="width:100%;border-collapse:collapse;margin-bottom:16px;">
            <tr><td style="padding:6px 0;font-weight:bold;width:140px;">Contractor:</td><td>${mrfData.contractor}</td></tr>
            <tr><td style="padding:6px 0;font-weight:bold;">Site:</td><td>${mrfData.site}</td></tr>
            <tr><td style="padding:6px 0;font-weight:bold;">Location:</td><td>${mrfData.location}</td></tr>
            <tr><td style="padding:6px 0;font-weight:bold;">Requested By:</td><td>${mrfData.requestedBy}</td></tr>
            <tr><td style="padding:6px 0;font-weight:bold;">Mobile:</td><td>${mrfData.mobile}</td></tr>
            <tr><td style="padding:6px 0;font-weight:bold;">Date:</td><td>${mrfData.date}</td></tr>
            <tr><td style="padding:6px 0;font-weight:bold;">Delivery Date:</td><td>${mrfData.deliveryDate}</td></tr>
            <tr><td style="padding:6px 0;font-weight:bold;">Priority:</td><td><span style="color:${priorityColor};font-weight:bold;">${mrfData.priority}</span></td></tr>
          </table>
          <h3 style="color:#333;">Items Requested</h3>
          <table style="width:100%;border-collapse:collapse;margin-bottom:16px;">
            <thead>
              <tr style="background:#f5f5f5;">
                <th style="padding:8px;border:1px solid #ddd;text-align:left;">Item</th>
                <th style="padding:8px;border:1px solid #ddd;text-align:center;">Qty</th>
                <th style="padding:8px;border:1px solid #ddd;text-align:center;">Source</th>
              </tr>
            </thead>
            <tbody>${itemsHtml}</tbody>
          </table>
          ${mrfData.remarks ? '<p><strong>Remarks:</strong> ' + mrfData.remarks + '</p>' : ''}
          <div style="text-align:center;margin-top:24px;">
            <a href="${approvalLink}" style="display:inline-block;padding:14px 32px;background:linear-gradient(135deg,#66bb6a,#26a69a);color:#fff;text-decoration:none;border-radius:8px;font-weight:bold;font-size:16px;">
              ✅ Approve This MRF
            </a>
          </div>
          <p style="text-align:center;color:#999;font-size:12px;margin-top:12px;">
            Click the button above to approve this requisition directly.
          </p>
        </div>
        <div style="background:#f5f5f5;padding:16px;text-align:center;border-radius:0 0 12px 12px;font-size:12px;color:#999;">
          ${COMPANY_NAME} — MRF Management System
        </div>
      </div>
    `;

    MailApp.sendEmail({
      to: recipientEmails,
      subject: `[MRF] ${mrfNo} — ${mrfData.priority} — ${mrfData.site}`,
      htmlBody: htmlBody
    });

    // Log email
    logEmail(mrfNo, recipientEmails, 'MRF Submission');

  } catch (err) {
    Logger.log('Email error: ' + err);
  }
}

/**
 * Send dispatch notification email
 */
function sendDispatchEmail(data) {
  try {
    const config = getConfig();
    const recipientEmails = config.NotifyEmails || ADMIN_EMAIL;

    const htmlBody = `
      <div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;">
        <div style="background:linear-gradient(135deg,#42a5f5,#5c6bc0);padding:20px;text-align:center;border-radius:12px 12px 0 0;">
          <h2 style="color:#fff;margin:0;">🚚 Items Dispatched</h2>
        </div>
        <div style="padding:24px;background:#fff;border:1px solid #e0e0e0;">
          <p><strong>MRF:</strong> ${data.mrfNo}</p>
          <p><strong>Vehicle:</strong> ${data.vehicle || 'N/A'}</p>
          <p><strong>Dispatch Date:</strong> ${data.dispatchDate || 'Today'}</p>
          ${data.note ? '<p><strong>Note:</strong> ' + data.note + '</p>' : ''}
        </div>
        <div style="background:#f5f5f5;padding:12px;text-align:center;border-radius:0 0 12px 12px;font-size:11px;color:#999;">
          ${COMPANY_NAME} — MRF System
        </div>
      </div>
    `;

    MailApp.sendEmail({
      to: recipientEmails,
      subject: `[DISPATCH] ${data.mrfNo} — Items Shipped`,
      htmlBody: htmlBody
    });

    logEmail(data.mrfNo, recipientEmails, 'Dispatch Notification');

  } catch (err) {
    Logger.log('Dispatch email error: ' + err);
  }
}

/**
 * Handle email approval link click
 */
function handleApprovalLink(params) {
  const mrfNo = params.mrfNo || '';
  const decision = params.decision || '';

  if (!mrfNo) {
    return '<html><body><h2>Error: No MRF number provided</h2></body></html>';
  }

  let message, color;
  if (decision === 'approve') {
    const result = updateMRFStatus(mrfNo, 'Approved');
    if (result.success) {
      message = 'MRF ' + mrfNo + ' has been APPROVED!';
      color = '#66bb6a';
    } else {
      message = 'Error: ' + result.error;
      color = '#ef5350';
    }
  } else {
    message = 'Invalid decision';
    color = '#ffa726';
  }

  return `
    <html>
    <head>
      <meta name="viewport" content="width=device-width, initial-scale=1">
      <style>
        body { font-family: Arial, sans-serif; display: flex; align-items: center; justify-content: center; min-height: 100vh; background: #f5f5f5; margin: 0; }
        .card { background: #fff; border-radius: 16px; padding: 40px; max-width: 450px; text-align: center; box-shadow: 0 8px 30px rgba(0,0,0,0.1); }
        .icon { font-size: 60px; margin-bottom: 16px; }
        h2 { color: #333; }
        p { color: #666; }
        .badge { display: inline-block; padding: 8px 24px; border-radius: 8px; font-weight: bold; color: #fff; background: ${color}; margin-top: 12px; }
      </style>
    </head>
    <body>
      <div class="card">
        <div class="icon">${decision === 'approve' ? '✅' : '❌'}</div>
        <h2>${message}</h2>
        <p>This action has been recorded in the MRF Management System.</p>
        <div class="badge">${mrfNo}</div>
        <p style="margin-top:20px;font-size:13px;color:#999;">${COMPANY_NAME}</p>
      </div>
    </body>
    </html>
  `;
}

// ─── HELPER FUNCTIONS ────────────────────────────────

/**
 * Convert a sheet's data to array of objects using header row as keys
 */
function sheetToObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}

/**
 * Get config values from Config sheet
 */
function getConfig() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Config');
  const data = sheet.getDataRange().getValues();
  const config = {};
  data.forEach(row => { config[row[0]] = row[1]; });
  return config;
}

/**
 * Log email sends to EmailLog sheet
 */
function logEmail(mrfNo, recipients, type) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('EmailLog');
  sheet.appendRow([
    new Date(),
    mrfNo,
    recipients,
    type,
    'Sent'
  ]);
}

// ═══════════════════════════════════════════════════════
// DUMMY DATA SETUP — Run this function once!
// ═══════════════════════════════════════════════════════

function setupDummyData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ── 1. MRF_Master ──
  let sheet = getOrCreateSheet(ss, 'MRF_Master');
  sheet.clear();
  sheet.appendRow(['MRF_No','Contractor','Site','Location','Items','Priority','Date','Delivery_Date','Requested_By','Mobile','Status','Remarks','Reject_Reason','Timestamp']);
  const mrfs = [
    ['MRF-20260320-0001','ABC Construction Co.','Green Valley Residency','Location A','[{"name":"OPC Cement 53 Grade","qty":50,"source":"Local"},{"name":"TMT Steel Bar 12mm","qty":10,"source":"Central"}]','Urgent','2026-03-20','2026-03-25','Rajesh Kumar','9876543210','Pending','Needed for foundation work','',new Date('2026-03-20')],
    ['MRF-20260319-0002','BuildRight Infra Pvt Ltd','Metro Tower Phase 2','Location A','[{"name":"River Sand","qty":200,"source":"Local"},{"name":"20mm Aggregate","qty":150,"source":"Local"},{"name":"Bricks (Red Clay)","qty":5000,"source":"Central"}]','Normal','2026-03-19','2026-03-26','Priya Sharma','9876543211','Approved','','',new Date('2026-03-19')],
    ['MRF-20260318-0003','Sharma & Sons Builders','Sunrise Apartments','Location B','[{"name":"PPC Cement","qty":80,"source":"Both"},{"name":"M-Sand (Manufactured)","qty":300,"source":"Local"}]','Low','2026-03-18','2026-03-28','Vikram Singh','9876543212','Dispatched','Phase 2 plastering','',new Date('2026-03-18')],
    ['MRF-20260317-0004','ABC Construction Co.','Highway Bridge Project','Location B','[{"name":"TMT Steel Bar 16mm","qty":25,"source":"Central"},{"name":"Ready Mix Concrete M25","qty":40,"source":"Central"}]','Urgent','2026-03-17','2026-03-22','Vikram Singh','9876543212','Rejected','Pile cap work urgent','Budget not approved',new Date('2026-03-17')],
    ['MRF-20260316-0005','BuildRight Infra Pvt Ltd','City Mall Extension','Location A','[{"name":"Plywood 18mm","qty":30,"source":"Central"},{"name":"Teak Wood","qty":10,"source":"Central"}]','Normal','2026-03-16','2026-03-24','Rajesh Kumar','9876543210','Approved','Shuttering requirement','',new Date('2026-03-16')],
    ['MRF-20260315-0006','Sharma & Sons Builders','Green Valley Residency','Location A','[{"name":"Copper Wire 2.5mm","qty":500,"source":"Central"},{"name":"MCB Switch 32A","qty":20,"source":"Local"}]','Normal','2026-03-15','2026-03-22','Priya Sharma','9876543211','Dispatched','Electrical phase 1','',new Date('2026-03-15')],
    ['MRF-20260314-0007','ABC Construction Co.','Metro Tower Phase 2','Location A','[{"name":"Asian Paints Apex (White)","qty":100,"source":"Central"},{"name":"Primer Coat","qty":60,"source":"Local"}]','Low','2026-03-14','2026-03-28','Rajesh Kumar','9876543210','Pending','Painting begins next month','',new Date('2026-03-14')],
    ['MRF-20260313-0008','BuildRight Infra Pvt Ltd','Sunrise Apartments','Location B','[{"name":"PVC Pipe 4 inch","qty":50,"source":"Local"},{"name":"CPVC Pipe 1 inch","qty":80,"source":"Both"}]','Urgent','2026-03-13','2026-03-18','Vikram Singh','9876543212','Pending','Plumbing emergency','',new Date('2026-03-13')],
    ['MRF-20260312-0009','Sharma & Sons Builders','City Mall Extension','Location A','[{"name":"AAC Blocks","qty":3000,"source":"Central"},{"name":"OPC Cement 53 Grade","qty":100,"source":"Both"}]','Normal','2026-03-12','2026-03-20','Priya Sharma','9876543211','Approved','Block masonry work','',new Date('2026-03-12')],
    ['MRF-20260311-0010','ABC Construction Co.','Highway Bridge Project','Location B','[{"name":"Waterproofing Compound","qty":50,"source":"Central"},{"name":"River Sand","qty":100,"source":"Local"}]','Low','2026-03-11','2026-03-25','Vikram Singh','9876543212','Dispatched','Waterproofing maintenance','',new Date('2026-03-11')]
  ];
  mrfs.forEach(row => sheet.appendRow(row));
  sheet.getRange('1:1').setFontWeight('bold').setBackground('#e3f2fd');

  // ── 2. Stock_Local ──
  sheet = getOrCreateSheet(ss, 'Stock_Local');
  sheet.clear();
  sheet.appendRow(['Item_Name','Category','Location_A','Location_B','Unit','Last_Updated']);
  const stockLocal = [
    ['OPC Cement 53 Grade','Cement & Concrete',250,180,'Bags','2026-03-23'],
    ['PPC Cement','Cement & Concrete',100,80,'Bags','2026-03-23'],
    ['TMT Steel Bar 8mm','Steel & Metal',45,30,'Quintal','2026-03-22'],
    ['TMT Steel Bar 12mm','Steel & Metal',60,25,'Quintal','2026-03-22'],
    ['TMT Steel Bar 16mm','Steel & Metal',35,20,'Quintal','2026-03-22'],
    ['River Sand','Sand & Aggregate',500,400,'CFT','2026-03-23'],
    ['M-Sand (Manufactured)','Sand & Aggregate',300,200,'CFT','2026-03-23'],
    ['20mm Aggregate','Sand & Aggregate',400,350,'CFT','2026-03-23'],
    ['Bricks (Red Clay)','Hardware',10000,8000,'Nos','2026-03-21'],
    ['AAC Blocks','Hardware',2000,1500,'Nos','2026-03-21'],
    ['Plywood 18mm','Wood & Timber',50,30,'Sheets','2026-03-20'],
    ['Teak Wood','Wood & Timber',20,15,'CFT','2026-03-20'],
    ['PVC Pipe 4 inch','Plumbing',80,60,'Pcs','2026-03-22'],
    ['CPVC Pipe 1 inch','Plumbing',120,90,'Pcs','2026-03-22'],
    ['Copper Wire 2.5mm','Electrical',200,150,'Meters','2026-03-21'],
    ['MCB Switch 32A','Electrical',30,20,'Nos','2026-03-21'],
    ['Asian Paints Apex (White)','Paint & Finish',40,25,'Liters','2026-03-20'],
    ['Primer Coat','Paint & Finish',60,45,'Liters','2026-03-20'],
    ['Ready Mix Concrete M25','Cement & Concrete',0,0,'Cum','2026-03-23'],
    ['Waterproofing Compound','Paint & Finish',15,10,'Kg','2026-03-19']
  ];
  stockLocal.forEach(row => sheet.appendRow(row));
  sheet.getRange('1:1').setFontWeight('bold').setBackground('#e8f5e9');

  // ── 3. Stock_Central ──
  sheet = getOrCreateSheet(ss, 'Stock_Central');
  sheet.clear();
  sheet.appendRow(['Item_Name','Category','Stock','Unit','Last_Updated']);
  const stockCentral = [
    ['OPC Cement 53 Grade','Cement & Concrete',1200,'Bags','2026-03-23'],
    ['PPC Cement','Cement & Concrete',800,'Bags','2026-03-23'],
    ['TMT Steel Bar 8mm','Steel & Metal',200,'Quintal','2026-03-22'],
    ['TMT Steel Bar 12mm','Steel & Metal',180,'Quintal','2026-03-22'],
    ['TMT Steel Bar 16mm','Steel & Metal',150,'Quintal','2026-03-22'],
    ['River Sand','Sand & Aggregate',3000,'CFT','2026-03-23'],
    ['M-Sand (Manufactured)','Sand & Aggregate',2500,'CFT','2026-03-23'],
    ['20mm Aggregate','Sand & Aggregate',2000,'CFT','2026-03-23'],
    ['Bricks (Red Clay)','Hardware',50000,'Nos','2026-03-21'],
    ['AAC Blocks','Hardware',15000,'Nos','2026-03-21'],
    ['Plywood 18mm','Wood & Timber',300,'Sheets','2026-03-20'],
    ['Teak Wood','Wood & Timber',100,'CFT','2026-03-20'],
    ['PVC Pipe 4 inch','Plumbing',500,'Pcs','2026-03-22'],
    ['CPVC Pipe 1 inch','Plumbing',600,'Pcs','2026-03-22'],
    ['Copper Wire 2.5mm','Electrical',1000,'Meters','2026-03-21'],
    ['MCB Switch 32A','Electrical',200,'Nos','2026-03-21'],
    ['Asian Paints Apex (White)','Paint & Finish',200,'Liters','2026-03-20'],
    ['Primer Coat','Paint & Finish',300,'Liters','2026-03-20'],
    ['Ready Mix Concrete M25','Cement & Concrete',500,'Cum','2026-03-23'],
    ['Waterproofing Compound','Paint & Finish',100,'Kg','2026-03-19']
  ];
  stockCentral.forEach(row => sheet.appendRow(row));
  sheet.getRange('1:1').setFontWeight('bold').setBackground('#fff3e0');

  // ── 4. Contractors ──
  sheet = getOrCreateSheet(ss, 'Contractors');
  sheet.clear();
  sheet.appendRow(['Name','Contact','Phone','Email','Status']);
  sheet.appendRow(['ABC Construction Co.','Amit Bansal','9876000001','abc@example.com','Active']);
  sheet.appendRow(['BuildRight Infra Pvt Ltd','Ravi Gupta','9876000002','buildright@example.com','Active']);
  sheet.appendRow(['Sharma & Sons Builders','Suresh Sharma','9876000003','sharma@example.com','Active']);
  sheet.getRange('1:1').setFontWeight('bold').setBackground('#f3e5f5');

  // ── 5. Sites ──
  sheet = getOrCreateSheet(ss, 'Sites');
  sheet.clear();
  sheet.appendRow(['Name','Location','Address','Status']);
  sheet.appendRow(['Green Valley Residency','Location A','Sector 62, Noida','Active']);
  sheet.appendRow(['Metro Tower Phase 2','Location A','Sector 18, Noida','Active']);
  sheet.appendRow(['Sunrise Apartments','Location B','DLF Phase 3, Gurgaon','Active']);
  sheet.appendRow(['Highway Bridge Project','Location B','NH-48, Gurgaon','Active']);
  sheet.appendRow(['City Mall Extension','Location A','Sector 25, Noida','Active']);
  sheet.getRange('1:1').setFontWeight('bold').setBackground('#e0f7fa');

  // ── 6. Users ──
  sheet = getOrCreateSheet(ss, 'Users');
  sheet.clear();
  sheet.appendRow(['Name','Username','Password','Role','Location','Mobile','Email','Status']);
  sheet.appendRow(['Rajesh Kumar','admin','admin@123','Admin','Location A','9876543210','admin@jainco.com','Active']);
  sheet.appendRow(['Priya Sharma','manager','mgr@123','Manager','Location A','9876543211','manager@jainco.com','Active']);
  sheet.appendRow(['Vikram Singh','manager2','mgr@123','Manager','Location B','9876543212','vikram@jainco.com','Active']);
  sheet.getRange('1:1').setFontWeight('bold').setBackground('#fce4ec');

  // ── 7. Config ──
  sheet = getOrCreateSheet(ss, 'Config');
  sheet.clear();
  sheet.appendRow(['Key','Value']);
  sheet.appendRow(['CompanyName','Jainco Buildcon Pvt Ltd']);
  sheet.appendRow(['NotifyEmails','admin@jainco.com']);
  sheet.appendRow(['DefaultLocation','Location A']);
  sheet.appendRow(['MRF_Counter','11']);
  sheet.getRange('1:1').setFontWeight('bold').setBackground('#efebe9');

  // ── 8. EmailLog ──
  sheet = getOrCreateSheet(ss, 'EmailLog');
  sheet.clear();
  sheet.appendRow(['Timestamp','MRF_No','Recipients','Type','Status']);
  sheet.appendRow([new Date('2026-03-20'),'MRF-20260320-0001','admin@jainco.com','MRF Submission','Sent']);
  sheet.appendRow([new Date('2026-03-19'),'MRF-20260319-0002','admin@jainco.com','MRF Submission','Sent']);
  sheet.appendRow([new Date('2026-03-18'),'MRF-20260318-0003','admin@jainco.com','Dispatch Notification','Sent']);
  sheet.getRange('1:1').setFontWeight('bold').setBackground('#e8eaf6');

  Logger.log('✅ All dummy data has been set up successfully!');
  SpreadsheetApp.getUi().alert('Setup Complete! All 8 sheets have been populated with dummy data.');
}

/**
 * Helper: Get or create a sheet by name
 */
function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}
