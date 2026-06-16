/**
 * ✉️ Email Reports - Complete Optimized Script
 * Sends performance reports from dealer spreadsheets via email
 * Features: Footprint Compression, Customization Engine, Dry-Run Mode, Anti-Throttling Safeguards
 */

/**
 * Adds a custom menu to the spreadsheet UI.
 */
function customizationEmailMenu() {
  SpreadsheetApp.getUi()
    .createMenu("✉️ Customization Engine")
    .addItem("📧 Send Reports from Dealer Sheets", "sendReportsFromDealerSheets")
    .addItem("🧪 TEST: Preview Emails (No Send)", "testRunReports")
    .addSeparator()
    .addItem("📨 Force Send All (Ignore Last Sent)", "forceSendAllDealers")
    .addItem("📊 Check Daily Quota", "checkMyQuota")
    .addItem("🔍 Test All Dealer Spreadsheets", "testAllDealerSpreadsheets")
    .addToUi();
}

/**
 * Main function: Processes dealer tasks with status check.
 */
function sendReportsFromDealerSheets() {
  Logger.log("🚀 Starting sendReportsFromDealerSheets()");
  processDealers_(false, false); 
}

/**
 * Test run: Preview emails without sending (Dry Run Mode)
 */
function testRunReports() {
  Logger.log("🧪 Starting DRY RUN - no emails will be sent");
  processDealers_(false, true);
}

/**
 * Force send all dealers, ignoring Last Sent status.
 */
function forceSendAllDealers() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    "Force Send All",
    "This will send emails to ALL dealers, even those already sent today. Continue?",
    ui.ButtonSet.YES_NO
  );
  
  if (response === ui.Button.YES) {
    Logger.log("🚀 Starting forceSendAllDealers()");
    processDealers_(true, false);
  } else {
    Logger.log("⏹️ Force send cancelled by user");
  }
}

/**
 * Check and display remaining daily email quota.
 */
function checkMyQuota() {
  const remaining = MailApp.getRemainingDailyQuota();
  SpreadsheetApp.getUi().alert("You can send to " + remaining + " more recipients today.");
  Logger.log(`📊 Daily quota check: ${remaining} recipients remaining`);
}

/**
 * 🔍 Test: Verify ALL dealer spreadsheets in Config sheet can be opened
 */
function testAllDealerSpreadsheets() {
  Logger.log("🔍 Testing dealer spreadsheet access...");
  
  const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Config");
  if (!configSheet) {
    Logger.log("❌ Config sheet not found!");
    return;
  }
  
  const dealerData = configSheet.getRange("A2:C").getValues();
  let success = 0;
  let failed = 0;
  
  for (let i = 0; i < dealerData.length; i++) {
    const row = dealerData[i];
    const email = row[0];
    const urlOrId = row[1]?.toString() || "";
    
    if (!email || !urlOrId) continue;
    
    const match = urlOrId.match(/[-\w]{25,}/);
    if (!match) {
      Logger.log(`⚠️ Row ${i+2}: Invalid ID format: ${urlOrId}`);
      failed++;
      continue;
    }
    
    const spreadsheetId = match[0];
    
    try {
      const ss = SpreadsheetApp.openById(spreadsheetId);
      Logger.log(`✅ Row ${i+2}: "${ss.getName()}" (${email})`);
      success++;
    } catch (e) {
      Logger.log(`❌ Row ${i+2}: FAILED - ${e.message} | ID: ${spreadsheetId} | Email: ${email}`);
      failed++;
    }
  }
  
  Logger.log(`\n🏁 Test complete: ${success} succeeded, ${failed} failed`);
  SpreadsheetApp.getUi().alert(`Test complete:\n✅ ${success} succeeded\n❌ ${failed} failed\n\nCheck Logs for details.`);
}

/**
 * Core processing function with Anti-Throttling and Heading Labels.
 */
function processDealers_(ignoreLastSent, dryRun = false) {
  const startTime = new Date().getTime();
  const MAX_RUN_TIME = 300000; // 5 minutes
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const fontStack = "'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
  
  Logger.log(`⏰ Script started at: ${new Date().toISOString()} | Timezone: ${Session.getScriptTimeZone()} | Dry Run: ${dryRun}`);
  
  let config;
  try {
    let remainingQuota = MailApp.getRemainingDailyQuota();
    Logger.log(`📮 Remaining daily email quota: ${remainingQuota}`);
    
    config = getConfiguration_();
    Logger.log(`⚙️ Loaded config: ${config.dealerTasks.length} dealers, Admin: ${config.adminEmail || 'Not set'}`);
    
    if (!dryRun && remainingQuota < config.dealerTasks.length) {
      Logger.log(`⚠️ Quota warning: ${remainingQuota} remaining but ${config.dealerTasks.length} dealers to process`);
      if (config.adminEmail) {
        MailApp.sendEmail(config.adminEmail, "⚠️ QUOTA EXHAUSTED", `Daily limit reached. Remaining: ${remainingQuota}, Needed: ${config.dealerTasks.length}`);
      }
      return; 
    }

    const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMMM dd, yyyy");
    let processedCount = 0;
    let errorCount = 0;

    for (let i = 0; i < config.dealerTasks.length; i++) {
      const task = config.dealerTasks[i];
      const primaryEmail = task.emails[0];
      
      if (new Date().getTime() - startTime > MAX_RUN_TIME) {
        Logger.log(`⏰ TIMEOUT: Processed ${i} dealers before hitting 5-minute limit`);
        if (config.adminEmail) {
          MailApp.sendEmail(config.adminEmail, "⏰ Script Partially Completed", `Processed ${i}/${config.dealerTasks.length} dealers before timing out.`);
        }
        return; 
      }

      if (!ignoreLastSent) {
        if (task.forceSend === "NO") {
          Logger.log(`⏭️ Skipping ${primaryEmail}: forceSend = NO`);
          continue;
        }
        if (task.lastSent === today && task.forceSend !== "YES") {
          Logger.log(`⏭️ Skipping ${primaryEmail}: Already sent today (${task.lastSent})`);
          continue;
        }
      }
      
      Logger.log(`\n📧 Processing dealer ${i+1}/${config.dealerTasks.length}: ${primaryEmail}`);
      
      const bccEmails = task.emails.slice(1).join(',');
      
      try {
        const dealerSS = SpreadsheetApp.openById(task.spreadsheetId);
        const spreadsheetUrl = dealerSS.getUrl();
        
        let spreadsheetName = "";
        try {
          spreadsheetName = dealerSS.getName();
          if (!spreadsheetName || spreadsheetName.trim() === "") {
            throw new Error("Empty spreadsheet name returned");
          }
          spreadsheetName = spreadsheetName.replace(/[\r\n\t]+/g, ' ').trim();
        } catch (nameErr) {
          Logger.log(`⚠️ Could not retrieve spreadsheet name: ${nameErr.message}`);
          spreadsheetName = `Report-${task.spreadsheetId.substring(0, 30)}`;
        }
        
        Logger.log(`📋 Spreadsheet name for ${primaryEmail}: "${spreadsheetName}"`);
        
        let pdfBlobs = [];
        let combinedTablesHtml = "";
        let retentionAlertHtml = ""; 

        const performanceSheet = dealerSS.getSheetByName("Performance"); 
        if (performanceSheet) {
          Logger.log(`✅ Found sheet: "Performance"`);
          combinedTablesHtml += `${getPerformanceTable_(performanceSheet, fontStack)}`;
          
          // 🛠️ CUSTOMIZATION ENGINE RUN
          retentionAlertHtml = evaluateRetentionPerformance_(performanceSheet, fontStack);
        }

        const retentionSheet = dealerSS.getSheetByName("Retention Gap");
        if (retentionSheet) {
          combinedTablesHtml += `
            <div style="margin-top:40px;border-top:2px dashed #eee;padding-top:20px;">
              <h3 style="text-align: center; color: #1a1a1a; margin-bottom: 15px; font-size: 16px; font-weight: 700; font-family: ${fontStack}; text-transform: uppercase; letter-spacing: 2px;">🧲 Retention Gap</h3>
              ${getRetentionGapTable_(retentionSheet, fontStack)}
            </div>`;
        }

        const twEdgeSheet = dealerSS.getSheetByName("TW Edge");
        if (twEdgeSheet) {
          combinedTablesHtml += `
            <div style="margin-top:40px;border-top:2px dashed #eee;padding-top:20px;">
              <h3 style="text-align: center; color: #1a1a1a; margin-bottom: 15px; font-size: 16px; font-weight: 700; font-family: ${fontStack}; text-transform: uppercase; letter-spacing: 2px;">📈 TW Edge</h3>
              ${getTWEdgeTable_(twEdgeSheet, fontStack)}
            </div>`;
        }
        
        const replenishmentSheet = dealerSS.getSheetByName("Replenishment");
        if (replenishmentSheet) {
          combinedTablesHtml += `
            <div style="margin-top:40px;border-top:2px dashed #eee;padding-top:20px;">
              <h3 style="text-align: center; color: #1a1a1a; margin-bottom: 15px; font-size: 16px; font-weight: 700; font-family: ${fontStack}; text-transform: uppercase; letter-spacing: 2px;">🛡️ Quality Metrics</h3>
              ${getQualityMetricsTable_(replenishmentSheet, fontStack)}
            </div>`;
        }

        Logger.log(`📎 Starting PDF export for ${primaryEmail}`);
        for (const sheetName of task.sheetNames) {
          const sheet = dealerSS.getSheetByName(sheetName);
          if (!sheet) {
            Logger.log(`❌ Sheet NOT FOUND: "${sheetName}"`);
            continue;
          }
          Logger.log(`⏳ Exporting sheet: "${sheetName}" (gid: ${sheet.getSheetId()})`);
          const blob = exportSheetAsPDFWithRetry_(sheet);
          if (blob) {
            const blobSize = (blob.getBytes().length / 1024).toFixed(1);
            pdfBlobs.push(blob);
            Logger.log(`✅ PDF successfully generated: "${sheetName}" | Size: ${blobSize} KB`);
          } else {
            Logger.log(`❌ PDF export FAILED for sheet: "${sheetName}"`);
          }
          Utilities.sleep(3000); 
        }

        if (pdfBlobs.length > 0 || combinedTablesHtml !== "") {
          const rawHtml = createEmailHtml_(formattedDate, task.sheetNames, spreadsheetUrl, combinedTablesHtml, retentionAlertHtml);
          
          // ⚡ COMPRESSION CRITICAL STEP: Compress raw markup payload to defeat Gmail 102KB ceiling
          const htmlMessage = compressHtml_(rawHtml);
          
          const htmlBlob = Utilities.newBlob(htmlMessage, 'text/html');
          const htmlSize = htmlBlob.getBytes().length;
          const attachmentSize = pdfBlobs.reduce((sum, blob) => sum + blob.getBytes().length, 0);
          const totalSize = htmlSize + attachmentSize;
          
          Logger.log(`📧 Email size for ${primaryEmail}: HTML=${(htmlSize/1024).toFixed(2)}KB, Attachments=${(attachmentSize/1024).toFixed(2)}KB, TOTAL=${(totalSize/1024).toFixed(2)}KB ${htmlSize > 104448 ? '⚠️ CLIPPING RISK (>102KB)' : '✅ OK'}`);
          
          if (pdfBlobs.length > 0) {
            pdfBlobs.forEach((blob, idx) => {
              Logger.log(`   📎 PDF #${idx+1}: ${blob.getName()} = ${(blob.getBytes().length/1024).toFixed(1)}KB`);
            });
          }

          const emailSubject = `${spreadsheetName} | Performance Reports | ${formattedDate}`;
          Logger.log(`🏷️  EMAIL SUBJECT (will be sent): "${emailSubject}"`);
          
          let emailOptions = {
            to: primaryEmail,
            subject: emailSubject,
            htmlBody: htmlMessage,
            attachments: pdfBlobs
          };
          
          if (bccEmails) {
            emailOptions.bcc = bccEmails;
            Logger.log(`📨 BCC: ${bccEmails}`);
          }
          
          if (dryRun) {
            Logger.log(`🧪 DRY RUN - Would send to ${primaryEmail} with subject: "${emailSubject}" (SKIPPED)`);
            processedCount++;
            continue;
          }
          
          Logger.log(`📤 Sending email to ${primaryEmail}...`);
          MailApp.sendEmail(emailOptions);
          Logger.log(`✅ Email sent successfully to ${primaryEmail} | Subject: "${emailSubject}"`);
          
          updateStatus_(task.configRowIndex, today, true);
          processedCount++;
        } else {
          Logger.log(`⚠️ No content to send for ${primaryEmail} (empty PDFs and HTML)`);
        }
      } catch (e) { 
        errorCount++;
        Logger.log(`❌ Error with ${primaryEmail}: ${e.message}\n${e.stack}`);
        if (config?.adminEmail) {
          try {
            MailApp.sendEmail({
              to: config.adminEmail,
              subject: `❌ Email Report Failed: ${primaryEmail}`,
              htmlBody: `<p><strong>Error:</strong> ${e.message}</p><p><strong>Dealer:</strong> ${primaryEmail}</p><p><strong>Spreadsheet ID:</strong> ${task.spreadsheetId}</p><pre>${e.stack}</pre>`
            });
            Logger.log(`📧 Error alert sent to admin: ${config.adminEmail}`);
          } catch (mailErr) {
            Logger.log(`❌ Could not send error email: ${mailErr.message}`);
          }
        }
      }
    }
    
    Logger.log(`\n🏁 Script completed: ${processedCount} sent, ${errorCount} errors | Dry Run: ${dryRun}`);
  } catch (e) { 
    Logger.log(`❌ CRITICAL SCRIPT ERROR: ${e.message}\n${e.stack}`);
  }
}

/**
 * 🛠️ Customization Engine: Evaluates Performance Sheet Gaps
 * - Retention Check: Columns U (21), V (22), W (23) < 95%, 85%, 75%
 * - TWP+ Check: Column T (20) < 65%
 * Modern Minimalist Design: Stacked naturally with balanced white space.
 */
function evaluateRetentionPerformance_(sheet, fontStack) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 9) return ""; 
  
  // Optimization: Fetch Columns T, U, V, and W in one single read operation
  // T=Index 20, Width=4 columns (T, U, V, W)
  const metricsRow = sheet.getRange(lastRow, 20, 1, 4).getValues()[0];
  const valTWP = metricsRow[0]; // Col T
  const valU   = metricsRow[1]; // Col U
  const valV   = metricsRow[2]; // Col V
  const valW   = metricsRow[3]; // Col W
  
  let dynamicBlocks = [];

  // =========================================================================
  // CHECK 1: RETENTION TRACKER GAPS
  // =========================================================================
  let triggerRetentionWarning = false;
  if (typeof valU === 'number' && valU < 0.95) triggerRetentionWarning = true;
  if (typeof valV === 'number' && valV < 0.85) triggerRetentionWarning = true;
  if (typeof valW === 'number' && valW < 0.75) triggerWarning = true; // Kept your original logic sync flag
  if (triggerRetentionWarning || (typeof valW === 'number' && valW < 0.75)) {
    
    dynamicBlocks.push(`
      <table width="100%" border="0" cellspacing="0" cellpadding="0" style="max-width: 520px; border-collapse: collapse; margin-bottom: 30px;">
        <tr>
          <td style="padding: 0 10px; text-align: left;">
            <table width="100%" border="0" cellspacing="0" cellpadding="0" style="margin-bottom: 12px;">
              <tr>
                <td width="30" style="font-family: ${fontStack}; font-size: 16px; line-height: 1; padding-right: 8px; vertical-align: middle;">⚠️</td>
                <td style="font-family: ${fontStack}; font-size: 13px; color: #c53030; font-weight: 800; text-transform: uppercase; letter-spacing: 1.5px; line-height: 1.2; vertical-align: middle;">
                  Critical Retention Gaps
                </td>
              </tr>
            </table>
            <div style="height: 1px; width: 100%; background-color: #f1f5f9; margin-bottom: 16px;"></div>
            <p style="margin: 0 0 18px 0; font-family: ${fontStack}; font-size: 14px; color: #334155; line-height: 1.6; font-weight: 400;">
              Immediate corrective action is required. Failure to stabilize retention metrics will directly impact your store's sales capacity and revenue trajectory:
            </p>
            <ul style="margin: 0; padding-left: 16px; font-family: ${fontStack}; font-size: 13.5px; color: #475569; line-height: 1.6;">
              <li style="margin-bottom: 10px; padding-left: 2px;">
                <span style="font-weight: 700; color: #0f172a;">Commission Clawbacks:</span> 
                Low MRs cause active depreciation of the baseline Monthly Recurring Revenue required to keep your location profitable.
              </li>
              <li style="margin-bottom: 10px; padding-left: 2px;">
                <span style="font-weight: 700; color: #0f172a;">Loss of Device Rebates:</span> 
                Access to aggressive promotional device pricing will be restricted or removed, eliminating your competitive edge.
              </li>
              <li style="margin-bottom: 0; padding-left: 2px;">
                <span style="font-weight: 700; color: #0f172a;">Reduced Inventory Allocation:</span> 
                Handset and hardware allocations to your specific retail destination will be structurally limited.
              </li>
            </ul>
          </td>
        </tr>
      </table>`);
  }

  // =========================================================================
  // CHECK 2: TWP+ TRACKER GAPS (COL T < 65%)
  // =========================================================================
  if (typeof valTWP === 'number' && valTWP < 0.65) {
    Logger.log(`⚠️ TWP+ Engine Flagged: Threshold breach detected on column T. Injecting gap block.`);
    
    dynamicBlocks.push(`
      <table width="100%" border="0" cellspacing="0" cellpadding="0" style="max-width: 520px; border-collapse: collapse; margin-bottom: 10px;">
        <tr>
          <td style="padding: 0 10px; text-align: left;">
            <table width="100%" border="0" cellspacing="0" cellpadding="0" style="margin-bottom: 12px;">
              <tr>
                <td width="30" style="font-family: ${fontStack}; font-size: 16px; line-height: 1; padding-right: 8px; vertical-align: middle;">📉</td>
                <td style="font-family: ${fontStack}; font-size: 13px; color: #c53030; font-weight: 800; text-transform: uppercase; letter-spacing: 1.5px; line-height: 1.2; vertical-align: middle;">
                  TWP+ Target Missing
                </td>
              </tr>
            </table>
            <div style="height: 1px; width: 100%; background-color: #f1f5f9; margin-bottom: 16px;"></div>
            <p style="margin: 0 0 14px 0; font-family: ${fontStack}; font-size: 14px; color: #334155; line-height: 1.6; font-weight: 400;">
              Your location is currently tracking below the <span style="font-weight: 700; color: #0f172a;">65% TWP+ Attach target</span>. Falling behind here actively tanks your attach metrics and puts the store under-paced for the month..
            </p>
            <p style="margin: 0; font-family: ${fontStack}; font-size: 13.5px; color: #475569; line-height: 1.5;">
              Review employee interaction volume, enforce side-by-side solutions on every lookup transaction, and leverage immediate sales coaching to recover this metric before the reporting window locks.
            </p>
          </td>
        </tr>
      </table>`);
  }

  // If any warnings were triggered, wrap them cleanly in a single center alignment wrapper
  if (dynamicBlocks.length > 0) {
    return `
      <div align="center" style="margin: 35px 0 20px 0;">
        ${dynamicBlocks.join('\n')}
      </div>`;
  }
  
  return ""; 
}

/**
 * ⚡ LIGHTWEIGHT HTML COMPRESSOR / ENGINE MINIFIER
 * Removes loose line tabs, index spacing, and formatting blocks to optimize code weight.
 */
function compressHtml_(html) {
  if (!html) return "";
  return html
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .replace(/>\s+</g, '><')
    .trim();
}

/**
 * Table generator for Performance sheet (starts Row 9, hides cols K,L,O)
 */
function getPerformanceTable_(sheet, fontStack) {
  const startRow = 9; 
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const numRows = lastRow >= startRow ? lastRow - startRow + 1 : 0;
  
  if (numRows <= 0 || lastCol <= 0) return "<p style='text-align:center;'>No Performance data found.</p>";
  
  const range = sheet.getRange(startRow, 1, numRows, lastCol);
  const displayValues = range.getDisplayValues();
  const backgrounds = range.getBackgrounds();
  const fontWeights = range.getFontWeights();
  const fontColors = range.getFontColors();
  const wraps = range.getWraps(); 
  const mergedRanges = range.getMergedRanges();
  
  let colHidden = [];
  let colWidths = [];
  const spacerCols = [3, 19]; 
  
  for (let c = 1; c <= lastCol; c++) {
    colHidden.push(sheet.isColumnHiddenByUser(c) || c === 11 || c === 12 || c === 15);
    colWidths.push(spacerCols.includes(c) ? 10 : sheet.getColumnWidth(c));
  }

  let tableHtml = `<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:auto;margin:0 auto;font-family:${fontStack};font-size:11px;table-layout:auto;">`;
  
  let mergeMap = {};
  mergedRanges.forEach(mRange => {
    let rStart = mRange.getRow() - startRow;
    let cStart = mRange.getColumn() - 1;
    mergeMap[`${rStart}-${cStart}`] = { rSpan: mRange.getNumRows(), cSpan: mRange.getNumColumns() };
    for (let r = rStart; r < rStart + mRange.getNumRows(); r++) {
      for (let c = cStart; c < cStart + mRange.getNumColumns(); c++) {
        if (!(r === rStart && c === cStart)) mergeMap[`${r}-${c}`] = "skip";
      }
    }
  });

  for (let r = 0; r < displayValues.length; r++) {
    tableHtml += '<tr>';
    for (let c = 0; c < displayValues[r].length; c++) {
      if (c === 0 || colHidden[c] || mergeMap[`${r}-${c}`] === "skip") continue;
      
      let merge = mergeMap[`${r}-${c}`];
      let colNum = c + 1;
      let isSpacer = spacerCols.includes(colNum); 
      let spanAttr = merge ? `${merge.rSpan > 1 ? ' rowspan="' + merge.rSpan + '"' : ''}${merge.cSpan > 1 ? ' colspan="' + merge.cSpan + '"' : ''}` : "";
      let align = c === 1 ? 'left' : 'center';
      
      let cellStyle = `padding:${isSpacer ? '0' : '4px 2px'};text-align:${align};background-color:${isSpacer ? 'transparent' : backgrounds[r][c]};font-weight:${fontWeights[r][c]};color:${fontColors[r][c]};width:${colWidths[c]}px;${wraps[r][c] ? 'white-space:pre-wrap;' : 'white-space:nowrap;'}overflow:hidden;`;
      tableHtml += `<td ${spanAttr} style="${cellStyle}">${isSpacer ? '&nbsp;' : displayValues[r][c]}</td>`;
    }
    tableHtml += '</tr>';
  }
  return tableHtml + '</table>';
}

/**
 * PDF export with clean URL
 */
function exportSheetAsPDFWithRetry_(sheet) {
  const ssId = sheet.getParent().getId();
  const gid = sheet.getSheetId();
  const url = `https://docs.google.com/spreadsheets/d/${ssId}/export?format=pdf&size=A3&portrait=false&fitw=true&gridlines=false&gid=${gid}`;
  
  let retryDelay = 3000;
  for (let i = 0; i < 4; i++) {
    try {
      const res = UrlFetchApp.fetch(url, { 
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() }, 
        muteHttpExceptions: true, 
        timeout: 30000 
      });
      if (res.getResponseCode() === 200) {
        return res.getBlob().setName(sheet.getName() + ".pdf");
      }
      Logger.log(`⚠️ PDF export attempt ${i+1} failed with code: ${res.getResponseCode()}`);
      Utilities.sleep(retryDelay);
      retryDelay *= 2;
    } catch (e) {
      Logger.log(`⚠️ PDF export attempt ${i+1} error: ${e.message}`);
      Utilities.sleep(retryDelay);
      retryDelay *= 2;
    }
  }
  Logger.log(`❌ PDF export failed after 4 attempts for sheet: ${sheet.getName()}`);
  return null;
}

/**
 * Load configuration from "Config" sheet
 */
function getConfiguration_() {
  const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Config");
  if (!configSheet) {
    Logger.log("❌ Config sheet not found!");
    return { dealerTasks: [], adminEmail: "" };
  }
  
  const dealerData = configSheet.getRange("A2:E").getValues();
  const settingsData = configSheet.getRange("A7:B").getValues();
  const config = { dealerTasks: [], adminEmail: "" };
  
  for (let i = 0; i < dealerData.length; i++) {
    const row = dealerData[i];
    if (!row[0] || !row[1] || !row[2]) continue;
    
    const spreadsheetIdMatch = row[1].toString().match(/[-\w]{25,}/);
    if (!spreadsheetIdMatch) {
      Logger.log(`⚠️ Invalid spreadsheet ID in row ${i+2}: ${row[1]}`);
      continue;
    }
    
    config.dealerTasks.push({
      emails: row[0].toString().split(',').map(e => e.trim()).filter(e => e),
      spreadsheetId: spreadsheetIdMatch[0],
      sheetNames: row[2].toString().split(',').map(s => s.trim()).filter(s => s),
      lastSent: row[3] ? Utilities.formatDate(new Date(row[3]), Session.getScriptTimeZone(), "yyyy-MM-dd") : null,
      forceSend: row[4] ? row[4].toString().trim().toUpperCase() : "",
      configRowIndex: i + 2
    });
  }
  
  for (const row of settingsData) { 
    if (row[0] === "Admin Email for Errors") { 
      config.adminEmail = row[1]?.toString().trim(); 
      break; 
    } 
  }
  return config;
}

/**
 * Update last sent date and clear forceSend flag in Config sheet
 */
function updateStatus_(rowIndex, dateString, clearForceSend) {
  try {
    const configSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Config");
    if (!configSheet) return;
    configSheet.getRange(rowIndex, 4).setValue(dateString);
    if (clearForceSend) configSheet.getRange(rowIndex, 5).setValue("");
  } catch (e) { 
    Logger.log(`Update status failed: ${e.message}`); 
  }
}

/**
 * Generic table generators for other sheets
 */
function getRetentionGapTable_(sheet, fontStack) { 
  return generateGenericTable_(sheet, 1, [], [], fontStack); 
}

function getTWEdgeTable_(sheet, fontStack) { 
  return generateGenericTable_(sheet, 5, [4, 5, 6, 7, 8, 9], [3], fontStack); 
}

function getQualityMetricsTable_(sheet, fontStack) {
  const startRow = 6; 
  const targetCols = [2, 3, 6, 10, 14, 18, 22, 26, 30, 34, 38]; 
  const colAValues = sheet.getRange("A:A").getValues();
  let lastDataRow = 0;
  
  for (let i = colAValues.length - 1; i >= startRow - 1; i--) { 
    if (colAValues[i][0] && colAValues[i][0].toString().trim() !== "") { 
      lastDataRow = i + 1; 
      break; 
    } 
  }
  
  if (lastDataRow < startRow) return "<p style='text-align:center;'>No data found.</p>";
  
  const range = sheet.getRange(startRow, 1, lastDataRow - startRow + 1, 38);
  const displayValues = range.getDisplayValues();
  const backgrounds = range.getBackgrounds();
  const fontWeights = range.getFontWeights();
  const fontColors = range.getFontColors();
  
  let tableHtml = `<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:100%;font-family:${fontStack};font-size:10px;">`;
  
  for (let r = 0; r < displayValues.length; r++) {
    if (!displayValues[r][0] && !displayValues[r][1]) continue;
    tableHtml += '<tr>';
    targetCols.forEach((cIdx) => {
      const colArrIdx = cIdx - 1; 
      const cellStyle = `padding:5px 2px;text-align:${cIdx === 2 ? 'left' : 'center'};background-color:${backgrounds[r][colArrIdx]};font-weight:${fontWeights[r][colArrIdx]};color:${fontColors[r][colArrIdx]};white-space:nowrap;`;
      tableHtml += `<td style="${cellStyle}">${displayValues[r][colArrIdx] || ""}</td>`;
    });
    tableHtml += '</tr>';
  }
  return tableHtml + '</table>';
}

/**
 * Generic table generator
 */
function generateGenericTable_(sheet, startRow, forceHiddenCols, spacerCols, fontStack) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < startRow) return "<p style='text-align:center;'>No data found.</p>";
  
  const range = sheet.getRange(startRow, 1, lastRow - startRow + 1, lastCol);
  const displayValues = range.getDisplayValues();
  const backgrounds = range.getBackgrounds();
  const fontWeights = range.getFontWeights();
  const fontColors = range.getFontColors();
  const wraps = range.getWraps();
  const mergedRanges = range.getMergedRanges();
  
  let colHidden = [];
  let colWidths = [];
  for (let c = 1; c <= lastCol; c++) {
    colHidden.push(sheet.isColumnHiddenByUser(c) || forceHiddenCols.indexOf(c) !== -1);
    colWidths.push(spacerCols.indexOf(c) !== -1 ? 10 : sheet.getColumnWidth(c));
  }
  
  let tableHtml = `<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:auto;margin:0 auto;font-family:${fontStack};font-size:11px;table-layout:auto;">`;
  
  let mergeMap = {};
  mergedRanges.forEach(mRange => {
    let rStart = mRange.getRow() - startRow;
    let cStart = mRange.getColumn() - 1;
    mergeMap[`${rStart}-${cStart}`] = { rSpan: mRange.getNumRows(), cSpan: mRange.getNumColumns() };
    for (let r = rStart; r < rStart + mRange.getNumRows(); r++) { 
      for (let c = cStart; c < cStart + mRange.getNumColumns(); c++) { 
        if (!(r === rStart && c === cStart)) mergeMap[`${r}-${c}`] = "skip"; 
      } 
    }
  });
  
  for (let r = 0; r < displayValues.length; r++) {
    tableHtml += '<tr>';
    for (let c = 0; c < displayValues[r].length; c++) {
      if (colHidden[c] || mergeMap[`${r}-${c}`] === "skip") continue;
      let merge = mergeMap[`${r}-${c}`];
      let spanAttr = merge ? `${merge.rSpan > 1 ? ' rowspan="' + merge.rSpan + '"' : ''}${merge.cSpan > 1 ? ' colspan="' + merge.cSpan + '"' : ''}` : "";
      let isSpacer = spacerCols.indexOf(c + 1) !== -1;
      let cellStyle = `padding:${isSpacer ? '0' : '6px 4px'};text-align:${c === 1 ? 'left' : 'center'};background-color:${isSpacer ? 'transparent' : backgrounds[r][c]};font-weight:${fontWeights[r][c]};color:${fontColors[r][c]};width:${colWidths[c]}px;${wraps[r][c] ? 'white-space:pre-wrap;' : 'white-space:nowrap;'}`;
      tableHtml += `<td ${spanAttr} style="${cellStyle}">${isSpacer ? '&nbsp;' : displayValues[r][c]}</td>`;
    }
    tableHtml += '</tr>';
  }
  return tableHtml + '</table>';
}

/**
 * Create email HTML with dynamic retention warning alerts placed safely under the introductory prose.
 */
function createEmailHtml_(formattedDate, sheetsToShare, spreadsheetUrl, combinedTablesHtml, retentionAlertHtml) {
  const fontStack = "'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif";
  const pwDark = "#1a1a1a"; 
  const pwBlue = "#0056b3";
  const pwRed = "#c53030";
  const pwAccent = "#00c6ff";
  
  const websiteUrl = "https://www.paramountwirelessusa.com/";
  const logoUrl = "https://s12.gifyu.com/images/b39dH.png";
  
  return `<html><head><link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap" rel="stylesheet"></head>
    <body style="background-color:#f4f7f9;font-family:${fontStack};margin:0;padding:0;-webkit-font-smoothing:antialiased;">
      <table width="100%" cellpadding="0" cellspacing="0" border="0" style="table-layout:fixed;"><tr><td align="center" style="padding:30px 10px;">
            <table width="600" style="background-color:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 10px 30px rgba(0,0,0,0.12);" cellpadding="0" cellspacing="0" border="0">
              <tr><td height="4" style="background:linear-gradient(90deg, ${pwBlue} 0%, ${pwAccent} 50%, ${pwBlue} 100%);line-height:4px;font-size:4px;">&nbsp;</td></tr>
              <tr><td align="center" style="background-color:${pwDark};background:linear-gradient(145deg, ${pwDark} 0%, #2d2d2d 100%);padding:35px 20px;">
                  <a href="${websiteUrl}" target="_blank" style="text-decoration:none;"><img src="${logoUrl}" width="110" height="110" alt="Logo" style="display:block;border:5px solid #ffffff;background-color:#ffffff;border-radius:50%;margin-bottom:20px;box-shadow:0 4px 15px rgba(0,0,0,0.3);"></a>
                  <h1 style="margin:0;font-size:24px;color:#ffffff;text-transform:uppercase;letter-spacing:3px;font-weight:900;line-height:1.2;font-family:${fontStack};">PERFORMANCE REPORTS</h1>
                  <p style="margin:8px 0 0 0;color:#ffffff;opacity:0.8;font-size:13px;letter-spacing:1.5px;font-weight:400;font-family:${fontStack};">${formattedDate}</p>
                  <div style="height:3px;width:50px;background-color:${pwBlue};margin:15px auto 0 auto;"></div></td></tr>
              <tr><td style="padding:40px 45px 20px 45px;">
                  <p style="margin:0 0 8px 0;font-size:15px;color:${pwDark};font-weight:700;font-family:${fontStack};">Dealer & Leader,</p>
                  <p style="margin:0 0 25px 0;font-size:15px;color:#555;line-height:1.6;font-family:${fontStack};">The latest performance data is now available. Use these reports to <span style="font-weight:600;">secure your wins, close urgent gaps, and accelerate growth at your location</span>. This information provides a clear view of our current trajectory and the specific actions required to close the month with confidence.</p>
                  
                  ${retentionAlertHtml}
                  
                  <div style="border-top:1px solid #eee;margin-bottom:25px;"></div>
                  <h3 style="text-align:center;color:${pwDark};margin-bottom:15px;font-size:16px;font-weight:700;font-family:${fontStack};text-transform:uppercase;letter-spacing:2px;">📊 Performance Summary</h3>
                  <div style="overflow-x:auto;background:#ffffff;border:1px solid #eee;border-radius:6px;padding:15px;margin-bottom:25px;">${combinedTablesHtml}</div>
                  <div align="center" style="margin:20px 0;">
                    <p style="margin:0 0 12px 0;font-weight:600;color:#555;font-size:13px;font-family:${fontStack};">Access your real-time data dashboard:</p>
                    <a href="${spreadsheetUrl}" style="background-color:${pwBlue};color:#ffffff;padding:12px 28px;text-decoration:none;border-radius:4px;font-weight:800;text-transform:uppercase;font-size:11px;letter-spacing:1px;display:inline-block;font-family:${fontStack};">View Live Spreadsheet</a>
                  </div></td></tr>
              <tr><td style="background-color:#fafafa;padding:30px 45px;border-top:1px solid #eee;">
                  <table width="100%" border="0" cellspacing="0" cellpadding="0"><tr><td width="85" style="vertical-align:top;padding-right:15px;"><img src="${logoUrl}" width="80" alt="Logo" style="display:block;"></td>
                      <td style="vertical-align:top;"><p style="margin:0;font-weight:700;color:${pwDark};font-size:16px;line-height:1.1;font-family:${fontStack};">Ishwor Tuladhar</p>
                        <p style="margin:0;color:${pwRed};font-weight:500;font-size:14px;text-transform:none;line-height:1.1;font-family:${fontStack};">Market Lead</p>
                        <p style="margin:0;color:#475569;font-size:13px;line-height:1.1;font-family:${fontStack};">Mid-Atlantic Market</p>
                        <p style="margin:0;font-size:13px;line-height:1.1;font-family:${fontStack};color:#475569;">
                          <a href="mailto:ishwor@p-wireless.com" style="color:#475569;text-decoration:none;">ishwor@p-wireless.com</a> | 
                          <a href="${websiteUrl}" style="color:${pwRed};text-decoration:none;font-weight:600;">paramountwirelessusa.com</a></p></td></tr></table>
                  <div style="margin-top:25px;padding-top:15px;border-top:1px solid #eef2f6;"><p style="margin:0;color:#94a3b8;font-size:10px;line-height:1.5;font-family:${fontStack};text-align:justify;">
                      <strong>Privacy & Confidentiality:</strong> This communication is intended solely for the addressee and may contain proprietary information. Unauthorized use, disclosure, or distribution is prohibited. If you received this in error, please notify the sender and delete the original message.</p></div></td></tr></table>
            <p style="margin-top:20px;color:#bbb;font-size:11px;text-align:center;letter-spacing:1px;text-transform:uppercase;font-family:${fontStack};">Confidential Business Intelligence &copy; ${new Date().getFullYear()} Paramount Wireless</p></td></tr></table></body></html>`;
}
