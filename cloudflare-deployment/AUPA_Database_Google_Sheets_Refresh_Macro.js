/**
 * ==============================================================================
 * ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • GOOGLE SHEETS AUTOMATION
 * AUPA_Database: Table of Contents & Daily Log Tab Extension
 * Spreadsheet ID: 1bQeQ7T3X-yzQTv4P03aIcnlE88Vb2cedaLcfV0ZE8Go
 * Drive Path: My Drive > VIRA > Apps > Databases > Alumni > AUPA > AUPA_Database
 * Account: veerabagu1008@gmail.com
 * ==============================================================================
 * 
 * INSTRUCTIONS TO INSTALL IN GOOGLE SHEETS (1-Minute Setup):
 * 1. Open your "AUPA_Database" in Google Sheets.
 * 2. In the top menu bar, click: "Extensions" > "Apps Script".
 * 3. Delete any default code in Code.gs, and paste this entire file contents.
 * 4. Click the Save icon (💾 or Ctrl + S).
 * 5. Return to your Google Sheet and reload the page (F5 or Ctrl + R).
 * 6. You will now see a brand-new custom menu: "🔄 AUPA Tools" right in the menu bar!
 * 7. Click "🔄 AUPA Tools" > "📑 Create / Setup 'Daily_Log' Tab" to automatically
 *    add the Daily Log tab to your Google Sheet!
 * ==============================================================================
 */

/**
 * Automatically creates the custom "🔄 AUPA Tools" menu when the spreadsheet opens.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('🔄 AUPA Tools')
    .addItem('🔄 Refresh Table of Contents & Metrics', 'refreshTableOfContents')
    .addItem('⚡ Setup All Missing Tabs (Feedbacks, Chat, Mobile Auth)', 'setupAllMissingTabs')
    .addItem('💬 Sync Latest Discussion Threads & Replies', 'syncMissingThreadReplies')
    .addItem('🔗 View / Copy Web App Live Sync URL', 'showWebAppSyncUrl')
    .addSeparator()
    .addItem('⭐ Create / Setup "Feedbacks" Tab', 'setupFeedbackTab')
    .addItem('💼 Create / Setup "Job_Opportunities" Tab', 'setupJobOpportunitiesTab')
    .addItem('📂 Create / Setup "Community_Files" Tab', 'setupCommunityFilesTab')
    .addItem('📱 Create / Setup "Mobile_Auth_Registry" Tab', 'setupMobileAuthRegistryTab')
    .addItem('💬 Create / Setup "Chat" Tab', 'setupChatTab')
    .addItem('📑 Create / Setup "Daily_Log" Tab', 'setupDailyLogTab')
    .addItem('🧹 Clean Irrelevant & Duplicate Sync Logs', 'cleanIrrelevantDailyLogs')
    .addItem('🗑️ Clear All Daily Log Entries', 'clearDailyLog')
    .addSeparator()
    .addItem('📋 Go to Table of Contents', 'goToTableOfContents')
    .addItem('👥 Go to Alumni Directory', 'goToAlumniDirectory')
    .addItem('⭐ Go to Feedback & Reviews', 'goToFeedbackTab')
    .addItem('📱 Go to Mobile Auth Registry', 'goToMobileAuthRegistry')
    .addItem('💬 Go to Chat Archive', 'goToChatLog')
    .addItem('📜 Go to Daily Log', 'goToDailyLog')
    .addSeparator()
    .addItem('🕒 Update Refresh Timestamp', 'updateRefreshTimestamp')
    .addItem('✉️ Verify / Sync Contact Email', 'verifyContactEmail')
    .addSeparator()
    .addItem('💾 Sync Offline Backup to My Drive (Excel + CSV)', 'syncOfflineBackupToDrive')
    .addItem('⚡ Enable Auto Offline Sync in My Drive', 'installDriveOfflineSyncTrigger')
    .addToUi();

  // Only record Web App URL if Patron_&_Portal_Overview does not already have one
  try {
    var serviceUrl = ScriptApp.getService().getUrl();
    if (serviceUrl && serviceUrl.indexOf("script.google.com") !== -1) {
      saveWebhookUrlToDatabaseIfEmpty(serviceUrl);
    }
  } catch (e) {}
}

/**
 * 1-Click Master Setup Function:
 * Instantly creates and formats all missing tabs (Feedback, Chat, Mobile_Auth_Registry, Daily_Log)
 * and synchronizes all metrics and links on the Table of Contents.
 */
function setupAllMissingTabs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  setupFeedbackTab();
  setupJobOpportunitiesTab();
  setupCommunityFilesTab();
  setupChatTab();
  setupMobileAuthRegistryTab();
  setupDailyLogTab();
  refreshTableOfContents();
  ss.toast('All 10 modules & tabs (Feedback, Community_Files, Chat, Mobile_Auth_Registry, Daily_Log) setup and synchronized with Table of Contents!', '🔄 AUPA_Database', 5);
}

/**
 * Native Simple Trigger: Jumping to module sheets on cell click in Table_of_Contents
 */
function onSelectionChange(e) {
  try {
    if (!e || !e.range) return;
    var range = e.range;
    var sheet = range.getSheet();
    if (sheet.getName() === 'Table_of_Contents') {
      var row = range.getRow();
      var col = range.getColumn();
      if (col === 2 || col === 1) {
        if (row === 18) goToFeedbackTab();
        else if (row === 10) goToAlumniDirectory();
        else if (row === 15) goToDailyLog();
        else if (row === 16) goToChatLog();
        else if (row === 17) goToMobileAuthRegistry();
      }
    }
  } catch (err) {}
}

/**
 * 1-Click Refresh Function:
 * Forces re-evaluation of all COUNTA & COUNTIF summary metrics on Table_of_Contents,
 * ensures the "Chat" (Row 16), "Mobile_Auth_Registry" (Row 17) & "Feedback" (Row 18) modules are linked and visible in the Table of Contents table,
 * updates the live sync timestamp, and flushes spreadsheet cache.
 */
function refreshTableOfContents() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  
  if (!tocSheet) {
    SpreadsheetApp.getUi().alert('Notice: Sheet "Table_of_Contents" was not found.');
    return;
  }

  // 1. Re-apply verified formulas for KPI summary cards
  tocSheet.getRange('A6').setFormula("=COUNTA('Alumni_Directory'!D6:D350)");
  tocSheet.getRange('C6').setFormula("=COUNTIF('Alumni_Directory'!T6:T350, \"Yes\")");
  tocSheet.getRange('D6').setFormula("=COUNTA('Memories_&_Tributes'!B6:B50)");
  tocSheet.getRange('E6').setFormula("=COUNTA('Mobile_Auth_Registry'!C6:C100)");
  tocSheet.getRange('F6').setFormula("=COUNTA('Chat'!A6:A200)");

  // 2. Ensure Chat tab & Row 16 in Table_of_Contents are linked & formatted
  ensureChatRowInTableOfContents(tocSheet);

  // 3. Ensure Mobile_Auth_Registry tab & Row 17 in Table_of_Contents are linked & formatted
  ensureMobileAuthRegistryRowInTableOfContents(tocSheet);

  // 4. Ensure Feedback tab & Row 18 in Table_of_Contents are linked & formatted
  ensureFeedbackRowInTableOfContents(tocSheet);

  // 4b. Sync any missing discussion thread replies (e.g. Er. Veerabagu S's latest update on FB-001)
  try {
    syncMissingThreadReplies();
  } catch (err) {}

  // 5. Update Live Timestamp on Row 7
  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var formattedTime = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss");
  tocSheet.getRange('A7').setValue('🔄 Status: Live Auto-Sync Active • Refreshed: ' + formattedTime + ' IST (All 9 Modules & Formulas Synchronized)');

  // 6. Auto-record Webhook URL only if empty (never overwrite an existing working deployment URL)
  try {
    var serviceUrl = ScriptApp.getService().getUrl();
    if (serviceUrl && serviceUrl.indexOf("script.google.com") !== -1) {
      saveWebhookUrlToDatabaseIfEmpty(serviceUrl);
    }
  } catch (e) {}

  // 7. Flush to ensure immediate visual recalculation in browser
  SpreadsheetApp.flush();

  // 8. Toast notification to user
  ss.toast('Table of Contents metrics, Chat Archive, and Mobile Auth Registry synchronized successfully!', '🔄 AUPA_Database', 5);
}

/**
 * Ensures Row 16 of Table_of_Contents is populated with "7. Universal Conference & Chat Archive"
 * and links directly to the Chat sheet.
 */
function ensureChatRowInTableOfContents(tocSheet) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!tocSheet) {
    tocSheet = ss.getSheetByName('Table_of_Contents');
    if (!tocSheet) return;
  }

  // Check if Chat sheet exists; if not, create it
  var chatSheet = ss.getSheetByName('Chat');
  if (!chatSheet) {
    setupChatTab();
    chatSheet = ss.getSheetByName('Chat');
  }

  var chatSheetId = chatSheet ? chatSheet.getSheetId() : null;
  var linkFormula = (chatSheetId !== null)
    ? '=HYPERLINK("#gid=' + chatSheetId + '", "👉 Open Chat & Conference Archive")'
    : '=HYPERLINK("#\'Chat\'!A1", "👉 Open Chat & Conference Archive")';

  var row16Data = [
    '7. Universal Conference & Chat Archive',
    linkFormula,
    'Universal real-time communication archive capturing all encrypted alumni channels (#aupa-general, #faculty-phd, batch circles), direct messages, and WebRTC HD multi-party conference transcripts.',
    'Message ID, Timestamp (IST), Channel / Room, Sender Name, Sender Mobile / ID, Role / Designation, Message Content, Message Type, Status, Database Sync Status',
    'All CEG Physics Alumni, Faculty Members, Batch Coordinators, Conference Attendees',
    '• View live chat stream & transcripts\n• Filter by batch channel\n• Export chat transcripts to CSV/Excel'
  ];

  // Set Row 16 Values
  tocSheet.getRange(16, 1, 1, 6).setValues([row16Data]);

  // Apply clean styling matching Table_of_Contents design
  tocSheet.getRange('A16').setFontFamily('Calibri').setFontSize(10).setFontWeight('bold').setFontColor('#0f172a').setBackground('#f8fafc');
  tocSheet.getRange('B16').setFontFamily('Calibri').setFontSize(10).setFontWeight('bold').setFontColor('#1e3a8a').setBackground('#f8fafc');
  tocSheet.getRange('C16').setFontFamily('Calibri').setFontSize(10).setFontColor('#1f2937').setWrap(true).setBackground('#f8fafc');
  tocSheet.getRange('D16').setFontFamily('Calibri').setFontSize(9).setFontColor('#374151').setWrap(true).setBackground('#f8fafc');
  tocSheet.getRange('E16').setFontFamily('Calibri').setFontSize(9.5).setFontColor('#1f2937').setWrap(true).setBackground('#f8fafc');
  tocSheet.getRange('F16').setFontFamily('Calibri').setFontSize(9).setFontColor('#1e40af').setWrap(true).setBackground('#f8fafc');
  
  tocSheet.setRowHeight(16, 50);
}

/**
 * Ensures Row 17 of Table_of_Contents is populated with "8. Alumni Mobile Authentication & Identity Registry"
 * and links directly to the Mobile_Auth_Registry sheet.
 */
function ensureMobileAuthRegistryRowInTableOfContents(tocSheet) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!tocSheet) {
    tocSheet = ss.getSheetByName('Table_of_Contents');
    if (!tocSheet) return;
  }

  // Check if Mobile_Auth_Registry sheet exists; if not, create it
  var authSheet = ss.getSheetByName('Mobile_Auth_Registry');
  if (!authSheet) {
    setupMobileAuthRegistryTab();
    authSheet = ss.getSheetByName('Mobile_Auth_Registry');
  }

  var authSheetId = authSheet ? authSheet.getSheetId() : null;
  var linkFormula = (authSheetId !== null)
    ? '=HYPERLINK("#gid=' + authSheetId + '", "👉 Open Mobile Auth Registry")'
    : '=HYPERLINK("#\'Mobile_Auth_Registry\'!A1", "👉 Open Mobile Auth Registry")';

  var row17Data = [
    '8. Alumni Mobile Authentication & Identity Registry',
    linkFormula,
    'Centralized verified mobile identity and authentication registry for all alumni, faculty, and visiting scholars. Records authenticated phone numbers, E.164 country codes, identity mappings, and OTP verification sessions.',
    'Log ID, Verified Timestamp (IST), Mobile Number (E.164), Country Code, Authentication Status, Alumni ID, Registered Full Name, Batch & Degree, Device / Auth Channel, Database Sync State',
    'All CEG Physics Alumni, Faculty Members, Super Admin (vira), Organizing Committee',
    '• Audit verified mobile identity mappings\n• Verify E.164 phone formats & country codes\n• Review instant OTP authentication logs'
  ];

  // Set Row 17 Values
  tocSheet.getRange(17, 1, 1, 6).setValues([row17Data]);

  // Apply clean styling matching Table_of_Contents design
  tocSheet.getRange('A17').setFontFamily('Calibri').setFontSize(10).setFontWeight('bold').setFontColor('#0f172a').setBackground('#ffffff');
  tocSheet.getRange('B17').setFontFamily('Calibri').setFontSize(10).setFontWeight('bold').setFontColor('#1e3a8a').setBackground('#ffffff');
  tocSheet.getRange('C17').setFontFamily('Calibri').setFontSize(10).setFontColor('#1f2937').setWrap(true).setBackground('#ffffff');
  tocSheet.getRange('D17').setFontFamily('Calibri').setFontSize(9).setFontColor('#374151').setWrap(true).setBackground('#ffffff');
  tocSheet.getRange('E17').setFontFamily('Calibri').setFontSize(9.5).setFontColor('#1f2937').setWrap(true).setBackground('#ffffff');
  tocSheet.getRange('F17').setFontFamily('Calibri').setFontSize(9).setFontColor('#1e40af').setWrap(true).setBackground('#ffffff');
  
  tocSheet.setRowHeight(17, 50);
}

/**
 * Ensures Row 18 of Table_of_Contents is populated with "9. Community Feedback, Reviews & Discussions"
 * and links directly to the Feedback sheet.
 */
function ensureFeedbackRowInTableOfContents(tocSheet) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!tocSheet) {
    tocSheet = ss.getSheetByName('Table_of_Contents');
    if (!tocSheet) return;
  }

  // Check if Feedbacks (or Feedback) sheet exists; if not, create it
  var fbSheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  if (!fbSheet) {
    setupFeedbackTab();
    fbSheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  }

  var fbSheetName = fbSheet ? fbSheet.getName() : 'Feedbacks';
  var fbSheetId = fbSheet ? fbSheet.getSheetId() : null;
  var linkFormula = (fbSheetId !== null)
    ? '=HYPERLINK("#gid=' + fbSheetId + '", "👉 Open Feedback & Reviews")'
    : '=HYPERLINK("#\'' + fbSheetName + '\'!A1", "👉 Open Feedback & Reviews")';

  var row18Data = [
    '9. Community Feedback, Reviews & Discussions',
    linkFormula,
    'Alumni, scholars, and community feedback registry, 5-star ratings, suggestions, and threaded peer discussions synced live from webapp.',
    'Feedback / Reply ID, Logged Timestamp (IST), Entry Type, Parent Feedback ID, Author Name, Author Role / Status, Alumni ID, Postgraduate Batch & Degree, Star Rating (1-5), Category / Topic, Review / Reply Content, Helpful Upvotes, Verification State',
    'All CEG Physics Alumni, Faculty, Students & Guests',
    '• Review user feedback\n• Monitor platform ratings\n• Engage in threaded discussions'
  ];

  // Set Row 18 Values
  tocSheet.getRange(18, 1, 1, 6).setValues([row18Data]);

  // Apply clean styling matching Table_of_Contents design
  tocSheet.getRange('A18').setFontFamily('Calibri').setFontSize(10).setFontWeight('bold').setFontColor('#0f172a').setBackground('#f8fafc');
  tocSheet.getRange('B18').setFontFamily('Calibri').setFontSize(10).setFontWeight('bold').setFontColor('#1e3a8a').setBackground('#f8fafc');
  tocSheet.getRange('C18').setFontFamily('Calibri').setFontSize(10).setFontColor('#1f2937').setWrap(true).setBackground('#f8fafc');
  tocSheet.getRange('D18').setFontFamily('Calibri').setFontSize(9).setFontColor('#374151').setWrap(true).setBackground('#f8fafc');
  tocSheet.getRange('E18').setFontFamily('Calibri').setFontSize(9.5).setFontColor('#1f2937').setWrap(true).setBackground('#f8fafc');
  tocSheet.getRange('F18').setFontFamily('Calibri').setFontSize(9).setFontColor('#1e40af').setWrap(true).setBackground('#f8fafc');
  
  tocSheet.setRowHeight(18, 50);
}

/**
 * Creates and formats the "Daily_Log" tab in Google Sheets automatically.
 */
function setupDailyLogTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Daily_Log');
  
  if (!sheet) {
    sheet = ss.insertSheet('Daily_Log');
  }

  // Title Banners
  sheet.getRange('A1:G1').merge();
  sheet.getRange('A1').setValue('ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • DAILY LOG & AUDIT TRAIL')
    .setFontFamily('Calibri').setFontSize(14).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#0f172a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 35);

  sheet.getRange('A2:G2').merge();
  sheet.getRange('A2').setValue('AUPA_Database Daily Change Logs, Master Synchronization & Security Audit Records')
    .setFontFamily('Calibri').setFontSize(10.5).setFontWeight('bold')
    .setFontColor('#0f172a').setBackground('#fef08a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 24);

  // Return button / Navigation tip
  sheet.getRange('A3:B3').merge();
  sheet.getRange('A3').setValue('🔙 Back to Table of Contents')
    .setFontFamily('Calibri').setFontSize(10).setFontWeight('bold')
    .setFontColor('#1e3a8a').setBackground('#dbeafe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.getRange('C3:G3').merge();
  sheet.getRange('C3').setValue('💡 Reference: All administrative modifications, alumni roster syncs, and security revisions are recorded here.')
    .setFontFamily('Calibri').setFontSize(9.5).setFontStyle('italic')
    .setFontColor('#0f172a').setBackground('#e0f2fe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(3, 24);

  // Headers (Row 5)
  var headers = [
    'Log ID', 'Timestamp (IST)', 'Operator / Role', 'Action Category',
    'Target Sheet / Module', 'Detailed Description & Modifications', 'Sync Status'
  ];
  sheet.getRange(5, 1, 1, headers.length).setValues([headers])
    .setFontFamily('Calibri').setFontSize(11).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#1e3a8a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeight(5, 28);

  // Sample seed log rows
  var initialLogs = [
    ['LOG-202611-001', '2026-11-13 18:00 IST', 'Super Admin (vira)', 'System Configuration', 'AUPA_Database', 'Master workbook initialized with structured modules and navigation hub.', 'Verified Active'],
    ['LOG-202611-002', '2026-11-13 19:30 IST', 'Super Admin (vira)', 'Database Renaming', 'Workbook & Portal', 'Renamed primary database to AUPA_Database in Google Drive under My Drive > VIRA > Apps > Databases > Alumni > AUPA.', 'Verified Active'],
    ['LOG-202611-003', '2026-11-13 20:15 IST', 'Super Admin (vira)', 'Security & Credentials', 'Super Admin Console', 'Updated Super Admin authorization password to "vira".', 'Verified Active'],
    ['LOG-202611-004', '2026-11-13 20:30 IST', 'Super Admin (vira)', 'Formula Correction', 'Table_of_Contents!C6:D6', 'Resolved #ERROR! on Available Mentors and Memories & Tributes KPI cards via sheet reference quotes.', 'Verified Active'],
    ['LOG-202611-005', '2026-11-13 20:45 IST', 'Super Admin (vira)', 'Audit Trail Linkage', 'Daily_Log', 'Added Daily Log tab to AUPA_Database and linked with web portal console.', 'Verified Active']
  ];

  sheet.getRange(6, 1, initialLogs.length, headers.length).setValues(initialLogs)
    .setFontFamily('Calibri').setFontSize(10);
  
  // Zebra striping
  for (var r = 0; r < initialLogs.length; r++) {
    sheet.setRowHeight(6 + r, 26);
    if (r % 2 === 1) {
      sheet.getRange(6 + r, 1, 1, headers.length).setBackground('#f8fafc');
    }
  }

  // Auto-fit column widths
  sheet.autoResizeColumns(1, headers.length);

  // Link Daily_Log into Table_of_Contents (Row 15) if not already present
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  if (tocSheet) {
    var dailyLogSheetId = sheet.getSheetId();
    var r15Val = tocSheet.getRange('A15').getValue();
    if (!r15Val || r15Val.toString().indexOf('Daily Log') === -1) {
      tocSheet.getRange('A15').setValue('6. Daily Log & Audit Trail')
        .setFontFamily('Calibri').setFontSize(10).setFontWeight('bold').setFontColor('#0f172a');
      tocSheet.getRange('B15').setFormula('=HYPERLINK("#gid=' + dailyLogSheetId + '", "👉 Open Daily Log")')
        .setFontFamily('Calibri').setFontSize(10).setFontWeight('bold').setFontColor('#1e3a8a');
      tocSheet.getRange('C15').setValue('Real-time chronological log of administrative actions, alumni directory updates, security credential changes, and system sync events.')
        .setFontFamily('Calibri').setFontSize(10).setWrap(true);
      tocSheet.getRange('D15').setValue('Log ID, Timestamp, Operator / Role, Action Category, Target Sheet / Module, Detailed Description & Modifications, Sync Status')
        .setFontFamily('Calibri').setFontSize(9).setWrap(true);
      tocSheet.getRange('E15').setValue('Super Admin (vira), Organizing Committee, System Administrators')
        .setFontFamily('Calibri').setFontSize(9).setWrap(true);
      tocSheet.getRange('F15').setValue('• Review daily database modifications\n• Track alumni directory changes\n• Audit security credential updates')
        .setFontFamily('Calibri').setFontSize(9).setWrap(true);
      tocSheet.setRowHeight(15, 45);
    }
  }

  sheet.activate();
  ss.toast('Daily_Log tab & Table of Contents link created successfully!', 'AUPA_Database', 5);
}

/**
 * Navigation Shortcut: Jump to Table of Contents
 */
function goToTableOfContents() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Table_of_Contents');
  if (sheet) {
    ss.setActiveSheet(sheet);
    sheet.getRange('A1').activate();
  }
}

/**
 * Navigation Shortcut: Jump to Alumni Directory
 */
function goToAlumniDirectory() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Alumni_Directory');
  if (sheet) {
    ss.setActiveSheet(sheet);
    sheet.getRange('A5').activate();
  }
}

/**
 * Navigation Shortcut: Jump to Daily Log
 */
function goToDailyLog() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Daily_Log');
  if (sheet) {
    ss.setActiveSheet(sheet);
    sheet.getRange('A5').activate();
  }
}

/**
 * Option to clear daily logs in Google Sheet and record an audit reset marker.
 */
function clearDailyLog() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Daily_Log');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Daily_Log tab was not found.');
    return;
  }
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert('Clear Daily Logs', 'Are you sure you want to clear all operational entries in the Daily Log? An audit reset marker will be recorded.', ui.ButtonSet.YES_NO);
  if (res === ui.Button.YES) {
    var lastRow = sheet.getLastRow();
    if (lastRow > 5) {
      sheet.getRange(6, 1, lastRow - 5, 7).clearContent();
    }
    var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
    var now = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss");
    sheet.getRange(6, 1, 1, 7).setValues([[
      'LOG-RESET', now + ' IST', 'Super Admin (vira)', 'Maintenance', 'Daily_Log',
      'Daily log entries cleared by Super Admin (vira). Fresh operational logging session active.', 'Active'
    ]]);
    ss.toast('Daily logs cleared successfully in sheet!', 'Daily_Log', 4);
  }
}

/**
 * Scans the Daily_Log tab and purges all irrelevant sync events and duplicate rows.
 * Keeps only meaningful administrative, security, and member audit records.
 */
function cleanIrrelevantDailyLogs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Daily_Log');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Daily_Log tab was not found.');
    return;
  }
  
  var lastRow = sheet.getLastRow();
  if (lastRow <= 4) {
    SpreadsheetApp.getUi().alert('Daily_Log has no data rows to clean.');
    return;
  }
  
  var dataRange = sheet.getRange(5, 1, lastRow - 4, 7);
  var values = dataRange.getValues();
  var rowsToDelete = [];
  var prevDesc = "";

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var logId = String(row[0] || "").trim();
    var category = String(row[3] || "").trim();
    var desc = String(row[5] || "").trim();
    
    // Skip table header
    if (logId === "Log ID" || desc === "Detailed Description & Modifications") continue;
    
    var isIrrelevant = false;
    var catLower = category.toLowerCase();
    var descLower = desc.toLowerCase();

    if (catLower === "sync event" || catLower === "polling" || catLower === "heartbeat") {
      isIrrelevant = true;
    } else if (descLower.indexOf("official contact email updated to") !== -1 && (descLower.indexOf("live sync") !== -1 || descLower.indexOf("sync event") !== -1 || descLower.indexOf("synchronized with portal footer") !== -1)) {
      isIrrelevant = true;
    } else if (desc !== "" && desc === prevDesc) {
      isIrrelevant = true;
    }

    if (isIrrelevant) {
      rowsToDelete.push(5 + i);
    } else {
      prevDesc = desc;
    }
  }

  // Delete from bottom to top so indices do not shift
  for (var j = rowsToDelete.length - 1; j >= 0; j--) {
    sheet.deleteRow(rowsToDelete[j]);
  }

  SpreadsheetApp.flush();
  var msg = 'Purged ' + rowsToDelete.length + ' irrelevant sync / duplicate entries from Daily_Log!';
  ss.toast(msg, '🧹 Daily_Log Cleaned', 5);
}

function cleanIrrelevantDailyLogsFromApi() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Daily_Log');
  if (!sheet) return { status: "error", message: "Daily_Log tab not found" };
  
  var lastRow = sheet.getLastRow();
  if (lastRow <= 4) return { status: "success", deletedCount: 0, message: "No data rows to clean" };
  
  var values = sheet.getRange(5, 1, lastRow - 4, 7).getValues();
  var rowsToDelete = [];
  var prevDesc = "";

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var logId = String(row[0] || "").trim();
    var category = String(row[3] || "").trim();
    var desc = String(row[5] || "").trim();
    if (logId === "Log ID" || desc === "Detailed Description & Modifications") continue;

    var catLower = category.toLowerCase();
    var descLower = desc.toLowerCase();
    var isIrrelevant = false;

    if (catLower === "sync event" || catLower === "polling" || catLower === "heartbeat") {
      isIrrelevant = true;
    } else if (descLower.indexOf("official contact email updated to") !== -1 && (descLower.indexOf("live sync") !== -1 || descLower.indexOf("sync event") !== -1 || descLower.indexOf("synchronized with portal footer") !== -1)) {
      isIrrelevant = true;
    } else if (desc !== "" && desc === prevDesc) {
      isIrrelevant = true;
    }

    if (isIrrelevant) {
      rowsToDelete.push(5 + i);
    } else {
      prevDesc = desc;
    }
  }

  for (var j = rowsToDelete.length - 1; j >= 0; j--) {
    sheet.deleteRow(rowsToDelete[j]);
  }

  SpreadsheetApp.flush();
  return {
    status: "success",
    deletedCount: rowsToDelete.length,
    message: "Purged " + rowsToDelete.length + " irrelevant sync rows from Daily_Log"
  };
}

function clearDailyLogFromApi() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Daily_Log');
  if (!sheet) return { status: "error", message: "Daily_Log tab not found" };
  
  var lastRow = sheet.getLastRow();
  if (lastRow > 5) {
    sheet.getRange(6, 1, lastRow - 5, 7).clearContent();
  }
  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var now = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss");
  sheet.getRange(6, 1, 1, 7).setValues([[
    'LOG-RESET', now + ' IST', 'Super Admin (vira)', 'Maintenance', 'Daily_Log',
    'Daily log entries cleared by Super Admin (vira). Fresh operational logging session active.', 'Active'
  ]]);
  SpreadsheetApp.flush();
  return { status: "success", message: "Daily_Log cleared in Google Sheet" };
}

/**
 * Updates the timestamp without modifying existing formulas.
 */
function updateRefreshTimestamp() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  if (tocSheet) {
    var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
    var formattedTime = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss");
    tocSheet.getRange('A7').setValue('🔄 Status: Live Auto-Sync Active • Timestamp: ' + formattedTime + ' IST');
    ss.toast('Timestamp updated: ' + formattedTime, 'AUPA Sync', 3);
  }
}

/**
 * Verifies the Contact Email in Patron_&_Portal_Overview (cell B15)
 * and Table_of_Contents (cell D25), ensuring they are synchronized.
 */
function verifyContactEmail() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var overviewSheet = ss.getSheetByName('Patron_&_Portal_Overview');
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  var email = "";

  if (overviewSheet) {
    email = overviewSheet.getRange('B15').getValue();
  }
  if (!email && tocSheet) {
    email = tocSheet.getRange('D25').getValue();
  }

  email = (email || "").toString().trim();
  if (!email || email === "dummy@dummy.com") {
    email = "rasokamani@gmail.com";
  }

  // Ensure Table_of_Contents D25 is in sync
  if (tocSheet) {
    tocSheet.getRange('D25').setValue(email);
  }
  // Ensure Patron_&_Portal_Overview B15 is in sync
  if (overviewSheet) {
    overviewSheet.getRange('B15').setValue(email);
  }

  SpreadsheetApp.getUi().alert(
    'AUPA Contact Email Verified',
    'Active Official Email: ' + email + '\n\n' +
    'This email is linked with the web portal footer icon.\n' +
    'To allow automatic zero-auth cloud synchronization with the web portal, ensure this sheet is shared with "Anyone with the link can view".',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Displays the published Google Apps Script Web App URL and setup instructions.
 */
function showWebAppSyncUrl() {
  var ui = SpreadsheetApp.getUi();
  var url = "";
  try {
    url = ScriptApp.getService().getUrl();
  } catch (e) {}

  if (url && url.indexOf("script.google.com") !== -1) {
    saveWebhookUrlToDatabase(url);
    var htmlOutput = HtmlService.createHtmlOutput(
      '<div style="font-family:Segoe UI,Helvetica,Arial,sans-serif;padding:16px;line-height:1.5;color:#1e293b;">' +
      '<div style="display:flex;align-items:center;margin-bottom:12px;">' +
      '<span style="font-size:24px;margin-right:8px;">⚡</span>' +
      '<h3 style="color:#1e3a8a;margin:0;font-size:17px;font-weight:700;">Live Web App Sync URL Active</h3>' +
      '</div>' +
      '<p style="font-size:13px;margin:0 0 10px 0;color:#334155;">Your Google Apps Script Web App is deployed and live for bidirectional sync:</p>' +
      '<input type="text" value="' + url + '" readonly style="width:100%;padding:10px;font-size:12px;font-family:Consolas,monospace;border:1.5px solid #0284c7;border-radius:6px;background:#f0f9ff;color:#0369a1;box-sizing:border-box;" onclick="this.select();">' +
      '<p style="font-size:12px;color:#059669;margin:10px 0 0 0;font-weight:600;">✅ Automatically saved to <code>Patron_&_Portal_Overview</code>! All users at <a href="https://aupa-alumni.pages.dev" target="_blank" style="color:#0284c7;">https://aupa-alumni.pages.dev</a> auto-discover it and sync bidirectionally in real time.</p>' +
      '</div>'
    ).setWidth(520).setHeight(230);
    ui.showModalDialog(htmlOutput, '🔗 AUPA Cloud Sync Webhook');
  } else {
    ui.alert(
      'Web App Not Deployed Yet',
      'To enable instant bidirectional write sync for all users at https://aupa-alumni.pages.dev:\n\n' +
      '1. In Apps Script top menu bar, click "Deploy" (blue button, top right) > "New deployment".\n' +
      '2. In the modal, click the Gear icon (⚙️) next to "Select type" and choose "Web app".\n' +
      '3. Description: AUPA Live Sync Bridge\n' +
      '4. Execute as: Me\n' +
      '5. Who has access: Anyone (⚠️ IMPORTANT: Must be "Anyone")\n' +
      '6. Click "Deploy", approve Google permissions, and copy the Web App URL.\n' +
      '7. Return here and run "🔗 View / Copy Web App Live Sync URL" or paste into the Web Portal Super Admin panel (Password: vira)!',
      ui.ButtonSet.OK
    );
  }
}

function saveWebhookUrlToDatabaseIfEmpty(url) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var overviewSheet = ss.getSheetByName('Patron_&_Portal_Overview');
  if (!overviewSheet) return;
  var lastRow = overviewSheet.getLastRow();
  for (var r = 1; r <= lastRow; r++) {
    var label = String(overviewSheet.getRange(r, 1).getValue() || "").trim();
    if (label.indexOf("Cloud Bridge Webhook") !== -1 || label.indexOf("Apps Script Web App") !== -1 || label.indexOf("Web App Webhook") !== -1) {
      var existing = String(overviewSheet.getRange(r, 2).getValue() || "").trim();
      if (existing && existing.indexOf("script.google.com") !== -1) {
        return; // Preserve existing URL
      }
      break;
    }
  }
  saveWebhookUrlToDatabase(url);
}

/**
 * Saves or updates the published Web App URL in Patron_&_Portal_Overview (Row 16)
 * so that any client browser visiting https://aupa-alumni.pages.dev automatically discovers it!
 */
function saveWebhookUrlToDatabase(url) {
  if (!url || typeof url !== "string" || url.indexOf("script.google.com") === -1) {
    return { status: "error", message: "Invalid Web App URL" };
  }
  var clean = url.trim();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var overviewSheet = ss.getSheetByName('Patron_&_Portal_Overview');
  if (!overviewSheet) {
    return { status: "error", message: "Patron_&_Portal_Overview sheet not found" };
  }

  var lastRow = overviewSheet.getLastRow();
  var foundRow = -1;
  var existingVal = "";
  for (var r = 1; r <= lastRow; r++) {
    var label = String(overviewSheet.getRange(r, 1).getValue() || "").trim();
    if (label.indexOf("Cloud Bridge Webhook") !== -1 || label.indexOf("Apps Script Web App") !== -1 || label.indexOf("Web App Webhook") !== -1) {
      foundRow = r;
      existingVal = String(overviewSheet.getRange(r, 2).getValue() || "").trim();
      break;
    }
  }

  if (foundRow !== -1 && existingVal === clean) {
    return { status: "unchanged", webhookUrl: clean, message: "Webhook URL already saved in AUPA_Database" };
  }

  if (foundRow !== -1) {
    overviewSheet.getRange(foundRow, 2).setValue(clean);
  } else {
    var newR = lastRow + 1;
    overviewSheet.getRange(newR, 1).setValue("Cloud Bridge Webhook");
    overviewSheet.getRange(newR, 2).setValue(clean);
    overviewSheet.getRange(newR, 3).setValue("Auto-detected published Web App URL for instantaneous two-way sync across all users");
    overviewSheet.getRange(newR, 1, 1, 3).setFontFamily('Calibri').setFontSize(10);
  }

  // Also log to Daily_Log
  try {
    var logSheet = ss.getSheetByName('Daily_Log');
    if (logSheet) {
      var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
      var nowStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";
      logSheet.appendRow([
        "LOG-" + String(Date.now()).slice(-6),
        nowStr,
        "Super Admin / System",
        "Webhook Configuration",
        "Patron_&_Portal_Overview",
        "Web App Webhook URL saved & connected: " + clean.substring(0, 45) + "... Instant bidirectional sync active for all users.",
        "Verified Active"
      ]);
    }
  } catch (e) {}

  return { status: "success", webhookUrl: clean, message: "Webhook URL saved in AUPA_Database successfully" };
}

/**
 * Web App endpoints: Handles GET and POST requests for Two-Way Cloud Sync & Live Registration.
 * (Deploy via: Extensions > Apps Script > Deploy > New Deployment > Web app > Anyone).
 */
function doGet(e) {
  return handleIncomingRequest(e);
}

function doPost(e) {
  return handleIncomingRequest(e);
}

function handleIncomingRequest(e) {
  var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "overview";
  var callback = (e && e.parameter && e.parameter.callback) ? e.parameter.callback : null;

  var postDataParsed = null;
  if (e && e.postData && e.postData.contents) {
    try {
      postDataParsed = JSON.parse(e.postData.contents);
    } catch (err) {}
  }

  // If action was not passed in query parameter, check postData
  if ((!action || action === "overview") && postDataParsed && postDataParsed.action) {
    action = postDataParsed.action;
  }

  // Helper to extract data payload from any transport
  function getActionPayload() {
    var d = null;
    if (postDataParsed) {
      d = (postDataParsed.data !== undefined) ? postDataParsed.data : postDataParsed;
    }
    if (!d && e && e.parameter && e.parameter.data) {
      try { d = JSON.parse(e.parameter.data); } catch (err) {}
    }
    if (!d && e && e.parameter) {
      d = e.parameter;
    }
    return d;
  }

  // Handle live alumnus registration submission
  if (action === "register" || action === "registerAlumnus") {
    var data = getActionPayload();

    var result = recordAlumnusToDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle instant mobile number verification recording to AUPA_Database
  if (action === "recordMobileVerification" || action === "verifyMobile") {
    var data = getActionPayload();
    var result = recordMobileVerificationToDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Memory Wall Tribute submission to AUPA_Database
  if (action === "recordMemory" || action === "submitMemory") {
    var data = getActionPayload();
    var result = recordMemoryToDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Memory Deletion (Super Admin Moderation)
  if (action === "deleteMemory" || action === "removeMemory") {
    var data = getActionPayload();
    var result = deleteMemoryFromDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Official Contact Email sync to AUPA_Database (cell B15 & D25)
  if (action === "updateContactEmail" || action === "setEmail") {
    var data = getActionPayload();
    var email = (data && (data.email || data.officialEmail)) ? (data.email || data.officialEmail) : ((e && e.parameter && e.parameter.email) ? e.parameter.email : null);
    var result = updateContactEmailInDatabase(email);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Daily Log submission to AUPA_Database
  if (action === "addDailyLog" || action === "logAction") {
    var data = getActionPayload();
    var result = addDailyLogToDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Clearing / Resetting Daily Log
  if (action === "clearDailyLog" || action === "clearLogs") {
    var result = clearDailyLogFromApi();
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Cleaning Irrelevant & Duplicate Sync Logs from Daily Log
  if (action === "cleanDailyLogs" || action === "purgeIrrelevantLogs") {
    var result = cleanIrrelevantDailyLogsFromApi();
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Conference & Room Chat Message submission to AUPA_Database
  if (action === "recordChat" || action === "sendChatMessage" || action === "chat" || action === "addChatMessage") {
    var data = getActionPayload();
    var result = recordChatToDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Feedback Submission to AUPA_Database (Feedback tab)
  if (action === "recordFeedback" || action === "submitFeedback") {
    var data = getActionPayload();
    var result = recordFeedbackToDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Threaded Reply Submission to AUPA_Database (Feedback tab)
  if (action === "recordFeedbackReply" || action === "submitFeedbackReply") {
    var data = getActionPayload();
    var result = recordFeedbackReplyToDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Feedback Deletion from AUPA_Database (Feedbacks tab)
  if (action === "deleteFeedback" || action === "removeFeedback") {
    var data = getActionPayload();
    var result = deleteFeedbackFromDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Threaded Reply Deletion from AUPA_Database (Feedbacks tab)
  if (action === "deleteFeedbackReply" || action === "removeFeedbackReply") {
    var data = getActionPayload();
    var result = deleteFeedbackReplyFromDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Feedback / Reply Upvote in AUPA_Database (Feedbacks tab)
  if (action === "upvoteFeedback" || action === "likeFeedback") {
    var data = getActionPayload();
    var result = upvoteFeedbackInDatabase(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Jobs & Career Opportunities CRUD
  if (action === "recordJob" || action === "recordJobComment" || action === "upvoteJob" || action === "deleteJob" || action === "deleteJobComment") {
    var data = getActionPayload();
    var result = handleJobAction(action, data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Community File / Media Upload to Google Drive (Zero Extra Cost)
  if (action === "uploadCommunityFile" || action === "uploadFile" || action === "uploadMedia") {
    var data = getActionPayload();
    var result = uploadCommunityFileToDrive(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Fetching Community Files from Community_Files Tab
  if (action === "getCommunityFiles" || action === "listCommunityFiles") {
    var result = getCommunityFilesList();
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Purging Community Media from Google Drive & Registry (Super Admin Storage Clearing)
  if (action === "purgeCommunityMedia" || action === "clearCommunityMedia") {
    var data = getActionPayload();
    var result = purgeCommunityMediaFiles(data);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Getting Storage Statistics
  if (action === "getStorageStats" || action === "storageStats") {
    var result = getStorageStatistics();
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle 1-click full database export (JSON)
  if (action === "getFullDatabase" || action === "exportAll") {
    var result = getFullDatabase();
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle Web App Webhook URL saving & global broadcasting
  if (action === "saveWebhookUrl" || action === "setWebhookUrl") {
    var data = getActionPayload();
    var webhookUrl = (data && data.webhookUrl) ? data.webhookUrl : (e && e.parameter && e.parameter.webhookUrl ? e.parameter.webhookUrl : null);
    var result = saveWebhookUrlToDatabase(webhookUrl);
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Handle ping & health test
  if (action === "ping") {
    var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
    var detectedServiceUrl = "";
    try { detectedServiceUrl = ScriptApp.getService().getUrl() || ""; } catch (e) {}
    var result = {
      status: "online",
      message: "AUPA_Database Cloud Sync Bridge is 100% active and connected",
      timestamp: Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST",
      spreadsheetId: SpreadsheetApp.getActiveSpreadsheet().getId(),
      serviceUrl: detectedServiceUrl
    };
    var jsonStr = JSON.stringify(result);
    if (callback) {
      return ContentService.createTextOutput(callback + "(" + jsonStr + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(jsonStr)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Default: Return overview metadata & official email
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var overviewSheet = ss.getSheetByName('Patron_&_Portal_Overview');
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  var email = "";
  var detectedWebhook = "";

  if (overviewSheet) {
    email = overviewSheet.getRange('B15').getValue();
    var lastR = overviewSheet.getLastRow();
    for (var r = 1; r <= lastR; r++) {
      var val = String(overviewSheet.getRange(r, 2).getValue() || "").trim();
      if (val.indexOf("https://script.google.com/macros/s/") !== -1) {
        detectedWebhook = val;
        break;
      }
    }
  }
  if (!email && tocSheet) {
    email = tocSheet.getRange('D25').getValue();
  }
  email = (email || "").toString().trim();
  if (!email || email === "dummy@dummy.com") {
    email = "rasokamani@gmail.com";
  }
  if (!detectedWebhook) {
    try { detectedWebhook = ScriptApp.getService().getUrl() || ""; } catch (e) {}
  }

  var output = {
    status: "success",
    officialEmail: email,
    webhookUrl: detectedWebhook,
    updatedAt: new Date().toISOString()
  };

  var jsonOut = JSON.stringify(output);
  if (callback) {
    return ContentService.createTextOutput(callback + "(" + jsonOut + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(jsonOut)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Appends or updates an alumnus record in the Alumni_Directory tab of AUPA_Database.
 */
function recordAlumnusToDatabase(data) {
  if (!data || !data.fullName) {
    return { status: "error", message: "Missing required alumni fields (fullName)" };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dirSheet = ss.getSheetByName('Alumni_Directory');
  if (!dirSheet) {
    return { status: "error", message: "Alumni_Directory tab not found" };
  }

  var batchYear = parseInt(data.batchYear, 10) || 2026;
  var regId = data.id || ("AUPA-" + batchYear + "-" + String(Date.now()).slice(-4));
  var dateStr = data.regDate || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "GMT+5:30", "yyyy-MM-dd");

  var decadeStr = "2020s Gen-Next";
  if (batchYear < 1980) decadeStr = "1970s Pioneers";
  else if (batchYear < 1990) decadeStr = "1980s Visionaries";
  else if (batchYear < 2000) decadeStr = "1990s Innovators";
  else if (batchYear < 2010) decadeStr = "2000s Millennium";
  else if (batchYear < 2020) decadeStr = "2010s Transformers";

  var contributionsStr = "";
  if (Array.isArray(data.contributions)) {
    contributionsStr = data.contributions.join("; ");
  } else if (data.contributions) {
    contributionsStr = String(data.contributions);
  }

  var isMentor = (data.availableMentor === "Yes" || data.availableMentor === true || contributionsStr.indexOf("Mentorship") !== -1) ? "Yes" : "No";

  var newRow = [
    regId,
    dateStr,
    data.salutation || "Mr./Ms.",
    data.fullName.trim(),
    data.degree || "M.Sc Physics (General)",
    batchYear,
    decadeStr,
    data.rollNo || "",
    data.mentorName || "Prof. Dr. R. Asokamani",
    data.specialization || "",
    data.currentDesignation || "Alumni Member",
    data.organization || "",
    data.sector || "Research & Academia",
    data.city || "",
    data.state || "",
    data.country || "India",
    data.email || "",
    data.phone || "",
    data.linkedin || "",
    isMentor,
    contributionsStr,
    data.memoriesNote || "",
    "Verified Active"
  ];

  // Find target row: update existing row, replace first empty row, or append
  var lastRow = dirSheet.getLastRow();
  var targetRow = lastRow + 1;

  for (var r = 6; r <= lastRow; r++) {
    var existingId = String(dirSheet.getRange(r, 1).getValue() || "").trim();
    var existingName = String(dirSheet.getRange(r, 4).getValue() || "").trim();
    var existingEmail = String(dirSheet.getRange(r, 17).getValue() || "").trim();
    var existingPhone = String(dirSheet.getRange(r, 18).getValue() || "").trim().replace(/\D/g, "");
    var incomingPhone = String(data.phone || "").trim().replace(/\D/g, "");

    // Check if modifying an existing alumnus by ID, phone, email, or name (Strict De-duplication)
    if (existingId && data.id && existingId.toLowerCase() === String(data.id).toLowerCase()) {
      targetRow = r;
      break;
    }
    if (incomingPhone.length >= 7 && existingPhone.length >= 7) {
      var inLast10 = incomingPhone.slice(-10);
      var exLast10 = existingPhone.slice(-10);
      if (existingPhone.indexOf(inLast10) !== -1 || incomingPhone.indexOf(exLast10) !== -1) {
        targetRow = r;
        break;
      }
    }
    if (existingEmail && data.email && existingEmail.toLowerCase() === String(data.email).toLowerCase()) {
      targetRow = r;
      break;
    }
    if (existingName && existingName.toLowerCase() === data.fullName.trim().toLowerCase()) {
      targetRow = r;
      break;
    }
    if (existingId.indexOf("AUPA-NEW-") === 0 && (!existingName || existingName.length < 2)) {
      targetRow = r;
      break;
    }
  }

  dirSheet.getRange(targetRow, 1, 1, newRow.length).setValues([newRow])
    .setFontFamily('Calibri').setFontSize(10);
  dirSheet.setRowHeight(targetRow, 22);

  // Record audit trail entry in Daily_Log
  var logSheet = ss.getSheetByName('Daily_Log');
  if (logSheet) {
    var logLastRow = logSheet.getLastRow();
    var logTargetRow = logLastRow + 1;
    var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
    var nowStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";
    var logEntry = [
      "LOG-" + String(Date.now()).slice(-6),
      nowStr,
      "Super Admin (vira)",
      "Alumni Registration",
      "Alumni_Directory",
      "Registered " + data.salutation + " " + data.fullName + " (" + batchYear + " Batch, " + (data.degree || "") + ") from " + (data.city || "") + ", " + (data.country || "") + ". Synced to AUPA_Database.",
      "Verified Active"
    ];
    logSheet.getRange(logTargetRow, 1, 1, logEntry.length).setValues([logEntry])
      .setFontFamily('Calibri').setFontSize(10);
    logSheet.setRowHeight(logTargetRow, 24);
  }

  // Refresh Table of Contents KPI cards
  try {
    refreshTableOfContents();
  } catch (e) {}

  return {
    status: "success",
    message: "Alumnus successfully recorded in AUPA_Database",
    regId: regId,
    row: targetRow
  };
}

/**
 * Appends or updates a verified mobile number in the Mobile_Auth_Registry and Daily_Log tabs of AUPA_Database.
 */
function recordMobileVerificationToDatabase(data) {
  if (!data || !data.phone) {
    return { status: "error", message: "Missing required mobile number" };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var authSheet = ss.getSheetByName('Mobile_Auth_Registry');
  if (!authSheet) {
    setupMobileAuthRegistryTab();
    authSheet = ss.getSheetByName('Mobile_Auth_Registry');
  }

  var timestampStr = data.timestamp || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "GMT+5:30", "yyyy-MM-dd HH:mm:ss");
  var phoneStr = String(data.phone).trim();
  var cleanPhone = phoneStr.replace(/\D/g, "");
  var countryCode = data.countryCode || "+91";
  var status = data.status || "Verified Active";
  var alumnusId = data.alumnusId || "Pending Registration";
  var fullName = data.fullName || (data.name ? data.name : "New User");
  var batchDegree = (data.batchYear ? data.batchYear + " " + (data.degree || "") : "Pending Registration");
  var channel = data.channel || data.device || (data.userAgent ? "Web Portal" : "Web Portal (Mobile Auth)");
  var syncState = "Live Synced & Verified";

  var lastRow = authSheet.getLastRow();
  var foundRow = -1;

  for (var r = 6; r <= lastRow; r++) {
    var existingPhone = String(authSheet.getRange(r, 3).getValue() || "").replace(/\D/g, "");
    if (existingPhone && cleanPhone && (existingPhone === cleanPhone || existingPhone.slice(-10) === cleanPhone.slice(-10))) {
      foundRow = r;
      break;
    }
  }

  if (foundRow !== -1) {
    // Update existing mobile record
    authSheet.getRange(foundRow, 2).setValue(timestampStr);
    if (phoneStr && phoneStr.indexOf("+") === 0) {
      authSheet.getRange(foundRow, 3).setNumberFormat('@').setValue(phoneStr);
    }
    if (countryCode) {
      authSheet.getRange(foundRow, 4).setNumberFormat('@').setValue(countryCode);
    }
    authSheet.getRange(foundRow, 5).setValue(status);
    if (alumnusId !== "Pending Registration") authSheet.getRange(foundRow, 6).setValue(alumnusId);
    if (fullName !== "New User") authSheet.getRange(foundRow, 7).setValue(fullName);
    if (batchDegree !== "Pending Registration") authSheet.getRange(foundRow, 8).setValue(batchDegree);
    authSheet.getRange(foundRow, 9).setValue(channel);
    authSheet.getRange(foundRow, 10).setValue(syncState);
  } else {
    // Append new verified mobile number
    var newLogId = "AUTH-" + ("000" + (Math.max(1, lastRow - 5 + 1))).slice(-3);
    authSheet.appendRow([
      newLogId,
      timestampStr,
      phoneStr,
      countryCode,
      status,
      alumnusId,
      fullName,
      batchDegree,
      channel,
      syncState
    ]);
    var appendedRow = authSheet.getLastRow();
    authSheet.getRange(appendedRow, 3).setNumberFormat('@').setValue(phoneStr);
    authSheet.getRange(appendedRow, 4).setNumberFormat('@').setValue(countryCode);
  }

  // Record audit log in Daily_Log
  var logSheet = ss.getSheetByName('Daily_Log');
  if (logSheet) {
    var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
    var nowStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";
    logSheet.appendRow([
      "LOG-" + String(Date.now()).slice(-6),
      nowStr,
      "System (Mobile Auth)",
      "Mobile Verification",
      "Mobile_Auth_Registry",
      "Mobile number verified: " + phoneStr + " (" + fullName + "). Instantly recorded into AUPA_Database.",
      "Verified & Synced"
    ]);
  }

  return {
    status: "success",
    phone: phoneStr,
    message: "Mobile number successfully updated in AUPA_Database",
    timestamp: timestampStr
  };
}

/**
 * Appends a Memory Wall tribute to the Memories_&_Tributes tab in AUPA_Database.
 */
function recordMemoryToDatabase(data) {
  if (!data || (!data.text && !data.story) || !data.author) {
    return { status: "error", message: "Missing required memory fields (author, text)" };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var memSheet = ss.getSheetByName('Memories_&_Tributes');
  if (!memSheet) {
    return { status: "error", message: "Memories_&_Tributes tab not found" };
  }

  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var now = new Date();
  var dateStr = Utilities.formatDate(now, timeZone, "yyyy-MM-dd");
  var nowStr = Utilities.formatDate(now, timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";
  var memId = data.id || ("MEM-" + String(Date.now()).slice(-4));
  var textContent = (data.text || data.story || "").trim();

  // If photo is attached, upload directly to My Drive > VIRA > Apps > Databases > Alumni > AUPA > Media
  var fileId = "";
  var driveViewUrl = "";
  if (data.base64Data || data.dataUrl) {
    try {
      var uploadRes = uploadCommunityFileToDrive({
        base64Data: data.base64Data || data.dataUrl,
        mimeType: data.mimeType || "image/jpeg",
        fileName: data.fileName || (memId + ".jpg"),
        uploaderName: data.author,
        category: data.category || "CEG Physics Memory"
      });
      if (uploadRes && uploadRes.fileId) {
        fileId = uploadRes.fileId;
        driveViewUrl = uploadRes.viewUrl || uploadRes.driveViewUrl;
      }
    } catch (upErr) {}
  }

  var lastRow = memSheet.getLastRow();
  var targetRow = lastRow + 1;

  var newRow = [
    memId,
    data.author.trim(),
    data.batch || "CEG Physics",
    data.location || "India",
    textContent,
    dateStr,
    (driveViewUrl ? ("Photo: " + driveViewUrl) : "Published on Wall")
  ];

  memSheet.getRange(targetRow, 1, 1, newRow.length).setValues([newRow])
    .setFontFamily('Calibri').setFontSize(10);
  memSheet.setRowHeight(targetRow, 24);

  // Record audit log
  var logSheet = ss.getSheetByName('Daily_Log');
  if (logSheet) {
    logSheet.appendRow([
      "LOG-" + String(Date.now()).slice(-6),
      nowStr,
      "Community Member",
      "Memory Wall Tribute",
      "Memories_&_Tributes",
      "New memory tribute submitted by " + data.author + " (" + (data.batch || "") + "). Synced to AUPA_Database.",
      "Verified Active"
    ]);
  }

  // Refresh Table of Contents KPI cards
  try { refreshTableOfContents(); } catch (e) {}

  return { status: "success", id: memId, fileId: fileId, viewUrl: driveViewUrl, message: "Memory tribute recorded into Memories_&_Tributes" };
}

/**
 * Deletes a Memory and its Google Drive Media file (Super Admin Moderation).
 */
function deleteMemoryFromDatabase(data) {
  var id = (data && (data.id || data.memoryId)) ? (data.id || data.memoryId) : null;
  var fileId = (data && data.fileId) ? data.fileId : null;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Memories_&_Tributes');
  var deleted = false;
  if (sheet && id) {
    var rows = sheet.getDataRange().getValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]).toLowerCase() === String(id).toLowerCase() || (rows[i][4] && String(rows[i][4]).indexOf(String(id)) > -1)) {
        sheet.deleteRow(i + 1);
        deleted = true;
        break;
      }
    }
  }
  if (fileId) {
    try {
      DriveApp.getFileById(fileId).setTrashed(true);
    } catch (e) {}
  }
  try { refreshTableOfContents(); } catch (e) {}
  return { status: "success", deleted: deleted, message: "Memory and associated media deleted successfully" };
}

/**
 * Updates the Official Contact Email in Patron_&_Portal_Overview (cell B15)
 * and Table_of_Contents (cell D25) in AUPA_Database.
 */
function updateContactEmailInDatabase(email) {
  if (!email || typeof email !== "string" || email.indexOf("@") === -1) {
    return { status: "error", message: "Invalid email address" };
  }
  var clean = email.trim();
  if (clean.toLowerCase().indexOf("dummy@") !== -1) {
    clean = "rasokamani@gmail.com";
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  var overviewSheet = ss.getSheetByName('Patron_&_Portal_Overview');

  var currentEmail = "";
  if (overviewSheet) {
    currentEmail = String(overviewSheet.getRange('B15').getValue() || "").trim();
  }

  // Prevent redundant write and log spam if email is unchanged
  if (currentEmail && currentEmail.toLowerCase() === clean.toLowerCase()) {
    return {
      status: "unchanged",
      officialEmail: clean,
      message: "Official contact email is already up to date in AUPA_Database"
    };
  }

  if (tocSheet) {
    tocSheet.getRange('D25').setValue(clean);
  }
  if (overviewSheet) {
    overviewSheet.getRange('B15').setValue(clean);
  }

  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var nowStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";

  var logSheet = ss.getSheetByName('Daily_Log');
  if (logSheet) {
    logSheet.appendRow([
      "LOG-" + String(Date.now()).slice(-6),
      nowStr,
      "Super Admin (vira)",
      "Contact Email Update",
      "Patron_&_Portal_Overview / Table_of_Contents",
      "Official Contact Email updated to '" + clean + "'. Synced live across AUPA_Database and web portal.",
      "Live Synced"
    ]);
  }

  SpreadsheetApp.flush();

  return {
    status: "success",
    officialEmail: clean,
    message: "Official contact email synchronized into AUPA_Database",
    updatedAt: nowStr
  };
}

/**
 * Appends an administrative or security audit log directly to Daily_Log tab.
 */
function addDailyLogToDatabase(data) {
  if (!data || !data.desc) {
    return { status: "error", message: "Missing required log description" };
  }

  // Reject routine sync events, polling, and email sync loop entries
  var cat = String(data.category || "").toLowerCase();
  var desc = String(data.desc || "").toLowerCase();
  var title = String(data.title || "").toLowerCase();

  if (cat === "sync event" || cat === "polling" || cat === "heartbeat") {
    return { status: "ignored", message: "Routine sync events omitted from audit trail" };
  }
  if (title.indexOf("sync event") !== -1 || title.indexOf("contact email sync") !== -1 || title.indexOf("email synchronized") !== -1) {
    return { status: "ignored", message: "Routine email sync omitted from audit trail" };
  }
  if (desc.indexOf("official contact email updated to") !== -1 && (desc.indexOf("live sync") !== -1 || desc.indexOf("sync event") !== -1 || desc.indexOf("synchronized with portal footer") !== -1)) {
    return { status: "ignored", message: "Routine email live sync omitted from audit trail" };
  }

  var lock = LockService.getScriptLock();
  var hasLock = false;
  try {
    hasLock = lock.tryLock(10000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var logSheet = ss.getSheetByName('Daily_Log');
    if (!logSheet) {
      return { status: "error", message: "Daily_Log tab not found" };
    }

    // Deduplication check: Do not append duplicate consecutive rows
    var lastRow = logSheet.getLastRow();
    if (lastRow >= 5) {
      var lastDesc = String(logSheet.getRange(lastRow, 6).getValue() || "").trim();
      if (lastDesc === String(data.desc).trim()) {
        return { status: "ignored", message: "Duplicate log entry skipped" };
      }
    }

    var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
    var nowStr = data.timestamp || (Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST");
    var logId = data.id || ("LOG-" + String(Date.now()).slice(-6));

    logSheet.appendRow([
      logId,
      nowStr,
      data.role || "Super Admin (vira)",
      data.category || "General",
      data.target || "AUPA_Database",
      data.desc,
      data.status || "Verified Active"
    ]);

    var newRowIdx = logSheet.getLastRow();
    logSheet.getRange(newRowIdx, 1, 1, 7)
      .setFontFamily('Calibri').setFontSize(10).setFontWeight('normal')
      .setVerticalAlignment('middle');
    logSheet.setRowHeight(newRowIdx, 24);
    SpreadsheetApp.flush();

    return {
      status: "success",
      id: logId,
      message: "Log entry added to AUPA_Database Daily_Log"
    };
  } finally {
    if (hasLock) lock.releaseLock();
  }
}

/**
 * Full JSON export of AUPA_Database for complete backup and instant sync.
 */
function getFullDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = {
    spreadsheetId: ss.getId(),
    spreadsheetName: ss.getName(),
    timestamp: new Date().toISOString(),
    sheets: {}
  };

  var allSheets = ss.getSheets();
  for (var i = 0; i < allSheets.length; i++) {
    var sh = allSheets[i];
    var name = sh.getName();
    var lastRow = sh.getLastRow();
    var lastCol = sh.getLastColumn();
    if (lastRow > 0 && lastCol > 0) {
      result.sheets[name] = sh.getRange(1, 1, lastRow, lastCol).getValues();
    } else {
      result.sheets[name] = [];
    }
  }

  return {
    status: "success",
    database: result
  };
}

/**
 * Creates and formats the "Chat" tab in Google Sheets automatically.
 */
function setupChatTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Chat');
  
  if (!sheet) {
    sheet = ss.insertSheet('Chat');
  }

  // Title Banners
  sheet.getRange('A1:J1').merge();
  sheet.getRange('A1').setValue('ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • UNIVERSAL CONFERENCE & CHAT ARCHIVE')
    .setFontFamily('Calibri').setFontSize(14).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#0f172a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 35);

  sheet.getRange('A2:J2').merge();
  sheet.getRange('A2').setValue('AUPA_Database Live Chat Stream & Conference Transcripts • Real-Time Synchronized with Web Portal')
    .setFontFamily('Calibri').setFontSize(10.5).setFontWeight('bold')
    .setFontColor('#0f172a').setBackground('#bae6fd')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 24);

  // Return button / Navigation tip
  sheet.getRange('A3:D3').merge();
  sheet.getRange('A3').setValue('🔙 Return to Table of Contents')
    .setFontFamily('Calibri').setFontSize(10).setFontWeight('bold')
    .setFontColor('#1e3a8a').setBackground('#dbeafe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.getRange('E3:J3').merge();
  sheet.getRange('E3').setValue('⚡ Instant Two-Way Live Sync Active • Encrypted Alumni Channels & WebRTC HD Transcripts')
    .setFontFamily('Calibri').setFontSize(9.5).setFontStyle('italic')
    .setFontColor('#0369a1').setBackground('#f0f9ff')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(3, 20);

  // Column Headers on Row 5
  var headers = [
    'Message ID',
    'Timestamp (IST)',
    'Channel / Room',
    'Sender Name',
    'Sender Mobile / ID',
    'Role / Designation',
    'Message Content',
    'Message Type',
    'Status',
    'Database Sync Status'
  ];

  sheet.getRange(5, 1, 1, headers.length).setValues([headers])
    .setFontFamily('Calibri').setFontSize(11).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#1e3a8a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(5, 26);

  // Set Column Widths
  sheet.setColumnWidth(1, 160); // Message ID
  sheet.setColumnWidth(2, 160); // Timestamp
  sheet.setColumnWidth(3, 140); // Channel / Room
  sheet.setColumnWidth(4, 200); // Sender Name
  sheet.setColumnWidth(5, 140); // Sender Mobile
  sheet.setColumnWidth(6, 200); // Role
  sheet.setColumnWidth(7, 450); // Message Content
  sheet.setColumnWidth(8, 120); // Type
  sheet.setColumnWidth(9, 110); // Status
  sheet.setColumnWidth(10, 180); // Sync Status

  // Seed initial verified faculty & alumni communications if fresh
  if (sheet.getLastRow() <= 5) {
    var seeds = [
      ["MSG-SEED-001", "Today, 09:15 IST", "#aupa-general", "Professor R. Asokamani, Ph.D.", "+91 98402 55903", "Patron & Former HOD, Physics", "Heartiest greetings to all alumni! Delighted to open this unified digital communication hall for our 50 years of graduates.", "Text", "Active", "Synced Live • Verified Seed"],
      ["MSG-SEED-002", "Today, 09:30 IST", "#aupa-general", "Dr. K. Senthil Kumar", "+91 94441 23456", "1982 Ph.D. • IGCAR Kalpakkam", "The High-Tc Superconductivity lab at CEG was where our research journey ignited. Wonderful to reconnect with all batches here!", "Text", "Active", "Synced Live • Verified Seed"],
      ["MSG-SEED-003", "Today, 09:45 IST", "#faculty-phd", "Prof. Meenakshi Sundaram R", "+91 98840 98765", "1988 M.Sc. • IISc Bangalore", "Cordially inviting all CEG physics doctoral scholars to join the Golden Jubilee Endowment lecture series.", "Text", "Active", "Synced Live • Verified Seed"],
      ["MSG-SEED-004", "Today, 10:10 IST", "#msc-medphys", "Dr. Preetha Narayanan", "+1 212 555 0192", "1999 MedPhys • MSKCC New York", "Greetings from New York! Proud of Anna University Medical Physics training - it matches the world's best clinical centers.", "Text", "Active", "Synced Live • Verified Seed"],
      ["MSG-SEED-005", "Today, 10:30 IST", "#aupa-general", "AUPA System", "SYSTEM", "AUPA Conference Engine", "[System Notice] WebRTC HD Audio/Video Hall & Universal Messaging active. All messages synchronized to AUPA_Database 'Chat' tab.", "System", "Active", "Synced Live • Verified Active"]
    ];

    sheet.getRange(6, 1, seeds.length, headers.length).setValues(seeds)
      .setFontFamily('Calibri').setFontSize(10).setVerticalAlignment('middle');
  }

  // Freeze top 5 rows
  sheet.setFrozenRows(5);

  // Link Chat tab into Table_of_Contents (Row 16)
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  if (tocSheet) {
    ensureChatRowInTableOfContents(tocSheet);
  }

  SpreadsheetApp.flush();
  ss.toast('Chat tab configured and ready in AUPA_Database!', '💬 AUPA_Database', 4);
}

/**
 * Navigates directly to the "Chat" tab in Google Sheets.
 */
function goToChatLog() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Chat');
  if (sheet) {
    ss.setActiveSheet(sheet);
  } else {
    setupChatTab();
  }
}

/**
 * Creates and formats the "Mobile_Auth_Registry" tab in Google Sheets automatically.
 */
function setupMobileAuthRegistryTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Mobile_Auth_Registry');
  
  if (!sheet) {
    sheet = ss.insertSheet('Mobile_Auth_Registry');
  }

  // Title Banners
  sheet.getRange('A1:J1').merge();
  sheet.getRange('A1').setValue('ANNA UNIVERSITY PHYSICS ASSOCIATION (AUPA) • ALUMNI MOBILE AUTHENTICATION & IDENTITY REGISTRY')
    .setFontFamily('Calibri').setFontSize(14).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#0f172a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 35);

  sheet.getRange('A2:J2').merge();
  sheet.getRange('A2').setValue('Official Verified Mobile Identity Registry • Department of Physics, College of Engineering Guindy (CEG), Anna University')
    .setFontFamily('Calibri').setFontSize(10.5).setFontWeight('bold')
    .setFontColor('#0f172a').setBackground('#fef08a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 24);

  // Return button / Navigation tip
  sheet.getRange('A3:D3').merge();
  sheet.getRange('A3').setValue('🔙 Return to Table of Contents')
    .setFontFamily('Calibri').setFontSize(10).setFontWeight('bold')
    .setFontColor('#1e3a8a').setBackground('#dbeafe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.getRange('E3:J3').merge();
  sheet.getRange('E3').setValue('⚡ Instant Real-Time Mobile OTP Authentication & E.164 Identity Mapping Active')
    .setFontFamily('Calibri').setFontSize(9.5).setFontStyle('italic')
    .setFontColor('#0369a1').setBackground('#f0f9ff')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(3, 20);

  // Column Headers on Row 5
  var headers = [
    'Log ID',
    'Verified Timestamp (IST)',
    'Mobile Number (E.164)',
    'Country Code',
    'Authentication Status',
    'Alumni ID',
    'Registered Full Name',
    'Batch & Degree',
    'Device / Auth Channel',
    'Database Sync State'
  ];

  sheet.getRange(5, 1, 1, headers.length).setValues([headers])
    .setFontFamily('Calibri').setFontSize(11).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#1e3a8a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(5, 26);

  // Set Column Widths
  sheet.setColumnWidth(1, 120); // Log ID
  sheet.setColumnWidth(2, 160); // Timestamp
  sheet.setColumnWidth(3, 160); // Mobile (E.164)
  sheet.setColumnWidth(4, 110); // Country Code
  sheet.setColumnWidth(5, 160); // Status
  sheet.setColumnWidth(6, 140); // Alumni ID
  sheet.setColumnWidth(7, 200); // Full Name
  sheet.setColumnWidth(8, 200); // Batch & Degree
  sheet.setColumnWidth(9, 170); // Device / Channel
  sheet.setColumnWidth(10, 180); // Database Sync State

  // Seed verified alumni identity records from Alumni_Directory if fresh
  if (sheet.getLastRow() <= 5) {
    var dirSheet = ss.getSheetByName('Alumni_Directory');
    var seeds = [];
    if (dirSheet && dirSheet.getLastRow() >= 6) {
      var dirData = dirSheet.getRange(6, 1, dirSheet.getLastRow() - 5, 23).getValues();
      var authIdx = 1;
      for (var i = 0; i < dirData.length; i++) {
        var row = dirData[i];
        var alumId = String(row[0] || '').trim();
        var rawPhone = String(row[17] || '').trim(); // Col R: Phone / WhatsApp
        if (!alumId || !rawPhone || rawPhone.indexOf('Pending') !== -1 || alumId.indexOf('AUPA-NEW') !== -1) continue;
        
        var salutation = String(row[2] || '').trim();
        var fullName = (salutation ? salutation + ' ' : '') + String(row[3] || '').trim();
        var degree = String(row[4] || '').trim();
        var batchYear = String(row[5] || '').trim();
        var country = String(row[15] || '').trim();
        
        var cCode = "+91";
        if (country.indexOf("Australia") !== -1) cCode = "+61";
        else if (country.indexOf("USA") !== -1 || country.indexOf("United States") !== -1) cCode = "+1";
        else if (country.indexOf("UK") !== -1) cCode = "+44";
        else if (country.indexOf("Singapore") !== -1) cCode = "+65";
        else if (country.indexOf("Germany") !== -1) cCode = "+49";
        
        var cleanPhone = rawPhone.replace(/[^\d+]/g, '');
        var e164 = cleanPhone.indexOf('+') === 0 ? cleanPhone : (cCode + ' ' + cleanPhone);
        var batchDegree = (alumId === 'aupa-patron-01') ? 'Patron & Senior Professor' : (batchYear + ' ' + degree);
        var logId = 'AUTH-' + ('000' + authIdx).slice(-3);
        
        seeds.push([
          logId,
          '2026-11-15 08:30 IST',
          e164,
          cCode,
          'Verified Registered Member',
          alumId,
          fullName,
          batchDegree,
          'Registered Alumni Contact (Verified)',
          'Live Synced & Verified'
        ]);
        authIdx++;
      }
    }
    
    if (seeds.length > 0) {
      sheet.getRange(6, 1, seeds.length, headers.length).setNumberFormat('@');
      sheet.getRange(6, 1, seeds.length, headers.length).setValues(seeds)
        .setFontFamily('Calibri').setFontSize(10).setVerticalAlignment('middle');
    }
  }

  // Freeze top 5 rows
  sheet.setFrozenRows(5);

  // Link Mobile_Auth_Registry into Table_of_Contents (Row 17)
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  if (tocSheet) {
    ensureMobileAuthRegistryRowInTableOfContents(tocSheet);
  }

  SpreadsheetApp.flush();
  ss.toast('Mobile_Auth_Registry tab configured and ready in AUPA_Database!', '📱 AUPA_Database', 4);
}

/**
 * Navigates directly to the "Mobile_Auth_Registry" tab in Google Sheets.
 */
function goToMobileAuthRegistry() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Mobile_Auth_Registry');
  if (sheet) {
    ss.setActiveSheet(sheet);
  } else {
    setupMobileAuthRegistryTab();
  }
}

/**
 * Records an incoming chat message into the "Chat" tab of AUPA_Database.
 */
function recordChatToDatabase(data) {
  if (!data) return { status: "error", message: "Empty chat payload" };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var chatSheet = ss.getSheetByName('Chat');
  if (!chatSheet) {
    setupChatTab();
    chatSheet = ss.getSheetByName('Chat');
  }

  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var now = new Date();
  var formattedTime = Utilities.formatDate(now, timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";

  var msgId = data.id || ("MSG-" + String(Date.now()));
  var channel = data.channel || data.roomId || "#aupa-general";
  var senderName = data.senderName || data.name || "Alumni Member";
  var senderPhone = data.senderPhone || data.phone || "Verified Mobile";
  var senderRole = data.senderRole || data.role || "CEG Physics Alumni";
  var messageText = data.text || data.message || (data.isVoiceNote ? "[Voice Note]" : "");
  if (data.attachments && data.attachments.length > 0) {
    messageText += " [Attachment: " + (data.attachments[0].name || "File") + "]";
  }
  var msgType = data.isVoiceNote ? "Voice Note" : (data.attachments && data.attachments.length > 0 ? "Attachment" : (data.isMeetingChat ? "In-Meeting Chat" : "Text"));
  var status = data.status || "Active";
  var syncStatus = "Synced Live • " + formattedTime;

  var newRow = [
    msgId,
    formattedTime,
    channel,
    senderName,
    senderPhone,
    senderRole,
    messageText,
    msgType,
    status,
    syncStatus
  ];

  var targetRow = chatSheet.getLastRow() + 1;
  chatSheet.getRange(targetRow, 1, 1, newRow.length).setValues([newRow])
    .setFontFamily('Calibri').setFontSize(10).setVerticalAlignment('middle');
  chatSheet.setRowHeight(targetRow, 22);

  // Also log to Daily_Log
  try {
    var logSheet = ss.getSheetByName('Daily_Log');
    if (logSheet) {
      logSheet.appendRow([
        "LOG-" + String(Date.now()).slice(-6),
        formattedTime,
        senderName,
        "Conference & Chat",
        "Chat Tab (" + channel + ")",
        "New chat message recorded from " + senderName + " in " + channel + ". Synced instantly.",
        "Verified Active"
      ]);
    }
  } catch (e) {}

  return {
    status: "success",
    id: msgId,
    targetRow: targetRow,
    timestamp: formattedTime,
    message: "Chat message recorded into AUPA_Database 'Chat' tab successfully"
  };
}

/**
 * Creates and formats the "Feedbacks" tab in Google Sheets automatically.
 */
function setupFeedbackTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  
  if (!sheet) {
    sheet = ss.insertSheet('Feedbacks');
  } else if (sheet.getName() === 'Feedback') {
    try {
      sheet.setName('Feedbacks');
    } catch (e) {}
  }

  // Title Banners
  sheet.getRange('A1:N1').merge();
  sheet.getRange('A1').setValue('AUPA • CEG ANNA UNIVERSITY PHYSICS ALUMNI WEBAPP COMMUNITY FEEDBACK & REVIEWS REGISTRY')
    .setFontFamily('Calibri').setFontSize(14).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#0f172a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 35);

  sheet.getRange('A2:N2').merge();
  sheet.getRange('A2').setValue('Department of Physics, College of Engineering Guindy | Live Portal Reviews, Ratings & Threaded Community Discussion Log')
    .setFontFamily('Calibri').setFontSize(10.5).setFontWeight('bold')
    .setFontColor('#0f172a').setBackground('#fef3c7')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 24);

  // Return button / Navigation tip
  sheet.getRange('A3:B3').merge();
  sheet.getRange('A3').setValue('🔙 Back to Table of Contents')
    .setFontFamily('Calibri').setFontSize(10).setFontWeight('bold')
    .setFontColor('#0f172a').setBackground('#fef3c7')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.getRange('C3:N3').merge();
  sheet.getRange('C3').setValue('💡 Reference: All webapp ratings, user reviews, threaded community replies, and attached Google Drive files are recorded here.')
    .setFontFamily('Calibri').setFontSize(9.5).setFontStyle('italic')
    .setFontColor('#0f172a').setBackground('#e0f2fe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(3, 24);

  // Headers (Row 5)
  var headers = [
    'Feedback / Reply ID', 'Logged Timestamp (IST)', 'Entry Type', 'Parent Feedback ID',
    'Author Name', 'Author Role / Status', 'Alumni ID', 'Postgraduate Batch & Degree',
    'Star Rating (1-5)', 'Category / Topic', 'Review / Reply Content', 'Helpful Upvotes', 'Verification State',
    'Media Attachments (Google Drive URLs)'
  ];
  sheet.getRange(5, 1, 1, headers.length).setValues([headers])
    .setFontFamily('Calibri').setFontSize(11).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#0f172a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeight(5, 28);

  // Seed Initial Reviews and Replies if empty
  if (sheet.getLastRow() <= 5) {
    var seedFeedbacks = [
      ['FB-006', '2026-12-01 12:00:00 IST', 'Primary Discussion', '', 'Dr. A. Senthil Kumar', 'Operations Officer, The ISPRS Foundation (TIF) • Former Director, IIRS (ISRO)', 'aupa-1980-001', '1980 M.Sc Materials Science', '', 'Suggestions & Ideas', 'Note: This note was posted through email; but received many replies as bouncing that email addresses are not right and I posted it again in this platform. Instead of asking for comments on points on the table, all points (Prof. Dr. R. Asokamani\'s 8 points + Point 9 below) are now on the Online Voting Platform (below and under Patron\'s Message) so voting immediately confirms Alumni consensus for our Department team to initiate action ASAP.\n\nDear All,\n\nGreetings. Many thanks to Dr. Ashokamani Sir who made this meeting happen in a short notice. It was an excellent and nostalgic experience for many of us.\n\nBesides the 8 points he has brought out, I wish to add one — whether the Alumni wishes to "award the best two outgoing students" with a cash prize. This point came up during the discussion but couldn\'t move into a decision-making level. This is mainly to encourage students to do their best efforts and perhaps help them meet their further career goals.\n\nGiven many constraints from opening a bank account to operational corpus fund procedures, one possible way is that we pool this gift fund voluntarily from Alumni once in a year and support these awards. The quantum received is distributed to two outstanding students.\n\nPlease cast your vote below (or in the 9-Point Online Voting Panel under Patron\'s Message) to confirm consensus so we can go ahead in a positive way. This is definitely possible only if the Alumni members benevolently support.\n\nBest regards,\nSenthil.\n\nDr. A. Senthil Kumar | Operations Officer, The ISPRS Foundation (TIF) | Former Chair, Financial Commission ISPRS | Past President, ISPRS Technical Commission | Former Director - Indian Institute of Remote Sensing (ISRO) | CSSTEAP (UN affiliated)', 0, 'Verified Published'],
      ['FB-007', '2026-11-28 10:00:00 IST', 'Primary Discussion', '', 'Prof. Dr. R. Asokamani, Ph.D., FASCh.', 'Patron & Former HOD', 'aupa-patron-01', 'Patron / Senior Professor', '', 'Alumni Reunion & Events', 'Seniors & Young Faculty Meeting Summary (27th Nov, 2:30 to 5:00 PM) — Online Consensus Voting\n\nWe had a pleasant meeting on 27th Nov between (2.30 to 5 pm) the seniors and the young faculty members.\n\nMembers present:\nDr. Senthilkumar, Mr. Sabarikanth and Ms. Geethalakshmi\nand\nDr. Vishishta (HOD), Dr. Velraj, Dr. Vidhya Ravindran, Dr. Chiitra, Dr. Thiyagarajan and Dr. Rajkumar\n\nProfessor Masilamani, Prof. Gnanasekaran and Mr. Bhaskaran could not attend the meeting.\n\nDecisions taken:\n1. Conduct of monthly seminars from Jan 2027\n2. Formation of physics associations in Feb 2027 (on the National Science Day)\n3. List of books to be purchased (to be prepared by the faculty members)\n4. List of equipments to be repaired\n5. Visits of students to nano science centers, IIT, IGCAR, and other labs\n6. Invitation to all seniors to deliver lectures\n7. Arrangements of internships to the students\n8. Consortium of university and industries\n\nOne of our senior students (Mr. Srinivasan) was contacted and requested to check the XRD and he has agreed to do the needful.\n\nThe work of one of our colleagues (Mr. Veerabagu) who has taken pains to prepare the registration form was appreciated. Those who were willing to give lectures were also appreciated.\n\nVote below (or vote point-by-point in the Online Voting Platform under Patron\'s Message) to confirm Alumni consensus immediately so our Dept. team can initiate action ASAP.\n\nBest wishes,\nR. Asokamani\nMobile: 9840255903', 0, 'Verified Published'],
      ['FB-001', '2026-11-15 10:30:00 IST', 'Primary Review', '', 'Er. Veerabagu S', 'Registered Alumnus', 'AUPA-1998-09', '1998 M.Sc Materials Science', 5, 'Platform Experience', 'Heartfelt salutations to our revered Patron Prof. Dr. R. Asokamani! The directory search, instant zero duplication, and mobile OTP authentication are seamless. Proud of our CEG Physics legacy.', 18, 'Verified Published'],
      ['REPLY-001-01', '2026-11-15 11:15:00 IST', 'Thread Reply', 'FB-001', 'Prof. Dr. R. Asokamani, Ph.D., FASCh.', 'Patron & Former HOD', 'aupa-patron-01', 'Patron / Senior Professor', '', 'Discussion Reply', 'Blessings to you Veerabagu! The department deeply cherishes the dedication of our physics alumni across the globe. Thank you for your hard work. If Aupa should be made strong,  we have to include all our faculty members who are willing to participate and also include the present HOD and others. good work done', 12, 'Verified Published'],
      ['REPLY-001-02', '2026-11-15 11:45:00 IST', 'Thread Reply', 'FB-001', 'Mr. Guru Prasanna G', 'PhD Research Scholar', 'aupa-2017-042', '2017 Ph.D Physics', '', 'Discussion Reply', 'Inspiring to connect with 1998 seniors and Dr. Asokamani sir! Great platform.', 6, 'Verified Published'],
      ['REPLY-001-03', '2026-11-16 12:09:25 IST', 'Thread Reply', 'FB-001', 'Mr. Veerabagu S', 'Registered Alumnus', 'AUPA-1998-09', '1998 M.Sc Materials Science', '', 'Discussion Reply', 'Heartfelt salutations to our revered Patron Prof. Dr. R. Asokamani! AUPA Alumni List (~200+) given by him are updated in this Alumni portal now', 0, 'Verified Published'],
      ['FB-004', '2026-11-15 12:00:00 IST', 'Primary Review', '', 'Anonymous Alumnus', 'Anonymous Guest', '', '2015 M.Sc Physics', 5, 'Platform Experience', 'Intuitive Style navigation and real-time database sync! The AUPA_Database live sync makes this one of the most transparent alumni portals I have ever seen.', 8, 'Verified Published'],
      ['FB-005', '2026-11-15 12:00:00 IST', 'Primary Review', '', 'Anonymous Alumnus', 'Anonymous Guest', '', '2015 M.Sc Physics', 5, 'Platform Experience', 'The instant zero-duplicate profile capture worked like a charm on first login! The memories wall brought back golden memories of Dr. Asokamani\'s lectures in the physics department.', 0, 'Verified Published']
    ];
    sheet.getRange(6, 1, seedFeedbacks.length, headers.length).setValues(seedFeedbacks)
      .setFontFamily('Calibri').setFontSize(10).setFontWeight('normal')
      .setVerticalAlignment('middle').setWrap(true);
    for (var r = 6; r <= 5 + seedFeedbacks.length; r++) {
      sheet.setRowHeight(r, 26);
    }
  }

  // Freeze top 5 rows
  sheet.setFrozenRows(5);

  // Link Feedbacks into Table_of_Contents (Row 18)
  var tocSheet = ss.getSheetByName('Table_of_Contents');
  if (tocSheet) {
    ensureFeedbackRowInTableOfContents(tocSheet);
  }

  SpreadsheetApp.flush();
  ss.toast('Feedbacks tab configured and synchronized with Table of Contents in AUPA_Database!', '⭐ AUPA_Database', 5);
}

/**
 * 1-Click Sync Function to pull in the latest discussion thread replies
 * (including Er. Veerabagu S's update on Prof. Dr. R. Asokamani's patron thread)
 * directly into the Feedbacks tab without overwriting existing data.
 */
function syncMissingThreadReplies() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  if (!sheet) {
    setupFeedbackTab();
    sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  }

  var latestReplies = [
    ['FB-006', '2026-12-01 12:00:00 IST', 'Primary Discussion', '', 'Dr. A. Senthil Kumar', 'Operations Officer, The ISPRS Foundation (TIF) • Former Director, IIRS (ISRO)', 'aupa-1980-001', '1980 M.Sc Materials Science', '', 'Suggestions & Ideas', 'Note: This note was posted through email; but received many replies as bouncing that email addresses are not right and I posted it again in this platform. Instead of asking for comments on points on the table, all points (Prof. Dr. R. Asokamani\'s 8 points + Point 9 below) are now on the Online Voting Platform (below and under Patron\'s Message) so voting immediately confirms Alumni consensus for our Department team to initiate action ASAP.\n\nDear All,\n\nGreetings. Many thanks to Dr. Ashokamani Sir who made this meeting happen in a short notice. It was an excellent and nostalgic experience for many of us.\n\nBesides the 8 points he has brought out, I wish to add one — whether the Alumni wishes to "award the best two outgoing students" with a cash prize. This point came up during the discussion but couldn\'t move into a decision-making level. This is mainly to encourage students to do their best efforts and perhaps help them meet their further career goals.\n\nGiven many constraints from opening a bank account to operational corpus fund procedures, one possible way is that we pool this gift fund voluntarily from Alumni once in a year and support these awards. The quantum received is distributed to two outstanding students.\n\nPlease cast your vote below (or in the 9-Point Online Voting Panel under Patron\'s Message) to confirm consensus so we can go ahead in a positive way. This is definitely possible only if the Alumni members benevolently support.\n\nBest regards,\nSenthil.\n\nDr. A. Senthil Kumar | Operations Officer, The ISPRS Foundation (TIF) | Former Chair, Financial Commission ISPRS | Past President, ISPRS Technical Commission | Former Director - Indian Institute of Remote Sensing (ISRO) | CSSTEAP (UN affiliated)', 0, 'Verified Published'],
    ['FB-007', '2026-11-28 10:00:00 IST', 'Primary Discussion', '', 'Prof. Dr. R. Asokamani, Ph.D., FASCh.', 'Patron & Former HOD', 'aupa-patron-01', 'Patron / Senior Professor', '', 'Alumni Reunion & Events', 'Seniors & Young Faculty Meeting Summary (27th Nov, 2:30 to 5:00 PM) — Online Consensus Voting\n\nWe had a pleasant meeting on 27th Nov between (2.30 to 5 pm) the seniors and the young faculty members.\n\nMembers present:\nDr. Senthilkumar, Mr. Sabarikanth and Ms. Geethalakshmi\nand\nDr. Vishishta (HOD), Dr. Velraj, Dr. Vidhya Ravindran, Dr. Chiitra, Dr. Thiyagarajan and Dr. Rajkumar\n\nProfessor Masilamani, Prof. Gnanasekaran and Mr. Bhaskaran could not attend the meeting.\n\nDecisions taken:\n1. Conduct of monthly seminars from Jan 2027\n2. Formation of physics associations in Feb 2027 (on the National Science Day)\n3. List of books to be purchased (to be prepared by the faculty members)\n4. List of equipments to be repaired\n5. Visits of students to nano science centers, IIT, IGCAR, and other labs\n6. Invitation to all seniors to deliver lectures\n7. Arrangements of internships to the students\n8. Consortium of university and industries\n\nOne of our senior students (Mr. Srinivasan) was contacted and requested to check the XRD and he has agreed to do the needful.\n\nThe work of one of our colleagues (Mr. Veerabagu) who has taken pains to prepare the registration form was appreciated. Those who were willing to give lectures were also appreciated.\n\nVote below (or vote point-by-point in the Online Voting Platform under Patron\'s Message) to confirm Alumni consensus immediately so our Dept. team can initiate action ASAP.\n\nBest wishes,\nR. Asokamani\nMobile: 9840255903', 0, 'Verified Published'],
    ['REPLY-001-03', '2026-11-16 12:09:25 IST', 'Thread Reply', 'FB-001', 'Mr. Veerabagu S', 'Registered Alumnus', 'AUPA-1998-09', '1998 M.Sc Materials Science', '', 'Discussion Reply', 'Heartfelt salutations to our revered Patron Prof. Dr. R. Asokamani! AUPA Alumni List (~200+) given by him are updated in this Alumni portal now', 0, 'Verified Published']
  ];

  var existingValues = sheet.getDataRange().getValues();
  var existingIds = {};
  for (var i = 0; i < existingValues.length; i++) {
    var id = String(existingValues[i][0] || '').trim();
    if (id) existingIds[id] = true;
  }

  var addedCount = 0;
  for (var j = 0; j < latestReplies.length; j++) {
    var rep = latestReplies[j];
    if (!existingIds[rep[0]]) {
      sheet.appendRow(rep);
      var lastRow = sheet.getLastRow();
      sheet.getRange(lastRow, 1, 1, rep.length)
        .setFontFamily('Calibri').setFontSize(10).setFontWeight('normal')
        .setVerticalAlignment('middle').setWrap(true);
      sheet.setRowHeight(lastRow, 26);
      addedCount++;
    }
  }

  if (addedCount > 0) {
    var logSheet = ss.getSheetByName('Daily_Log');
    if (logSheet) {
      var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
      var nowStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";
      var logId = "LOG-" + Utilities.formatDate(new Date(), timeZone, "yyyyMMdd") + "-" + String(Date.now()).slice(-4);
      logSheet.appendRow([
        logId,
        nowStr,
        "Er. Veerabagu S (AUPA Patron Office)",
        "Threaded Discussion Sync",
        (sheet ? sheet.getName() : "Feedbacks"),
        "Synchronized latest thread reply REPLY-001-03 by Mr. Veerabagu S on FB-001 to Feedbacks sheet.",
        "Verified Published"
      ]);
    }
  }

  SpreadsheetApp.flush();
  ss.toast('Feedbacks tab synchronized with latest discussion thread replies (' + addedCount + ' added)!', '⭐ AUPA_Database', 5);
}

/**
 * Navigates directly to the "Feedbacks" tab in Google Sheets.
 */
function goToFeedbackTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  if (sheet) {
    ss.setActiveSheet(sheet);
    sheet.getRange('A5').activate();
  } else {
    setupFeedbackTab();
  }
}

/**
 * Records a new primary feedback / review to the Feedbacks tab.
 */
function recordFeedbackToDatabase(data) {
  if (!data || !data.content) {
    return { status: "error", message: "Missing required feedback content" };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  if (!sheet) {
    setupFeedbackTab();
    sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  }

  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var nowStr = data.timestamp || (Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST");
  var fbId = data.id || ("FB-" + String(Date.now()).slice(-6));
  var rating = data.rating ? parseInt(data.rating, 10) : 5;
  var category = data.category || "Platform Experience";
  var authorName = data.authorName || "Alumni Reviewer";
  var authorRole = data.authorRole || data.authorType || "Community Reviewer";
  var alumnusId = data.alumnusId || "";
  var batchDegree = data.batchDegree || "CEG Physics Alumni";
  var content = data.content || "";
  var upvotes = data.upvotes ? parseInt(data.upvotes, 10) : 1;
  var verification = data.status || "Verified Published";
  var attachmentsJson = "";
  if (data.attachments && Array.isArray(data.attachments) && data.attachments.length > 0) {
    try {
      attachmentsJson = JSON.stringify(data.attachments);
    } catch (attErr) {
      attachmentsJson = "";
    }
  }

  var newRow = [
    fbId,
    nowStr,
    "Primary Review",
    "",
    authorName,
    authorRole,
    alumnusId,
    batchDegree,
    rating,
    category,
    content,
    upvotes,
    verification,
    attachmentsJson
  ];

  sheet.appendRow(newRow);
  var lastRow = sheet.getLastRow();
  sheet.getRange(lastRow, 1, 1, newRow.length)
    .setFontFamily('Calibri').setFontSize(10).setFontWeight('normal')
    .setVerticalAlignment('middle').setWrap(true);
  sheet.setRowHeight(lastRow, 26);

  // Auto audit log in Daily_Log
  var logSheet = ss.getSheetByName('Daily_Log');
  if (logSheet) {
    var logId = "LOG-" + Utilities.formatDate(new Date(), timeZone, "yyyyMMdd") + "-" + String(Date.now()).slice(-4);
    logSheet.appendRow([
      logId,
      nowStr,
      authorName,
      "Feedback Review",
      (sheet ? sheet.getName() : "Feedbacks"),
      "Published " + rating + "-Star review by " + authorName + " (" + category + "): " + (content.substring(0, 60)) + "...",
      "Verified Published"
    ]);
  }

  return { status: "success", id: fbId, message: "Feedback recorded successfully in AUPA_Database" };
}

/**
 * Records an inline community reply to an existing feedback in the Feedbacks tab.
 */
function recordFeedbackReplyToDatabase(data) {
  var parentId = data.feedbackId || data.parentId;
  var content = data.replyContent || data.content;
  if (!data || !content || !parentId) {
    return { status: "error", message: "Missing required reply content or parentId" };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  if (!sheet) {
    setupFeedbackTab();
    sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  }

  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var nowStr = data.timestamp || (Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST");
  var replyId = data.replyId || data.id || ("REPLY-" + String(Date.now()).slice(-6));
  var authorName = data.replyAuthor || data.authorName || "Community Member";
  var authorRole = data.authorRole || data.authorType || "Community Reply";
  var alumnusId = data.alumnusId || "";
  var batchDegree = data.batchDegree || "CEG Physics Community";
  var upvotes = data.upvotes ? parseInt(data.upvotes, 10) : 0;
  var verification = data.status || "Verified Published";
  var attachmentsJson = "";
  if (data.attachments && Array.isArray(data.attachments) && data.attachments.length > 0) {
    try {
      attachmentsJson = JSON.stringify(data.attachments);
    } catch (attErr) {
      attachmentsJson = "";
    }
  }

  var newRow = [
    replyId,
    nowStr,
    "Thread Reply",
    parentId,
    authorName,
    authorRole,
    alumnusId,
    batchDegree,
    "",
    "Discussion Reply",
    content,
    upvotes,
    verification,
    attachmentsJson
  ];

  sheet.appendRow(newRow);
  var lastRow = sheet.getLastRow();
  sheet.getRange(lastRow, 1, 1, newRow.length)
    .setFontFamily('Calibri').setFontSize(10).setFontWeight('normal')
    .setVerticalAlignment('middle').setWrap(true);
  sheet.setRowHeight(lastRow, 26);

  // Auto audit log in Daily_Log
  var logSheet = ss.getSheetByName('Daily_Log');
  if (logSheet) {
    var logId = "LOG-" + Utilities.formatDate(new Date(), timeZone, "yyyyMMdd") + "-" + String(Date.now()).slice(-4);
    logSheet.appendRow([
      logId,
      nowStr,
      authorName,
      "Threaded Discussion Reply",
      (sheet ? sheet.getName() : "Feedbacks"),
      "Replied to " + parentId + " by " + authorName + ": " + (content.substring(0, 60)) + "...",
      "Verified Published"
    ]);
  }

  return { status: "success", id: replyId, parentId: parentId, message: "Thread reply recorded successfully in AUPA_Database" };
}

/**
 * Deletes a primary feedback review (and any associated threaded replies) from the Feedbacks tab.
 */
function deleteFeedbackFromDatabase(data) {
  var id = data ? (data.id || data.feedbackId) : null;
  if (!id) return { status: "error", message: "Missing feedback ID to delete" };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  if (!sheet) return { status: "error", message: "Feedbacks sheet not found" };

  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  var deletedCount = 0;

  // Search from bottom to top so index shifts do not miss rows
  for (var r = values.length - 1; r >= 5; r--) {
    var rowId = String(values[r][0] || "").trim();
    var parentId = String(values[r][3] || "").trim();
    if (rowId === id || parentId === id) {
      sheet.deleteRow(r + 1);
      deletedCount++;
    }
  }

  // Auto audit log in Daily_Log
  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var nowStr = data.timestamp || (Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST");
  var logSheet = ss.getSheetByName('Daily_Log');
  if (logSheet) {
    var logId = "LOG-" + Utilities.formatDate(new Date(), timeZone, "yyyyMMdd") + "-" + String(Date.now()).slice(-4);
    logSheet.appendRow([
      logId,
      nowStr,
      "Super Admin / System",
      "Feedback Deletion",
      (sheet ? sheet.getName() : "Feedbacks"),
      "Deleted review " + id + " (" + deletedCount + " row(s) removed including threaded replies). Synchronized across webapp.",
      "Verified Deleted"
    ]);
  }

  return { status: "success", id: id, deletedCount: deletedCount, message: "Feedback deleted successfully from AUPA_Database" };
}

/**
 * Deletes an individual threaded reply from the Feedbacks tab.
 */
function deleteFeedbackReplyFromDatabase(data) {
  var replyId = data ? (data.replyId || data.id) : null;
  if (!replyId) return { status: "error", message: "Missing reply ID to delete" };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  if (!sheet) return { status: "error", message: "Feedbacks sheet not found" };

  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  var deletedCount = 0;

  for (var r = values.length - 1; r >= 5; r--) {
    var rowId = String(values[r][0] || "").trim();
    if (rowId === replyId) {
      sheet.deleteRow(r + 1);
      deletedCount++;
    }
  }

  return { status: "success", replyId: replyId, deletedCount: deletedCount, message: "Thread reply deleted successfully from AUPA_Database" };
}

/**
 * Updates the helpful upvote count for a feedback or reply in the Feedbacks tab.
 */
function upvoteFeedbackInDatabase(data) {
  var id = data ? (data.id || data.feedbackId || data.replyId) : null;
  if (!id) return { status: "error", message: "Missing feedback ID to upvote" };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
  if (!sheet) return { status: "error", message: "Feedbacks sheet not found" };

  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  for (var r = 5; r < values.length; r++) {
    if (values[r][0] && String(values[r][0]).trim() === String(id).trim()) {
      var currentUpvotes = parseInt(values[r][11], 10) || 0;
      var newUpvotes = (data.upvotes !== undefined && data.upvotes !== null) ? parseInt(data.upvotes, 10) : (currentUpvotes + 1);
      sheet.getRange(r + 1, 12).setValue(newUpvotes);
      return { status: "success", id: id, upvotes: newUpvotes, message: "Upvote synchronized in AUPA_Database" };
    }
  }
  return { status: "error", message: "ID " + id + " not found in Feedbacks sheet" };
}

// ==========================================
// 17. ZERO-COST COMMUNITY MEDIA STORAGE (GOOGLE DRIVE INTEGRATION)
// Target Drive Path: My Drive > VIRA > Apps > Databases > Alumni > AUPA > Media
// ==========================================

function getProjectTargetMediaFolder(projectCode) {
  var pathSegments = ["VIRA", "Apps", "Databases", "Alumni", projectCode, "Media"];
  var currentFolder = DriveApp.getRootFolder();
  var found = true;
  for (var i = 0; i < pathSegments.length; i++) {
    var seg = pathSegments[i];
    var subFolders = currentFolder.getFoldersByName(seg);
    if (subFolders.hasNext()) {
      currentFolder = subFolders.next();
    } else {
      found = false;
      break;
    }
  }
  if (found) {
    try { currentFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return currentFolder;
  }
  
  // Fallback: Check direct parent folder by projectCode, then its "Media" child
  var pFolders = DriveApp.getFoldersByName(projectCode);
  while (pFolders.hasNext()) {
    var pf = pFolders.next();
    var mediaSubs = pf.getFoldersByName("Media");
    if (mediaSubs.hasNext()) {
      var mf = mediaSubs.next();
      try { mf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      return mf;
    }
  }

  // Create path if not existing: My Drive > VIRA > Apps > Databases > Alumni > [projectCode] > Media
  var cur = DriveApp.getRootFolder();
  for (var j = 0; j < pathSegments.length; j++) {
    var name = pathSegments[j];
    var subs = cur.getFoldersByName(name);
    if (subs.hasNext()) {
      cur = subs.next();
    } else {
      cur = cur.createFolder(name);
    }
  }
  try { cur.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return cur;
}

/**
 * Zero-Cost Community Media Storage using Google Drive.
 * Saves uploaded Base64 files into target Google Drive folder ("My Drive > VIRA > Apps > Databases > Alumni > AUPA > Media")
 * and logs metadata into the "Community_Files" spreadsheet tab.
 */
function uploadCommunityFileToDrive(data) {
  if (!data || (!data.base64Data && !data.dataUrl)) {
    return { status: "error", message: "Missing required file data or base64Data" };
  }

  try {
    var targetFolder = getProjectTargetMediaFolder("AUPA");

    // Ensure folder is viewable by anyone with the link
    try {
      targetFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {}

    var contentType = data.mimeType || "application/octet-stream";
    var rawBase64 = data.base64Data || data.dataUrl;
    if (rawBase64.indexOf(",") > -1) {
      rawBase64 = rawBase64.split(",")[1];
    }
    var decodedBytes = Utilities.base64Decode(rawBase64);
    var rawFileName = data.fileName || data.name || ("file_" + Date.now());
    var cleanFileName = rawFileName.replace(/[<>:"/\\|?*]/g, "_");
    var blob = Utilities.newBlob(decodedBytes, contentType, cleanFileName);

    var file = targetFolder.createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (fileShareErr) {}

    var fileId = file.getId();
    var fileSize = file.getSize();
    var formattedSize = formatByteSize(fileSize);

    // Google Drive direct CDN URL for images, view link for docs, direct download for all
    var viewUrl = (contentType.indexOf("image/") === 0)
      ? ("https://lh3.googleusercontent.com/d/" + fileId)
      : ("https://drive.google.com/file/d/" + fileId + "/view?usp=sharing");
    var downloadUrl = "https://drive.google.com/uc?export=download&id=" + fileId;
    var driveViewUrl = "https://drive.google.com/file/d/" + fileId + "/view?usp=sharing";

    var fileType = "doc";
    if (contentType.indexOf("image/") === 0) fileType = "image";
    else if (contentType.indexOf("audio/") === 0) fileType = "audio";

    // Record into Community_Files tab
    recordFileToCommunityFilesTab({
      fileId: fileId,
      fileName: cleanFileName,
      fileType: fileType,
      fileSize: formattedSize,
      uploaderName: data.uploaderName || data.authorName || "Community Member",
      alumnusId: data.alumnusId || "",
      category: data.category || "Community Discussion",
      discussionId: data.discussionId || data.threadId || "",
      viewUrl: viewUrl,
      downloadUrl: downloadUrl
    });

    return {
      status: "success",
      fileId: fileId,
      name: cleanFileName,
      type: fileType,
      mimeType: contentType,
      size: formattedSize,
      bytes: fileSize,
      url: viewUrl,
      downloadUrl: downloadUrl,
      driveViewUrl: driveViewUrl
    };
  } catch (err) {
    return { status: "error", message: "Failed to upload to Google Drive: " + err.toString() };
  }
}

/**
 * Formats byte size into human-readable string (KB, MB).
 */
function formatByteSize(bytes) {
  if (!bytes || bytes === 0) return "0 KB";
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1048576) return (bytes / 1024).toFixed(1) + " KB";
  return (bytes / 1048576).toFixed(2) + " MB";
}

/**
 * Records an uploaded file to the Community_Files spreadsheet tab.
 */
function recordFileToCommunityFilesTab(fileInfo) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Community_Files') || ss.getSheetByName('Community_Media');
    if (!sheet) {
      setupCommunityFilesTab();
      sheet = ss.getSheetByName('Community_Files') || ss.getSheetByName('Community_Media');
    }
    if (!sheet) return;

    var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
    var nowStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";

    var newRow = [
      fileInfo.fileId,
      nowStr,
      fileInfo.fileName,
      fileInfo.fileType.toUpperCase(),
      fileInfo.fileSize,
      fileInfo.uploaderName,
      fileInfo.alumnusId,
      fileInfo.category,
      fileInfo.discussionId,
      fileInfo.viewUrl,
      fileInfo.downloadUrl,
      "Active • Available on Drive"
    ];

    sheet.appendRow(newRow);
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 1, 1, newRow.length)
      .setFontFamily('Calibri').setFontSize(10).setFontWeight('normal')
      .setVerticalAlignment('middle').setWrap(false);
    sheet.setRowHeight(lastRow, 24);
  } catch (e) {
    console.error("Error logging to Community_Files tab:", e);
  }
}

/**
 * Creates / Sets up the "Community_Files" tab in AUPA_Database.
 */
function setupCommunityFilesTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Community_Files');
  if (!sheet) {
    sheet = ss.insertSheet('Community_Files');
  }

  // Title Banner
  sheet.getRange('A1:L1').merge();
  sheet.getRange('A1').setValue('AUPA • CEG ANNA UNIVERSITY PHYSICS ALUMNI COMMUNITY MEDIA & FILES VAULT')
    .setFontFamily('Calibri').setFontSize(14).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#0f172a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 35);

  sheet.getRange('A2:L2').merge();
  sheet.getRange('A2').setValue('Department of Physics, College of Engineering Guindy | Zero-Cost Cloud Storage (Google Drive: AUPA_Community_Media_Vault)')
    .setFontFamily('Calibri').setFontSize(10.5).setFontWeight('bold')
    .setFontColor('#0f172a').setBackground('#dbeafe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 24);

  // Return button / Navigation tip
  sheet.getRange('A3:C3').merge();
  sheet.getRange('A3').setValue('🔙 Return to Table of Contents')
    .setFontFamily('Calibri').setFontSize(10).setFontWeight('bold')
    .setFontColor('#0f172a').setBackground('#fef3c7')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.getRange('D3:L3').merge();
  sheet.getRange('D3').setValue('💡 All documents, pictures, and voice notes shared in Community Discussions are stored in Google Drive and cataloged here.')
    .setFontFamily('Calibri').setFontSize(9.5).setFontStyle('italic')
    .setFontColor('#0f172a').setBackground('#e0f2fe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(3, 24);

  // Headers (Row 5)
  var headers = [
    'File ID', 'Uploaded Timestamp (IST)', 'File Name', 'Media Type',
    'File Size', 'Uploader Name', 'Alumni ID', 'Discussion Category',
    'Discussion ID', 'Public View / Stream Link', 'Direct Download Link', 'Storage Status'
  ];
  sheet.getRange(5, 1, 1, headers.length).setValues([headers])
    .setFontFamily('Calibri').setFontSize(11).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#0f172a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeight(5, 28);

  sheet.setColumnWidth(1, 150); // File ID
  sheet.setColumnWidth(2, 160); // Timestamp
  sheet.setColumnWidth(3, 220); // File Name
  sheet.setColumnWidth(4, 100); // Type
  sheet.setColumnWidth(5, 100); // Size
  sheet.setColumnWidth(6, 180); // Uploader
  sheet.setColumnWidth(7, 130); // Alumni ID
  sheet.setColumnWidth(8, 180); // Category
  sheet.setColumnWidth(9, 130); // Discussion ID
  sheet.setColumnWidth(10, 260); // View Link
  sheet.setColumnWidth(11, 260); // Download Link
  sheet.setColumnWidth(12, 140); // Status

  sheet.setFrozenRows(5);
}

/**
 * Returns all active files cataloged in Community_Files tab.
 */
function getCommunityFilesList() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Community_Files') || ss.getSheetByName('Community_Media');
    if (!sheet) return { status: "success", files: [] };

    var values = sheet.getDataRange().getValues();
    if (values.length <= 5) return { status: "success", files: [] };

    var files = [];
    for (var r = 5; r < values.length; r++) {
      var row = values[r];
      if (!row || !row[0] || String(row[0]).startsWith("File ID")) continue;

      files.push({
        fileId: String(row[0]).trim(),
        timestamp: String(row[1]).trim(),
        fileName: String(row[2]).trim(),
        fileType: String(row[3]).trim().toLowerCase(),
        fileSize: String(row[4]).trim(),
        uploaderName: String(row[5]).trim(),
        alumnusId: String(row[6]).trim(),
        category: String(row[7]).trim(),
        discussionId: String(row[8]).trim(),
        viewUrl: String(row[9]).trim(),
        downloadUrl: String(row[10]).trim(),
        status: String(row[11]).trim()
      });
    }

    return { status: "success", count: files.length, files: files };
  } catch (err) {
    return { status: "error", message: err.toString(), files: [] };
  }
}

/**
 * Super Admin Purge Utility for Community Media Files.
 * Moves files in Google Drive to Trash to recover storage quota,
 * removes or flags rows in Community_Files tab, and clears attachments in Feedbacks tab.
 */
function purgeCommunityMediaFiles(data) {
  var filter = (data && data.filter) ? String(data.filter).toLowerCase() : "all";
  var purgedCount = 0;
  var purgedBytes = 0;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var filesSheet = ss.getSheetByName('Community_Files') || ss.getSheetByName('Community_Media');
  
  try {
    // 1. Process files in Community_Files tab
    if (filesSheet && filesSheet.getLastRow() > 5) {
      var numRows = filesSheet.getLastRow() - 5;
      var dataRange = filesSheet.getRange(6, 1, numRows, 12);
      var values = dataRange.getValues();
      var now = Date.now();
      var ninetyDaysMs = 90 * 24 * 60 * 60 * 1000;
      var rowsToKeep = [];

      for (var i = 0; i < values.length; i++) {
        var row = values[i];
        var fileId = String(row[0]).trim();
        var timestampStr = String(row[1]).trim();
        var fileType = String(row[3]).trim().toUpperCase();
        var fileSizeStr = String(row[4]).trim();
        
        var shouldPurge = false;
        if (filter === "all") {
          shouldPurge = true;
        } else if (filter === "voice_notes" && (fileType === "AUDIO" || fileType.indexOf("VOICE") !== -1)) {
          shouldPurge = true;
        } else if (filter === "old_90") {
          var fileDate = new Date(timestampStr).getTime();
          if (!isNaN(fileDate) && (now - fileDate > ninetyDaysMs)) {
            shouldPurge = true;
          }
        } else if (filter === "docs_large") {
          if (fileSizeStr.indexOf("MB") !== -1) {
            var mb = parseFloat(fileSizeStr);
            if (mb > 10) shouldPurge = true;
          }
        }

        if (shouldPurge && fileId) {
          try {
            var driveFile = DriveApp.getFileById(fileId);
            if (driveFile) {
              driveFile.setTrashed(true); // Move to trash in Google Drive to recover space
              purgedBytes += driveFile.getSize();
            }
          } catch (e) {}
          purgedCount++;
        } else {
          rowsToKeep.push(row);
        }
      }

      // Re-write remaining rows in Community_Files
      filesSheet.getRange(6, 1, Math.max(numRows, 1), 12).clearContent();
      if (rowsToKeep.length > 0) {
        filesSheet.getRange(6, 1, rowsToKeep.length, 12).setValues(rowsToKeep)
          .setFontFamily('Calibri').setFontSize(10).setVerticalAlignment('middle');
      }
    }

    // 2. Clear attachments in Feedbacks tab if filter === "all"
    if (filter === "all") {
      var fbSheet = ss.getSheetByName('Feedbacks') || ss.getSheetByName('Feedback');
      if (fbSheet && fbSheet.getLastRow() > 5) {
        var fbRows = fbSheet.getLastRow() - 5;
        var attRange = fbSheet.getRange(6, 14, fbRows, 1);
        var emptyAtts = [];
        for (var f = 0; f < fbRows; f++) emptyAtts.push([""]);
        attRange.setValues(emptyAtts);
      }
    }

    // 3. Log audit entry in Daily_Log
    var logSheet = ss.getSheetByName('Daily_Log');
    if (logSheet) {
      var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
      var nowStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST";
      var logId = "LOG-" + Utilities.formatDate(new Date(), timeZone, "yyyyMMdd") + "-" + String(Date.now()).slice(-4);
      logSheet.appendRow([
        logId,
        nowStr,
        "Super Admin",
        "Storage Maintenance",
        "AUPA_Community_Media_Vault",
        "Purged " + purgedCount + " media files from Google Drive (Filter: " + filter + "). Freed " + formatByteSize(purgedBytes) + " of space.",
        "Verified Completed"
      ]);
    }

    return {
      status: "success",
      purgedCount: purgedCount,
      purgedBytes: purgedBytes,
      formattedPurgedSize: formatByteSize(purgedBytes),
      filter: filter,
      message: "Successfully purged " + purgedCount + " media files. Google Drive storage cleared!"
    };
  } catch (err) {
    return { status: "error", message: "Error purging media: " + err.toString() };
  }
}

/**
 * Returns storage metrics from Community_Files and the Google Drive Vault.
 */
function getStorageStatistics() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Community_Files') || ss.getSheetByName('Community_Media');
    var totalFiles = 0;
    var photoCount = 0;
    var docCount = 0;
    var audioCount = 0;
    var totalBytes = 0;
    var folderUrl = "";

    try {
      var folders = DriveApp.getFoldersByName("AUPA_Community_Media_Vault");
      if (folders.hasNext()) {
        folderUrl = folders.next().getUrl();
      }
    } catch (e) {}

    if (sheet && sheet.getLastRow() > 5) {
      var values = sheet.getRange(6, 1, sheet.getLastRow() - 5, 12).getValues();
      totalFiles = values.length;
      for (var i = 0; i < values.length; i++) {
        var r = values[i];
        var type = String(r[3]).toUpperCase();
        var sizeStr = String(r[4]);
        if (type === "IMAGE") photoCount++;
        else if (type === "AUDIO") audioCount++;
        else docCount++;

        if (sizeStr.indexOf("KB") !== -1) totalBytes += parseFloat(sizeStr) * 1024;
        else if (sizeStr.indexOf("MB") !== -1) totalBytes += parseFloat(sizeStr) * 1048576;
      }
    }

    return {
      status: "success",
      totalFiles: totalFiles,
      photoCount: photoCount,
      docCount: docCount,
      audioCount: audioCount,
      totalBytes: totalBytes,
      formattedTotalSize: formatByteSize(totalBytes),
      folderUrl: folderUrl
    };
  } catch (err) {
    return { status: "error", message: err.toString() };
  }
}

/**
 * ==============================================================================
 * JOBS & CAREER OPPORTUNITIES MODULE (Job_Opportunities Tab)
 * ==============================================================================
 */
function setupJobOpportunitiesTab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Job_Opportunities');
  if (!sheet) {
    sheet = ss.insertSheet('Job_Opportunities');
  }
  if (sheet.getLastRow() >= 5) return sheet;

  sheet.getRange('A1:R1').merge();
  sheet.getRange('A1').setValue('ALUMNI JOBS, WALK-INS & CAREER OPPORTUNITIES (WITH BENEFITED COMMENTS)')
    .setFontFamily('Calibri').setFontSize(13).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#1e293b')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);

  sheet.getRange('A2:R2').merge();
  sheet.getRange('A2').setValue('All Alumni-Uploaded Flyers, Walk-In Notices, Referrals & Benefited Outcome Comments Synced Live')
    .setFontFamily('Calibri').setFontSize(10).setFontWeight('bold')
    .setFontColor('#0f172a').setBackground('#e0e7ff')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(2, 24);

  var headers = [
    'Entry ID', 'Timestamp (IST)', 'Entry Type', 'Parent Job ID',
    'Author Name', 'Author Batch', 'Job Title', 'Category / Outcome',
    'Company', 'Location', 'Description / Comment', 'Experience',
    'Qualification', 'Contact', 'Flyer Images JSON', 'Apply URL',
    'Event / Walk-In Date', 'Benefited Count'
  ];
  sheet.getRange(5, 1, 1, headers.length).setValues([headers])
    .setFontFamily('Calibri').setFontSize(10.5).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground('#0f172a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sheet.setRowHeight(5, 28);
  sheet.setFrozenRows(5);
  return sheet;
}

function handleJobAction(action, data) {
  if (!data) return { status: "error", message: "Missing job payload" };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Job_Opportunities') || setupJobOpportunitiesTab();
  var timeZone = Session.getScriptTimeZone() || "GMT+5:30";
  var nowStr = data.timestamp || (Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd HH:mm:ss") + " IST");

  if (action === "recordJob") {
    var jobId = data.id || ("JOB-" + String(Date.now()).slice(-6));
    var imgs = Array.isArray(data.images) ? JSON.stringify(data.images) : (data.imageUrl || "");
    sheet.appendRow([
      jobId, nowStr, "Job Opening", "",
      data.postedBy || "Alumnus", data.postedBatch || "",
      data.title || "", data.category || "full-time",
      data.company || "", data.location || "",
      data.description || "", data.experience || "",
      data.qualification || "", data.contact || "",
      imgs, data.applyUrl || "",
      data.eventDate || "", parseInt(data.benefitedCount, 10) || 1
    ]);
    return { status: "success", jobId: jobId, message: "Job opening saved to Job_Opportunities" };
  }

  if (action === "recordJobComment") {
    var cId = data.id || ("JCOM-" + String(Date.now()).slice(-6));
    sheet.appendRow([
      cId, nowStr, "Benefited Comment", data.jobId || "",
      data.authorName || "Alumni Member", data.authorBatch || "",
      "", data.outcome || "benefited",
      "", "", data.comment || "", "", "", "", "", "", "", 0
    ]);
    return { status: "success", commentId: cId, message: "Job comment saved to Job_Opportunities" };
  }

  if (action === "upvoteJob") {
    var targetId = data.id;
    var vals = sheet.getDataRange().getValues();
    for (var r = 5; r < vals.length; r++) {
      if (String(vals[r][0]).trim() === String(targetId).trim()) {
        var cur = parseInt(vals[r][17], 10) || 0;
        var nextVal = data.benefitedCount ? Math.max(cur, parseInt(data.benefitedCount, 10)) : (cur + 1);
        sheet.getRange(r + 1, 18).setValue(nextVal);
        return { status: "success", jobId: targetId, benefitedCount: nextVal };
      }
    }
    return { status: "not_found", jobId: targetId };
  }

  if (action === "deleteJob" || action === "deleteJobComment") {
    var delId = data.id;
    var values = sheet.getDataRange().getValues();
    for (var i = values.length - 1; i >= 5; i--) {
      if (String(values[i][0]).trim() === String(delId).trim() || (action === "deleteJob" && String(values[i][3]).trim() === String(delId).trim())) {
        sheet.deleteRow(i + 1);
      }
    }
    return { status: "success", deletedId: delId };
  }

  return { status: "error", message: "Unsupported job action" };
}

// ==========================================
// DIRECT GOOGLE DRIVE OFFLINE BACKUP SYNC
// (No Windows scheduled task required!)
// ==========================================

function getAupaDatabaseRootFolder() {
  var pathSegments = ["VIRA", "Apps", "Databases", "Alumni", "AUPA"];
  var cur = DriveApp.getRootFolder();
  for (var i = 0; i < pathSegments.length; i++) {
    var seg = pathSegments[i];
    var subs = cur.getFoldersByName(seg);
    cur = subs.hasNext() ? subs.next() : cur.createFolder(seg);
  }
  return cur;
}

function upsertDriveFile_(folder, fileName, blob) {
  var existing = folder.getFilesByName(fileName);
  var isBinary = (blob.getContentType() || '').indexOf('spreadsheetml') !== -1 || fileName.slice(-5).toLowerCase() === '.xlsx';
  if (existing.hasNext()) {
    var file = existing.next();
    if (isBinary) {
      var newFile = folder.createFile(blob.setName(fileName));
      try { file.setTrashed(true); } catch (e) {}
      return newFile;
    }
    file.setContent(blob.getDataAsString('UTF-8'));
    return file;
  }
  return folder.createFile(blob.setName(fileName));
}

function rowsToCsv_(values) {
  var lines = [];
  for (var r = 0; r < values.length; r++) {
    var cols = [];
    for (var c = 0; c < values[r].length; c++) {
      var v = values[r][c];
      var s = (v === null || v === undefined) ? '' : String(v);
      if (s.indexOf('"') !== -1 || s.indexOf(',') !== -1 || s.indexOf('\n') !== -1 || s.indexOf('\r') !== -1) {
        s = '"' + s.replace(/"/g, '""') + '"';
      }
      cols.push(s);
    }
    lines.push(cols.join(','));
  }
  return lines.join('\r\n');
}

/**
 * Exports AUPA_Database directly into My Drive > VIRA > Apps > Databases > Alumni > AUPA:
 *  - AUPA_Database_Offline.xlsx
 *  - offline-data/<SheetName>.csv
 *  - offline-data/last-sync.json
 * Google Drive for Desktop syncs these automatically to your local offline folder.
 */
function syncOfflineBackupToDrive() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetId = ss.getId();
  var rootFolder = getAupaDatabaseRootFolder();
  var offlineSubs = rootFolder.getFoldersByName('offline-data');
  var offlineFolder = offlineSubs.hasNext() ? offlineSubs.next() : rootFolder.createFolder('offline-data');

  // 1. Export full Excel (.xlsx) directly inside Google Drive
  var xlsxUrl = 'https://docs.google.com/spreadsheets/d/' + sheetId + '/export?format=xlsx';
  var token = ScriptApp.getOAuthToken();
  var xlsxResp = UrlFetchApp.fetch(xlsxUrl, {
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
  var xlsxBytes = 0;
  if (xlsxResp.getResponseCode() === 200) {
    var xlsxBlob = xlsxResp.getBlob().setName('AUPA_Database_Offline.xlsx');
    xlsxBytes = xlsxBlob.getBytes().length;
    upsertDriveFile_(rootFolder, 'AUPA_Database_Offline.xlsx', xlsxBlob);
  }

  // 2. Export every sheet tab as CSV inside offline-data/
  var sheets = ss.getSheets();
  var csvMeta = [];
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var tabName = sh.getName();
    var safeName = tabName.replace(/[\\\/:*?"<>|]/g, '_');
    var csvText = rowsToCsv_(sh.getDataRange().getDisplayValues());
    var csvBlob = Utilities.newBlob(csvText, 'text/csv; charset=utf-8', safeName + '.csv');
    upsertDriveFile_(offlineFolder, safeName + '.csv', csvBlob);
    csvMeta.push({ sheet: tabName, file: safeName + '.csv', bytes: csvBlob.getBytes().length });
  }

  // 3. Write sync metadata
  var tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
  var meta = {
    sheetId: sheetId,
    source: 'Google Apps Script (My Drive direct)',
    syncedAtUtc: new Date().toISOString(),
    syncedAtLocal: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'),
    xlsxFile: 'AUPA_Database_Offline.xlsx',
    xlsxBytes: xlsxBytes,
    csvSheets: csvMeta
  };
  var metaBlob = Utilities.newBlob(JSON.stringify(meta, null, 2), 'application/json', 'last-sync.json');
  upsertDriveFile_(offlineFolder, 'last-sync.json', metaBlob);

  return { status: 'success', sheets: csvMeta.length, xlsxBytes: xlsxBytes };
}

/**
 * Installs an automatic Google Apps Script trigger so every change to AUPA_Database
 * updates AUPA_Database_Offline.xlsx & CSV snapshots directly inside My Drive.
 * No local Windows scheduled task is needed.
 */
function installDriveOfflineSyncTrigger() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'syncOfflineBackupToDrive') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('syncOfflineBackupToDrive')
    .forSpreadsheet(ss)
    .onChange()
    .create();

  try {
    SpreadsheetApp.getUi().alert(
      'Auto Offline Sync Enabled',
      'AUPA_Database will now automatically update AUPA_Database_Offline.xlsx and offline-data/*.csv directly inside Google Drive whenever the spreadsheet changes. No Windows scheduled task is needed.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {}
}
