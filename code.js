/**
 * ============================================================================
 * GLOBAL CONFIGURATION
 * ============================================================================
 * Column Map (1-based) for each Section sheet - see COLS below, which is the
 * single source of truth. Column 25 is intentionally reserved/unused (kept
 * blank to match the sheet's own header row).
 *
 * Section sheets are NOT a hardcoded list - see getActiveSectionSheetNames()
 * below. Every spreadsheet tab counts as a Section except RESERVED_SHEET_NAMES
 * and LEGACY_SHEET_NAME, so registerNewSection() can add a brand-new one at
 * runtime with zero code changes or redeploys.
 * ============================================================================
 */
const COLS = {
  JOB_NO: 1,
  DATE: 2,
  SECTION_NAME: 3,
  STATION: 4,
  LOCO_NO: 5,
  LOCO_TYPE: 6,
  LOCO_SHED: 7,
  REPORTED_BY: 8,
  TIME_OF_ISSUE: 9,
  CAUSE: 10,
  DESC_FAILURE: 11,
  FAILURE_IN: 12,
  SHED_COL_L: 13,               // Any other Observation(s) in Loco
  SHED_COL_M: 14,                // Work Attention Details (Loco)
  SHED_COL_N: 15,                 // Brake Test
  STATION_TESTING: 16,             // Testing of Loco with Station Simulator/Section
  STATION_OBSERVATIONS: 17,         // Observations in Station
  STATION_WORK_ATTENTION: 18,        // Work Attention Details (Station)
  ATTENTION_DATE: 19,
  ATTENTION_TIME: 20,
  EMP_ID: 21,
  NAME: 22,
  DESIGNATION: 23,
  REMARKS: 24,
  // 25 reserved/unused
  REPORTED_TIMESTAMP: 26,
  LAST_UPDATED_TIMESTAMP: 27,
  LAST_UPDATED_BY: 28,
  NOTIFIED_FLAG: 29,
  ESCALATED_FLAG: 30,
  REMINDER_SENT_FLAG: 31
};
const TOTAL_COLUMNS = 31;
const GMAIL_SHEET_NAME = "Gmail";        // Station-based contacts (routes STCAS failures)
const GMAIL_SHED_SHEET_NAME = "Gmail_Shed"; // Loco Shed-based contacts (routes LTCAS failures)
const WORK_CLEARANCE_SHEET_NAME = "WorkClearance"; // Live engineer work windows (NMS board)
const WORK_TYPES_SHEET_NAME = "WorkTypes";         // User-extendable Work-Type options
// Never treated as a Section - keep every non-jobcard tab listed here. The two
// Work Clearance tabs normally live in their own spreadsheet (see
// getWorkClearanceSpreadsheet), but stay listed so they are still excluded when
// no separate spreadsheet is configured and they fall back to this one.
const RESERVED_SHEET_NAMES = [GMAIL_SHEET_NAME, GMAIL_SHED_SHEET_NAME, WORK_CLEARANCE_SHEET_NAME, WORK_TYPES_SHEET_NAME];
const LEGACY_SHEET_NAME = "Sheet1"; // Read-only: shown in case lists, never a save target or Section option
const DEFAULT_ESCALATION_MINUTES = 60;
const DEFAULT_REMINDER_PERCENT = 75; // Send a pre-escalation nudge at this % of the escalation threshold

/** Every spreadsheet tab that's a real, writable Section (excludes Gmail/Gmail_Shed/Sheet1). */
function getActiveSectionSheetNames() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheets()
    .map(function(sh) { return sh.getName(); })
    .filter(function(name) {
      return RESERVED_SHEET_NAMES.indexOf(name) === -1 && name !== LEGACY_SHEET_NAME;
    });
}

/** Active sections plus the legacy read-only sheet, for read-everything views (case list, PDF lookup). */
function getAllSectionSheetNames(ss) {
  var names = getActiveSectionSheetNames();
  if (ss.getSheetByName(LEGACY_SHEET_NAME)) names = names.concat([LEGACY_SHEET_NAME]);
  return names;
}

/** Exposed to the frontend to populate the Section dropdowns. */
function getSectionsList() {
  return getActiveSectionSheetNames();
}

/**
 * Registers a brand-new Section: clones an existing section sheet's column
 * layout, header row and formatting, renames it, and clears any copied case
 * data. Once created it's picked up automatically everywhere - dropdowns,
 * saving, escalation, PDF lookup - since sections are discovered dynamically.
 */
function registerNewSection(sectionName) {
  var trimmed = (sectionName || "").toString().trim();
  if (!trimmed) throw new Error("Section name is required.");
  if (trimmed.length > 50) throw new Error("Section name is too long (max 50 characters).");
  if (/[\[\]\*\?\/\\:]/.test(trimmed)) {
    throw new Error("Section name can't contain: [ ] * ? / \\ :");
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var existingNames = ss.getSheets().map(function(sh) { return sh.getName().toLowerCase(); });
    if (existingNames.indexOf(trimmed.toLowerCase()) !== -1) {
      throw new Error("A sheet named '" + trimmed + "' already exists.");
    }

    var activeSections = getActiveSectionSheetNames();
    var templateName = activeSections.indexOf("WR1") !== -1 ? "WR1" : activeSections[0];
    if (!templateName) throw new Error("No existing Section sheet found to use as a template.");
    var templateSheet = ss.getSheetByName(templateName);

    var newSheet = templateSheet.copyTo(ss);
    newSheet.setName(trimmed);

    // Keep the header row and column formatting from the template, clear any copied case data.
    var lastRow = newSheet.getLastRow();
    if (lastRow > 1) {
      var dataRange = newSheet.getRange(2, 1, lastRow - 1, Math.max(newSheet.getLastColumn(), TOTAL_COLUMNS));
      dataRange.clearContent();
      dataRange.setBackground(null);
    }

    return { message: "Section '" + trimmed + "' created.", sectionName: trimmed };
  } finally {
    lock.releaseLock();
  }
}

/** Every distinct Loco Shed already registered in "Gmail_Shed" - exposed to the frontend dropdown. */
function getLocoShedsList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(GMAIL_SHED_SHEET_NAME);
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values = sheet.getRange(2, 2, lastRow - 1, 1).getValues(); // Loco Shed column
  var seen = {};
  var sheds = [];
  values.forEach(function(row) {
    var shed = (row[0] || "").toString().trim();
    var key = shed.toLowerCase();
    if (shed && !seen[key]) {
      seen[key] = true;
      sheds.push(shed);
    }
  });
  return sheds;
}

/**
 * Registers a brand-new Loco Shed by appending a contact row to "Gmail_Shed".
 * Incharge Name + Mail 1 are required - a shed with no contact would silently
 * receive zero LTCAS notifications, which defeats the point of adding it.
 */
function registerNewLocoShed(shedName, inchargeName, mail1, mail2, mail3) {
  var trimmedShed = (shedName || "").toString().trim();
  if (!trimmedShed) throw new Error("Loco Shed name is required.");
  if (trimmedShed.length > 50) throw new Error("Loco Shed name is too long (max 50 characters).");

  var trimmedIncharge = (inchargeName || "").toString().trim();
  var trimmedMail1 = (mail1 || "").toString().trim();
  if (!trimmedIncharge || !trimmedMail1) {
    throw new Error("Incharge Name and Mail 1 are required.");
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(GMAIL_SHED_SHEET_NAME);
    if (!sheet) throw new Error("'" + GMAIL_SHED_SHEET_NAME + "' sheet not found.");

    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var existingSheds = sheet.getRange(2, 2, lastRow - 1, 1).getValues()
        .map(function(r) { return (r[0] || "").toString().trim().toLowerCase(); });
      if (existingSheds.indexOf(trimmedShed.toLowerCase()) !== -1) {
        throw new Error("Loco Shed '" + trimmedShed + "' is already registered.");
      }
    }

    var newRow = lastRow + 1;
    sheet.getRange(newRow, 1).setValue("-"); // Section Name column - not used for shed routing
    sheet.getRange(newRow, 2).setValue(trimmedShed);
    sheet.getRange(newRow, 3).setValue(trimmedIncharge);
    sheet.getRange(newRow, 4).setValue(trimmedMail1);
    sheet.getRange(newRow, 5).setValue((mail2 || "").toString().trim());
    sheet.getRange(newRow, 6).setValue((mail3 || "").toString().trim());

    return { message: "Loco Shed '" + trimmedShed + "' registered.", shedName: trimmedShed };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Serves the HTML interface to the web browser or sidebar.
 * Supports an optional ?job=<jobNo> query param so a notification's
 * "Actionable Link" can deep-link straight into a specific case.
 */
function doGet(e) {
  var jobParam = (e && e.parameter && e.parameter.job) ? e.parameter.job.toString().trim() : "";
  var template = HtmlService.createTemplateFromFile('index');
  template.initialJobNo = jobParam;
  return template.evaluate()
      .setTitle('KAVACH Attention Job Card')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1') // Essential for mobile
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Automatically creates the UI sidebar menu inside Google Sheets if needed.
 */
function openSidebar() {
  var htmlOutput = HtmlService.createHtmlOutputFromFile('index')
      .setTitle('KAVACH Job Cards - Live Feed')
      .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(htmlOutput);
}

function getJobCards() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var reportsList = [];
    var allSheetNames = getAllSectionSheetNames(ss);

    for (var s = 0; s < allSheetNames.length; s++) {
      var sheet = ss.getSheetByName(allSheetNames[s]);
      if (!sheet) continue;

      var lastRow = sheet.getLastRow();
      if (lastRow <= 1) continue;

      var dataRange = sheet.getRange(2, 1, lastRow - 1, TOTAL_COLUMNS);
      var values = dataRange.getDisplayValues();

      for (var i = 0; i < values.length; i++) {
        var row = values[i];
        if (!row || row.length < 1) continue;

        var jobNoStr = row[COLS.JOB_NO - 1] ? row[COLS.JOB_NO - 1].toString().trim() : "";
        if (!jobNoStr) continue;

        var report = {
          jobNo: jobNoStr,
          date: formatDate(row[COLS.DATE - 1]),
          sectionName: row[COLS.SECTION_NAME - 1] ? row[COLS.SECTION_NAME - 1].toString().trim() : "",
          Station: row[COLS.STATION - 1] ? row[COLS.STATION - 1].toString().trim() : "",
          locoNo: row[COLS.LOCO_NO - 1] ? row[COLS.LOCO_NO - 1].toString().trim() : "",
          locoType: row[COLS.LOCO_TYPE - 1] ? row[COLS.LOCO_TYPE - 1].toString().trim() : "",
          locoShed: row[COLS.LOCO_SHED - 1] ? row[COLS.LOCO_SHED - 1].toString().trim() : "",
          reportedBy: row[COLS.REPORTED_BY - 1] ? row[COLS.REPORTED_BY - 1].toString().trim() : "",
          timeOfIssue: formatTime(row[COLS.TIME_OF_ISSUE - 1]),
          cause: row[COLS.CAUSE - 1] ? row[COLS.CAUSE - 1].toString().trim() : "",
          descFailure: row[COLS.DESC_FAILURE - 1] ? row[COLS.DESC_FAILURE - 1].toString().trim() : "",
          ['Failure In']: row[COLS.FAILURE_IN - 1] ? row[COLS.FAILURE_IN - 1].toString().trim() : "",
          shedColL: row[COLS.SHED_COL_L - 1] ? row[COLS.SHED_COL_L - 1].toString().trim() : "",
          shedColM: row[COLS.SHED_COL_M - 1] ? row[COLS.SHED_COL_M - 1].toString().trim() : "",
          shedColN: row[COLS.SHED_COL_N - 1] ? row[COLS.SHED_COL_N - 1].toString().trim() : "",
          stationTesting: row[COLS.STATION_TESTING - 1] ? row[COLS.STATION_TESTING - 1].toString().trim() : "",
          stationObservations: row[COLS.STATION_OBSERVATIONS - 1] ? row[COLS.STATION_OBSERVATIONS - 1].toString().trim() : "",
          stationWorkAttention: row[COLS.STATION_WORK_ATTENTION - 1] ? row[COLS.STATION_WORK_ATTENTION - 1].toString().trim() : "",
          commonAttentionDate: formatDate(row[COLS.ATTENTION_DATE - 1]),
          commonAttentionTime: row[COLS.ATTENTION_TIME - 1] ? row[COLS.ATTENTION_TIME - 1].toString().trim() : "",
          commonEmpId: row[COLS.EMP_ID - 1] ? row[COLS.EMP_ID - 1].toString().trim() : "",
          commonName: row[COLS.NAME - 1] ? row[COLS.NAME - 1].toString().trim() : "",
          commonDesignation: row[COLS.DESIGNATION - 1] ? row[COLS.DESIGNATION - 1].toString().trim() : "",
          commonRemarks: row[COLS.REMARKS - 1] ? row[COLS.REMARKS - 1].toString().trim() : "",
          reportedTimestamp: row[COLS.REPORTED_TIMESTAMP - 1] ? row[COLS.REPORTED_TIMESTAMP - 1].toString().trim() : "",
          lastUpdatedTimestamp: row[COLS.LAST_UPDATED_TIMESTAMP - 1] ? row[COLS.LAST_UPDATED_TIMESTAMP - 1].toString().trim() : "",
          lastUpdatedBy: row[COLS.LAST_UPDATED_BY - 1] ? row[COLS.LAST_UPDATED_BY - 1].toString().trim() : "",
          notifiedFlag: row[COLS.NOTIFIED_FLAG - 1] ? row[COLS.NOTIFIED_FLAG - 1].toString().trim() : "",
          escalatedFlag: row[COLS.ESCALATED_FLAG - 1] ? row[COLS.ESCALATED_FLAG - 1].toString().trim() : "",
          reminderSentFlag: row[COLS.REMINDER_SENT_FLAG - 1] ? row[COLS.REMINDER_SENT_FLAG - 1].toString().trim() : ""
        };

        reportsList.push(report);
      }
    }

    // Sort numerically so they appear in correct order on the frontend
    reportsList.sort(function(a, b) { return parseInt(a.jobNo) - parseInt(b.jobNo); });
    return reportsList;
  } catch (err) {
    Logger.log("Error in getJobCards: " + err.toString());
    return [];
  }
}

/** True once Common Attention Date/Time/Emp ID are all filled - the sheet's own closing convention. */
function isClosedRecord(attDate, attTime, empId) {
  return !!(attDate && attTime && empId &&
            attDate.toString().trim() !== "" &&
            attTime.toString().trim() !== "" &&
            empId.toString().trim() !== "");
}

/** Scans all active sheets for the highest numeric Job No currently in use. */
function computeNextJobNo(ss) {
  var maxNo = 0;
  var activeSheetNames = getActiveSectionSheetNames();
  for (var s = 0; s < activeSheetNames.length; s++) {
    var sh = ss.getSheetByName(activeSheetNames[s]);
    if (!sh) continue;
    var lastRow = sh.getLastRow();
    if (lastRow <= 1) continue;
    var values = sh.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < values.length; i++) {
      var n = parseInt(values[i][0], 10);
      if (!isNaN(n) && n > maxNo) maxNo = n;
    }
  }
  return maxNo + 1;
}

function saveJobCard(formObject) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var targetSection = formObject.sectionName ? formObject.sectionName.toString().trim() : "Others";
    var targetSheet = ss.getSheetByName(targetSection);

    if (!targetSheet) {
      throw new Error("Target sheet '" + targetSection + "' does not exist. Please create it in your spreadsheet.");
    }

    if (!formObject.jobCardNo || formObject.jobCardNo.toString().trim() === "") {
      throw new Error("Job Card No is missing - please refresh and try again.");
    }

    // Advanced check to ignore all types of hidden empty/fake values
    function isFilled(val) {
     if (val === undefined || val === null) return false;
     var str = val.toString().trim().toLowerCase();
     var forbidden = ["", "select", "choose", "n/a", "na", "undefined", "null", "false", "0"];
     return !forbidden.includes(str);
    }

    var L_filled = isFilled(formObject.shedColL);
    var M_filled = isFilled(formObject.shedColM);
    var N_filled = isFilled(formObject.shedColN);
    var NDrop_filled = isFilled(formObject.shedColNDropdown);

    var ST_filled = isFilled(formObject.stationTesting);
    var SO_filled = isFilled(formObject.stationObservations);
    var SW_filled = isFilled(formObject.stationWorkAttention);

    var hasLocoAttention = L_filled || M_filled || N_filled || NDrop_filled;
    var hasStationAttention = ST_filled || SO_filled || SW_filled;

    var desigFilled = false;
    if (formObject.commonDestinationDropdown === "OTHERS") {
      desigFilled = isFilled(formObject.commonDestinationManual);
    } else {
      desigFilled = isFilled(formObject.commonDestinationDropdown);
    }

    var allCommonFilled = isFilled(formObject.commonAttentionDate) &&
                          isFilled(formObject.commonAttentionTime) &&
                          isFilled(formObject.commonEmpId) &&
                          isFilled(formObject.commonName) &&
                          desigFilled;
    if ((hasLocoAttention || hasStationAttention) && !allCommonFilled) {
      var debugMsg = "Please fill out all Common Attention Details (Date, Time, Emp ID, Name, Designation) " +
                      "because Loco or Station Attention fields have been filled in.";
      throw new Error(debugMsg);
    }

    // Locate the existing record across ALL sheets
    var targetJobNo = formObject.jobCardNo.toString().trim();

    var existingSheet = null;
    var existingRowIndex = -1;

    // Serialize the search+write critical section so two simultaneous "New Case"
    // submissions can never land on the same Job No (see computeNextJobNo above).
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {

    var activeSheetNames = getActiveSectionSheetNames();
    for (var s = 0; s < activeSheetNames.length; s++) {
      var sh = ss.getSheetByName(activeSheetNames[s]);
      if (!sh) continue;
      var lastRow = sh.getLastRow();
      if (lastRow > 1) {
        var values = sh.getRange(2, 1, lastRow - 1, 1).getValues();
        for (var i = 0; i < values.length; i++) {
          if (values[i][0] && values[i][0].toString().trim() === targetJobNo) {
            existingSheet = sh;
            existingRowIndex = i + 2;
            break;
          }
        }
      }
      if (existingRowIndex !== -1) break;
    }

    var isNewRecord = (existingRowIndex === -1);

    // Re-derive the authoritative next Job No under the lock, in case the client's
    // view was stale (e.g. two people opening "New Case" at nearly the same time).
    if (isNewRecord) {
      var authoritativeJobNo = computeNextJobNo(ss);
      if (parseInt(targetJobNo, 10) !== authoritativeJobNo) {
        targetJobNo = authoritativeJobNo.toString();
      }
    }

    // Preserve audit-trail values (reportedTimestamp, notifiedFlag, escalatedFlag, reminderSentFlag) across edits/migrations
    var preservedReportedTimestamp = null;
    var preservedNotifiedFlag = "";
    var preservedEscalatedFlag = "";
    var preservedReminderFlag = "";
    if (!isNewRecord) {
      var auditRange = existingSheet.getRange(existingRowIndex, COLS.REPORTED_TIMESTAMP, 1, 6).getValues()[0]; // REPORTED_TIMESTAMP..REMINDER_SENT_FLAG
      preservedReportedTimestamp = auditRange[0] || null;
      preservedNotifiedFlag = auditRange[3] ? auditRange[3].toString().trim() : "";
      preservedEscalatedFlag = auditRange[4] ? auditRange[4].toString().trim() : "";
      preservedReminderFlag = auditRange[5] ? auditRange[5].toString().trim() : "";
    }

    var targetRowIndex = -1;

    // Cross-sheet migration logic
    if (!isNewRecord) {
      if (existingSheet.getName() === targetSection) {
        targetRowIndex = existingRowIndex; // Update in place
      } else {
        existingSheet.deleteRow(existingRowIndex); // Delete from old sheet
        targetRowIndex = targetSheet.getLastRow() + 1; // Add to new sheet
      }
    } else {
      targetRowIndex = targetSheet.getLastRow() + 1; // Brand new record
    }

    var failureType = formObject['Failure In'] ? formObject['Failure In'].toString().trim() : "";

    targetSheet.getRange(targetRowIndex, COLS.JOB_NO).setValue(targetJobNo);
    targetSheet.getRange(targetRowIndex, COLS.DATE).setValue(formObject.date);
    targetSheet.getRange(targetRowIndex, COLS.SECTION_NAME).setValue(targetSection);

    // Cause dropdown ("Others" reveals a manual entry field) - only applies to STCAS/Common,
    // same visibility rule as Station.
    var causeDropdownVal = formObject.causeDropdown ? formObject.causeDropdown.toString().trim() : "";
    var finalCause = causeDropdownVal;
    if (causeDropdownVal === "Others") {
      finalCause = formObject.causeManual ? formObject.causeManual.toString().trim() : "";
    }

    // Station and Cause only apply to STCAS/Common; Loco No/Type/Shed only to LTCAS/Common.
    if (failureType === "LTCAS") {
      targetSheet.getRange(targetRowIndex, COLS.STATION).setValue("");
      targetSheet.getRange(targetRowIndex, COLS.CAUSE).setValue("");
    } else {
      targetSheet.getRange(targetRowIndex, COLS.STATION).setValue(formObject.Station);
      targetSheet.getRange(targetRowIndex, COLS.CAUSE).setValue(finalCause);
    }
    if (failureType === "STCAS") {
      targetSheet.getRange(targetRowIndex, COLS.LOCO_NO).setValue("");
      targetSheet.getRange(targetRowIndex, COLS.LOCO_TYPE).setValue("");
      targetSheet.getRange(targetRowIndex, COLS.LOCO_SHED).setValue("");
    } else {
      targetSheet.getRange(targetRowIndex, COLS.LOCO_NO).setValue(formObject.locoNo);
      targetSheet.getRange(targetRowIndex, COLS.LOCO_TYPE).setValue(formObject.locoType);
      targetSheet.getRange(targetRowIndex, COLS.LOCO_SHED).setValue(formObject.locoShed);
    }

    targetSheet.getRange(targetRowIndex, COLS.REPORTED_BY).setValue(formObject.reportedBy);
    targetSheet.getRange(targetRowIndex, COLS.TIME_OF_ISSUE).setValue(formObject.timeOfIssue);
    targetSheet.getRange(targetRowIndex, COLS.DESC_FAILURE).setValue(formObject.descFailure);
    targetSheet.getRange(targetRowIndex, COLS.FAILURE_IN).setValue(failureType);

    if (failureType === "STCAS") {
      targetSheet.getRange(targetRowIndex, COLS.SHED_COL_L).setValue("");
      targetSheet.getRange(targetRowIndex, COLS.SHED_COL_M).setValue("");
      targetSheet.getRange(targetRowIndex, COLS.SHED_COL_N).setValue("");
    } else {
      targetSheet.getRange(targetRowIndex, COLS.SHED_COL_L).setValue(formObject.shedColL);
      targetSheet.getRange(targetRowIndex, COLS.SHED_COL_M).setValue(formObject.shedColM);
      var brakeValue = formObject.shedColNDropdown;
      if (brakeValue === "OTHERS") brakeValue = formObject.shedColN;
      targetSheet.getRange(targetRowIndex, COLS.SHED_COL_N).setValue(brakeValue);
    }

    if (failureType === "LTCAS") {
      targetSheet.getRange(targetRowIndex, COLS.STATION_TESTING).setValue("");
      targetSheet.getRange(targetRowIndex, COLS.STATION_OBSERVATIONS).setValue("");
      targetSheet.getRange(targetRowIndex, COLS.STATION_WORK_ATTENTION).setValue("");
    } else {
      targetSheet.getRange(targetRowIndex, COLS.STATION_TESTING).setValue(formObject.stationTesting);
      targetSheet.getRange(targetRowIndex, COLS.STATION_OBSERVATIONS).setValue(formObject.stationObservations);
      targetSheet.getRange(targetRowIndex, COLS.STATION_WORK_ATTENTION).setValue(formObject.stationWorkAttention);
    }

    var attDate = formObject.commonAttentionDate;
    var attTime = formObject.commonAttentionTime;
    var empId = formObject.commonEmpId;

    targetSheet.getRange(targetRowIndex, COLS.ATTENTION_DATE).setValue(attDate);
    targetSheet.getRange(targetRowIndex, COLS.ATTENTION_TIME).setValue(attTime);
    targetSheet.getRange(targetRowIndex, COLS.EMP_ID).setValue(empId);
    targetSheet.getRange(targetRowIndex, COLS.NAME).setValue(formObject.commonName);
    targetSheet.getRange(targetRowIndex, COLS.REMARKS).setValue(formObject.commonRemarks);

    // --- Designation dropdown (Common Attention Details) ---
    // Simple dropdown: Service Engineer / Service Fitter / Service Technician / manual text.
    var destinationDropdown = formObject.commonDestinationDropdown ? formObject.commonDestinationDropdown.toString().trim() : "";
    var finalDestination = destinationDropdown;
    if (destinationDropdown === "OTHERS") {
      finalDestination = formObject.commonDestinationManual ? formObject.commonDestinationManual.toString().trim() : "";
    }
    targetSheet.getRange(targetRowIndex, COLS.DESIGNATION).setValue(finalDestination);

    // --- Automatic Audit Trail ---
    var now = new Date();
    var reportedTimestamp = isNewRecord ? now : (preservedReportedTimestamp || now);
    var currentUser = "";
    try { currentUser = Session.getActiveUser().getEmail() || ""; } catch (e) { currentUser = ""; }
    var updatedBy = currentUser || empId || formObject.reportedBy || "unknown";

    // Generate the current time in Indian Standard Time (IST)
    var currentTime = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd/MM/yyyy HH:mm:ss");

    // Save Reported Timestamp ONLY if it is currently empty
    var existingReportedTime = targetSheet.getRange(targetRowIndex, COLS.REPORTED_TIMESTAMP).getValue();
    if (!existingReportedTime) {
      targetSheet.getRange(targetRowIndex, COLS.REPORTED_TIMESTAMP).setValue(currentTime);
    }

    // Save Last Updated Timestamp EVERY time a save happens
    targetSheet.getRange(targetRowIndex, COLS.LAST_UPDATED_TIMESTAMP).setValue(currentTime);
    targetSheet.getRange(targetRowIndex, COLS.LAST_UPDATED_BY).setValue(updatedBy);
    targetSheet.getRange(targetRowIndex, COLS.ESCALATED_FLAG).setValue(preservedEscalatedFlag); // preserved
    targetSheet.getRange(targetRowIndex, COLS.REMINDER_SENT_FLAG).setValue(preservedReminderFlag); // preserved

    // Row highlight reflects the sheet's own "attention completed" convention
    var rowRange = targetSheet.getRange(targetRowIndex, 1, 1, TOTAL_COLUMNS);
    if (isClosedRecord(attDate, attTime, empId)) {
      rowRange.setBackground("#E2F0D9");
    } else {
      rowRange.setBackground(null);
    }

    } finally {
      lock.releaseLock();
    }

    // --- Intelligent Notification Engine ---
    // Send the initial failure alert only once, the first time a case is created.
    var notifiedFlag = preservedNotifiedFlag;
    if (isNewRecord) {
      var reportForMail = {
        jobNo: targetJobNo, date: formObject.date, timeOfIssue: formObject.timeOfIssue,
        sectionName: targetSection,
        Station: (failureType === "LTCAS") ? "" : formObject.Station,
        locoNo: (failureType === "STCAS") ? "" : formObject.locoNo,
        locoType: (failureType === "STCAS") ? "" : formObject.locoType,
        locoShed: (failureType === "STCAS") ? "" : formObject.locoShed,
        reportedBy: formObject.reportedBy,
        'Failure In': failureType, descFailure: formObject.descFailure,
        cause: (failureType === "LTCAS") ? "" : finalCause
      };
      try {
        sendFailureNotification(reportForMail);
        notifiedFlag = "Y";
      } catch (err) {
        Logger.log("Notification dispatch failed for job " + targetJobNo + ": " + err.toString());
        notifiedFlag = "FAILED";
      }
    }
    targetSheet.getRange(targetRowIndex, COLS.NOTIFIED_FLAG).setValue(notifiedFlag);

    return { message: "Record saved successfully to " + targetSection + "!" };

  } catch (err) {
    Logger.log("saveJobCard error: " + err.toString());
    throw new Error(err.message || err.toString());
  }
}

function getJobCardDetails(jobCardNo) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var activeSheetNames = getActiveSectionSheetNames();

  for (var s = 0; s < activeSheetNames.length; s++) {
    var sheet = ss.getSheetByName(activeSheetNames[s]);
    if (!sheet) continue;

    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var data = sheet.getRange(2, 1, lastRow - 1, TOTAL_COLUMNS).getValues();
      for (var i = 0; i < data.length; i++) {
        if (data[i][0].toString().trim() === jobCardNo.toString().trim()) {
          return {
            jobCardNo: data[i][COLS.JOB_NO - 1], date: data[i][COLS.DATE - 1], sectionName: data[i][COLS.SECTION_NAME - 1],
            Station: data[i][COLS.STATION - 1], locoNo: data[i][COLS.LOCO_NO - 1], locoType: data[i][COLS.LOCO_TYPE - 1],
            locoShed: data[i][COLS.LOCO_SHED - 1], reportedBy: data[i][COLS.REPORTED_BY - 1], timeOfIssue: data[i][COLS.TIME_OF_ISSUE - 1],
            cause: data[i][COLS.CAUSE - 1],
            descFailure: data[i][COLS.DESC_FAILURE - 1], 'Failure In': data[i][COLS.FAILURE_IN - 1], shedColL: data[i][COLS.SHED_COL_L - 1],
            shedColM: data[i][COLS.SHED_COL_M - 1], shedColN: data[i][COLS.SHED_COL_N - 1], stationTesting: data[i][COLS.STATION_TESTING - 1],
            stationObservations: data[i][COLS.STATION_OBSERVATIONS - 1], stationWorkAttention: data[i][COLS.STATION_WORK_ATTENTION - 1],
            commonAttentionDate: data[i][COLS.ATTENTION_DATE - 1], commonAttentionTime: data[i][COLS.ATTENTION_TIME - 1],
            commonEmpId: data[i][COLS.EMP_ID - 1], commonName: data[i][COLS.NAME - 1], commonDesignation: data[i][COLS.DESIGNATION - 1],
            commonRemarks: data[i][COLS.REMARKS - 1],
            reportedTimestamp: data[i][COLS.REPORTED_TIMESTAMP - 1], lastUpdatedTimestamp: data[i][COLS.LAST_UPDATED_TIMESTAMP - 1],
            lastUpdatedBy: data[i][COLS.LAST_UPDATED_BY - 1], notifiedFlag: data[i][COLS.NOTIFIED_FLAG - 1], escalatedFlag: data[i][COLS.ESCALATED_FLAG - 1],
            reminderSentFlag: data[i][COLS.REMINDER_SENT_FLAG - 1]
          };
        }
      }
    }
  }
  return null;
}

/**
 * ============================================================================
 * INTELLIGENT NOTIFICATION ENGINE
 * ============================================================================
 * Two contact sheets, one per failure tag (STCAS = Stations, LTCAS = Loco Sheds):
 *
 * "Gmail" (Station contacts) columns:
 *   Section Name | Station Name | Station | Incharge Name | Mail 1 | Mail 2 | Mail 3
 *   Routing Logic: matches on Section Name + (Station Name or Station).
 *
 * "Gmail_Shed" (Loco Shed contacts) columns:
 *   Section Name | Loco Shed | Incharge Name | Mail 1 | Mail 2 | Mail 3
 *   Routing Logic: matches on Loco Shed ONLY. Section Name in this sheet is
 *   not used for matching (a shed name is routing-unique on its own) - it's
 *   fine to leave it as "-" throughout, as already done in this sheet.
 *
 * sendFailureNotification() picks the sheet based on the case's "Failure In"
 * tag: LTCAS -> Gmail_Shed, STCAS (or anything else) -> Gmail.
 * Add new rows to either sheet at any time - no code changes required.
 * ============================================================================
 */
function getNotificationEmails(sectionName, station) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(GMAIL_SHEET_NAME);
  if (!sheet) {
    Logger.log("'" + GMAIL_SHEET_NAME + "' sheet not found. Skipping notification routing.");
    return [];
  }
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  var emails = [];
  var secNorm = (sectionName || "").toString().trim().toLowerCase();
  var stationNorm = (station || "").toString().trim().toLowerCase();

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var rowSection = (row[0] || "").toString().trim().toLowerCase();
    if (rowSection === "" || rowSection !== secNorm) continue;
    // Skip the reserved "Control Office" escalation-only row here
    if (rowSection === "control office" || rowSection === "control") continue;

    var rowStationName = (row[1] || "").toString().trim().toLowerCase();
    var rowStation = (row[2] || "").toString().trim().toLowerCase();

    var stationMatches = (rowStationName === "" && rowStation === "") ||
                          (rowStationName !== "" && rowStationName === stationNorm) ||
                          (rowStation !== "" && rowStation === stationNorm);
    if (!stationMatches) continue;

    [row[4], row[5], row[6]].forEach(function(m) {
      var email = (m || "").toString().trim();
      if (email && emails.indexOf(email) === -1) emails.push(email);
    });
  }
  return emails;
}

/**
 * Loco Shed contact lookup - reads the "Gmail_Shed" sheet and matches on
 * Loco Shed ONLY (Section Name in that sheet is not used for matching; it's
 * fine for that column to say "-" throughout, as the sheet already does).
 * Used for LTCAS failures instead of the Station-based "Gmail" sheet.
 */
function getShedNotificationEmails(locoShed) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(GMAIL_SHED_SHEET_NAME);
  if (!sheet) {
    Logger.log("'" + GMAIL_SHED_SHEET_NAME + "' sheet not found. Skipping shed notification routing.");
    return [];
  }
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var shedNorm = (locoShed || "").toString().trim().toLowerCase();
  if (!shedNorm) return [];

  var data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var emails = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var rowShed = (row[1] || "").toString().trim().toLowerCase();
    if (rowShed === "" || rowShed !== shedNorm) continue;

    [row[3], row[4], row[5]].forEach(function(m) {
      var email = (m || "").toString().trim();
      if (email && emails.indexOf(email) === -1) emails.push(email);
    });
  }
  return emails;
}

/**
 * Special reserved contacts for the Escalation Matrix. Add a row to the
 * "Gmail" sheet with Section Name = "CONTROL OFFICE" and fill Mail 1/2/3.
 */
function getControlOfficeEmails() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(GMAIL_SHEET_NAME);
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var data = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  var emails = [];
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var sectionVal = (row[0] || "").toString().trim().toUpperCase();
    if (sectionVal === "CONTROL OFFICE" || sectionVal === "CONTROL") {
      [row[4], row[5], row[6]].forEach(function(m) {
        var email = (m || "").toString().trim();
        if (email && emails.indexOf(email) === -1) emails.push(email);
      });
    }
  }
  return emails;
}

/**
 * Shared routing resolver used by both the initial failure alert and the
 * pre-escalation reminder: LTCAS -> Gmail_Shed (by Loco Shed), everything
 * else -> Gmail (by Station).
 */
function resolveCaseRecipients(sectionName, station, locoShed, failureType) {
  var isShedRouted = (failureType || "").toString().trim().toUpperCase() === "LTCAS";
  return {
    isShedRouted: isShedRouted,
    recipients: isShedRouted
      ? getShedNotificationEmails(locoShed)
      : getNotificationEmails(sectionName, station)
  };
}

function sendFailureNotification(report) {
  var failureType = report['Failure In'];
  var routed = resolveCaseRecipients(report.sectionName, report.Station, report.locoShed, failureType);
  var isShedRouted = routed.isShedRouted;
  var recipients = routed.recipients;

  if (!recipients || recipients.length === 0) {
    var matchLabel = isShedRouted ? ("Loco Shed: " + report.locoShed) : ("Station: " + report.Station);
    Logger.log("No matching '" + (isShedRouted ? GMAIL_SHED_SHEET_NAME : GMAIL_SHEET_NAME) + "' contacts for Section: " + report.sectionName + " / " + matchLabel);
    return;
  }

  var webAppUrl = "";
  try { webAppUrl = ScriptApp.getService().getUrl(); } catch (e) { webAppUrl = ""; }
  var jobLink = webAppUrl ? (webAppUrl + "?job=" + encodeURIComponent(report.jobNo)) : "";

  var subject = "KAVACH Failure Alert - Job Card #" + report.jobNo + " [" + report.sectionName + " / " + report.Station + "]";

  var body =
    "A new failure case has been reported and requires attention.\n\n" +
    "----------------------------------------\n" +
    "INITIAL FAILURE REPORT\n" +
    "----------------------------------------\n" +
    "Job Card No     : " + report.jobNo + "\n" +
    "Date            : " + report.date + "\n" +
    "Time of Issue   : " + report.timeOfIssue + "\n" +
    "Section Name    : " + report.sectionName + "\n" +
    "Station         : " + report.Station + "\n" +
    "Loco No         : " + report.locoNo + "\n" +
    "Loco Type       : " + report.locoType + "\n" +
    "Loco Shed       : " + report.locoShed + "\n" +
    "Reported By     : " + report.reportedBy + "\n" +
    "Failure In      : " + report['Failure In'] + "\n" +
    (report.cause ? ("Cause           : " + report.cause + "\n") : "") +
    "Description     : " + report.descFailure + "\n" +
    "----------------------------------------\n\n" +
    (jobLink ? ("Open this case directly in the web app:\n" + jobLink + "\n\n") : "") +
    "This is an automated notification from the KAVACH Attention Job Card System.";

  GmailApp.sendEmail(recipients[0], subject, body, {
    cc: recipients.slice(1).join(","),
    name: "KAVACH Alert System"
  });
}

/**
 * Pre-escalation nudge to whoever is already handling the case (same Station/Shed
 * routing as the initial alert) - a heads-up before it escalates to Control Office.
 */
function sendPreEscalationReminder(row, jobNo, jobLink, elapsedMinutes) {
  var sectionName = row[COLS.SECTION_NAME - 1], station = row[COLS.STATION - 1],
      locoShed = row[COLS.LOCO_SHED - 1], failureType = row[COLS.FAILURE_IN - 1];
  var routed = resolveCaseRecipients(sectionName, station, locoShed, failureType);
  if (!routed.recipients || routed.recipients.length === 0) return false;

  var subject = "REMINDER: Job Card #" + jobNo + " still open (" + Math.round(elapsedMinutes) + " min) [" + sectionName + " / " + (routed.isShedRouted ? locoShed : station) + "]";
  var body = "This case is approaching the escalation threshold and still needs attention.\n\n" +
             "Job Card No : " + jobNo + "\n" +
             "Section     : " + sectionName + "\n" +
             (routed.isShedRouted ? ("Loco Shed    : " + locoShed + "\n") : ("Station     : " + station + "\n")) +
             "Loco No     : " + row[COLS.LOCO_NO - 1] + "\n" +
             "Open For    : " + Math.round(elapsedMinutes) + " minutes\n\n" +
             (jobLink ? ("Open this case:\n" + jobLink + "\n\n") : "") +
             "This is an automated reminder from the KAVACH Attention Job Card System.";
  try {
    GmailApp.sendEmail(routed.recipients[0], subject, body, { cc: routed.recipients.slice(1).join(","), name: "KAVACH Alert System" });
    return true;
  } catch (err) {
    Logger.log("Reminder email failed for job " + jobNo + ": " + err.toString());
    return false;
  }
}

/**
 * ============================================================================
 * ESCALATION MATRIX
 * ============================================================================
 * If a case remains open (not yet closed via Common Attention Details):
 *  - at DEFAULT_REMINDER_PERCENT of the threshold, a reminder nudges the same
 *    Station/Shed contacts that got the initial alert (once per case).
 *  - at 100% of the threshold, an escalation alert goes to "Control Office".
 *
 * SETUP (one-time, manual): open this project in the Apps Script editor,
 * select "installEscalationTrigger" from the function dropdown, and click
 * Run. This schedules checkEscalations() to run automatically every 15 min.
 * ============================================================================
 */
function checkEscalations() {
  var props = PropertiesService.getScriptProperties();
  var thresholdMinutes = parseInt(props.getProperty('ESCALATION_MINUTES'), 10);
  if (isNaN(thresholdMinutes) || thresholdMinutes <= 0) thresholdMinutes = DEFAULT_ESCALATION_MINUTES;

  var reminderPercent = parseInt(props.getProperty('REMINDER_PERCENT'), 10);
  if (isNaN(reminderPercent) || reminderPercent <= 0 || reminderPercent >= 100) reminderPercent = DEFAULT_REMINDER_PERCENT;
  var reminderMinutes = thresholdMinutes * (reminderPercent / 100);

  var controlEmails = getControlOfficeEmails();
  if (controlEmails.length === 0) {
    Logger.log("No Control Office contacts configured (add a 'Gmail' sheet row with Section Name = 'CONTROL OFFICE'). Skipping escalation check.");
    return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var webAppUrl = "";
  try { webAppUrl = ScriptApp.getService().getUrl(); } catch (e) { webAppUrl = ""; }
  var now = new Date();
  var activeSheetNames = getActiveSectionSheetNames();

  for (var s = 0; s < activeSheetNames.length; s++) {
    var sheet = ss.getSheetByName(activeSheetNames[s]);
    if (!sheet) continue;
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) continue;

    var data = sheet.getRange(2, 1, lastRow - 1, TOTAL_COLUMNS).getValues();

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      var jobNo = row[COLS.JOB_NO - 1];
      if (!jobNo) continue;

      var closed = isClosedRecord(row[COLS.ATTENTION_DATE - 1], row[COLS.ATTENTION_TIME - 1], row[COLS.EMP_ID - 1]);
      var reportedTs = row[COLS.REPORTED_TIMESTAMP - 1];
      var escalatedFlag = (row[COLS.ESCALATED_FLAG - 1] || "").toString().trim();
      var reminderSentFlag = (row[COLS.REMINDER_SENT_FLAG - 1] || "").toString().trim();

      if (closed || escalatedFlag === "Y") continue;
      if (!(reportedTs instanceof Date)) continue;

      var elapsedMinutes = (now.getTime() - reportedTs.getTime()) / 60000;
      var jobLink = webAppUrl ? (webAppUrl + "?job=" + encodeURIComponent(jobNo)) : "";

      if (elapsedMinutes >= thresholdMinutes) {
        var subject = "ESCALATION: Job Card #" + jobNo + " pending " + Math.round(elapsedMinutes) + " min [" + row[COLS.SECTION_NAME - 1] + " / " + row[COLS.STATION - 1] + "]";
        var body = "The following case has remained open beyond the allowed time (" +
                    thresholdMinutes + " min) and requires Control Office attention.\n\n" +
                    "Job Card No : " + jobNo + "\n" +
                    "Section     : " + row[COLS.SECTION_NAME - 1] + "\n" +
                    "Station     : " + row[COLS.STATION - 1] + "\n" +
                    "Loco No     : " + row[COLS.LOCO_NO - 1] + "\n" +
                    "Reported On : " + reportedTs + "\n\n" +
                    (jobLink ? ("Open this case:\n" + jobLink + "\n\n") : "") +
                    "This is an automated escalation from the KAVACH Attention Job Card System.";
        try {
          GmailApp.sendEmail(controlEmails[0], subject, body, { cc: controlEmails.slice(1).join(","), name: "KAVACH Escalation System" });
          sheet.getRange(i + 2, COLS.ESCALATED_FLAG).setValue("Y"); // mark escalated so we don't spam
        } catch (err) {
          Logger.log("Escalation email failed for job " + jobNo + ": " + err.toString());
        }
      } else if (elapsedMinutes >= reminderMinutes && reminderSentFlag !== "Y") {
        if (sendPreEscalationReminder(row, jobNo, jobLink, elapsedMinutes)) {
          sheet.getRange(i + 2, COLS.REMINDER_SENT_FLAG).setValue("Y"); // mark reminded so we don't spam
        }
      }
    }
  }
}

/** Run once manually (Apps Script editor > select function > Run) to enable auto-escalation. */
function installEscalationTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'checkEscalations') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('checkEscalations')
    .timeBased()
    .everyMinutes(15)
    .create();
  Logger.log("Escalation trigger installed. checkEscalations() will run automatically every 15 minutes.");
}

/** Optional helper to change the escalation threshold (in minutes) from the Apps Script editor console. */
function setEscalationThresholdMinutes(minutes) {
  PropertiesService.getScriptProperties().setProperty('ESCALATION_MINUTES', minutes.toString());
  Logger.log("Escalation threshold set to " + minutes + " minutes.");
}

/** Optional helper to change when the pre-escalation reminder fires (% of the threshold, 1-99). */
function setReminderPercent(percent) {
  PropertiesService.getScriptProperties().setProperty('REMINDER_PERCENT', percent.toString());
  Logger.log("Reminder percent set to " + percent + "%.");
}

/**
 * ============================================================================
 * ACCESS CONTROL - HQ Override Password
 * ============================================================================
 * Gates editing a CLOSED case and downloading its PDF to the selected HQ team.
 * Verified here (server-side) so the real password is never sent to the
 * browser - only a true/false result is. Change it any time from the Apps
 * Script editor console via setOverridePassword("newPassword").
 * ============================================================================
 */
var DEFAULT_OVERRIDE_PASSWORD = "Medh@9999";
var OWNER_EMAIL = "tcas.team7@gmail.com"; // Only this account may change the override password

function verifyOverridePassword(candidate) {
  var expected = PropertiesService.getScriptProperties().getProperty('OVERRIDE_PASSWORD') || DEFAULT_OVERRIDE_PASSWORD;
  return (candidate || "").toString() === expected;
}

/** Run once manually (Apps Script editor > select function > Run) to set the HQ override password. */
function setOverridePassword(newPassword) {
  PropertiesService.getScriptProperties().setProperty('OVERRIDE_PASSWORD', newPassword.toString());
  Logger.log("Override password updated.");
}

/**
 * In-app password change - callable only by OWNER_EMAIL. Requires the current
 * password so a compromised/shared session still can't silently change it.
 */
function changeOverridePassword(currentPassword, newPassword) {
  var callerEmail = "";
  try { callerEmail = Session.getActiveUser().getEmail() || ""; } catch (e) { callerEmail = ""; }

  if (callerEmail.toLowerCase() !== OWNER_EMAIL.toLowerCase()) {
    throw new Error("Only the account owner (" + OWNER_EMAIL + ") can change this password.");
  }
  if (!verifyOverridePassword(currentPassword)) {
    throw new Error("Current password is incorrect.");
  }
  var trimmed = (newPassword || "").toString().trim();
  if (trimmed.length < 4) {
    throw new Error("New password must be at least 4 characters.");
  }

  setOverridePassword(trimmed);
  return { message: "Password updated successfully." };
}

function generateJobCardPDF(jobNo) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rowData = null;
  var allSheetNames = getAllSectionSheetNames(ss);

  for (var s = 0; s < allSheetNames.length; s++) {
    var sheet = ss.getSheetByName(allSheetNames[s]);
    if (!sheet) continue;

    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      var values = sheet.getRange(2, 1, lastRow - 1, TOTAL_COLUMNS).getDisplayValues();
      for (var i = 0; i < values.length; i++) {
        if (values[i][0].toString().trim() === jobNo.toString().trim()) {
          rowData = values[i];
          break;
        }
      }
    }
    if (rowData) break;
  }

  if (!rowData) throw new Error("Job Card record not found.");

  var dateFormatted = formatDate(rowData[COLS.DATE - 1]);
  var timeOfIssueFormatted = formatTime(rowData[COLS.TIME_OF_ISSUE - 1]);
  var attDateFormatted = formatDate(rowData[COLS.ATTENTION_DATE - 1]);
  var attTimeFormatted = formatTime(rowData[COLS.ATTENTION_TIME - 1]);
  var closedLabel = isClosedRecord(rowData[COLS.ATTENTION_DATE - 1], rowData[COLS.ATTENTION_TIME - 1], rowData[COLS.EMP_ID - 1]) ? "CLOSED" : "OPEN";

  var htmlContent = `
    <html>
    <head>
      <style>
        body { font-family: Arial, Helvetica, sans-serif; margin: 28px; color: #1a1a1a; }
        .header { display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2px solid #1a1a1a; padding-bottom: 12px; margin-bottom: 22px; }
        .title { font-size: 20px; font-weight: bold; color: #1a1a1a; text-transform: uppercase; letter-spacing: 0.5px; }
        .subtitle { font-size: 11px; color: #6b7280; margin-top: 3px; }
        .status-badge { font-weight: bold; padding: 5px 14px; border-radius: 3px; font-size: 11px; letter-spacing: 0.5px; display: inline-block; }
        .status-closed { background-color: #1a1a1a; color: #ffffff; }
        .status-open { background-color: #ffffff; color: #1a1a1a; border: 1.5px solid #1a1a1a; }
        table { width: 100%; border-collapse: collapse; margin-bottom: 18px; }
        th, td { border: 1px solid #d1d5db; padding: 8px 10px; text-align: left; font-size: 12px; }
        th { background-color: #f3f4f6; font-weight: bold; color: #374151; width: 32%; }
        td { color: #1a1a1a; }
        .section-title { font-size: 12px; font-weight: bold; color: #ffffff; background-color: #374151; padding: 6px 10px; margin-top: 18px; margin-bottom: 8px; text-transform: uppercase; letter-spacing: 0.5px; }
        .footer { margin-top: 24px; padding-top: 10px; border-top: 1px solid #d1d5db; font-size: 10px; color: #9ca3af; display: flex; justify-content: space-between; }
        .link { color: #4b5563; word-break: break-all; }
      </style>
    </head>
    <body>
      <div class="header">
        <div>
          <div class="title">KAVACH Attention Job Card Report</div>
          <div class="subtitle">Job Card No. ${rowData[COLS.JOB_NO - 1]}</div>
        </div>
        <span class="status-badge ${closedLabel === 'CLOSED' ? 'status-closed' : 'status-open'}">${closedLabel}</span>
      </div>

      <div class="section-title">Initial Failure Report</div>
      <table>
        <tr><th>Job Card No</th><td><b>${rowData[COLS.JOB_NO - 1]}</b></td></tr>
        <tr><th>Date</th><td>${dateFormatted}</td></tr>
        <tr><th>Time of Issue</th><td>${timeOfIssueFormatted}</td></tr>
        <tr><th>Section Name</th><td>${rowData[COLS.SECTION_NAME - 1]}</td></tr>
        <tr><th>Station</th><td>${rowData[COLS.STATION - 1] || '-'}</td></tr>
        <tr><th>Loco Number & Type</th><td>${(rowData[COLS.LOCO_NO - 1] || rowData[COLS.LOCO_TYPE - 1]) ? (rowData[COLS.LOCO_NO - 1] || '-') + ' (' + (rowData[COLS.LOCO_TYPE - 1] || '-') + ')' : '-'}</td></tr>
        <tr><th>Loco Shed</th><td>${rowData[COLS.LOCO_SHED - 1] || '-'}</td></tr>
        <tr><th>Reported By</th><td>${rowData[COLS.REPORTED_BY - 1]}</td></tr>
        <tr><th>Failure In Target</th><td><b>${rowData[COLS.FAILURE_IN - 1]}</b></td></tr>
        <tr><th>Cause</th><td>${rowData[COLS.CAUSE - 1] || '-'}</td></tr>
        <tr><th>Description of Failure</th><td>${rowData[COLS.DESC_FAILURE - 1]}</td></tr>
      </table>

      <div class="section-title">Attention Parameters</div>
      <table>
        <tr><th>Loco Observation</th><td>${rowData[COLS.SHED_COL_L - 1] || '-'}</td></tr>
        <tr><th>Loco Work Attention</th><td>${rowData[COLS.SHED_COL_M - 1] || '-'}</td></tr>
        <tr><th>Brake Test Status</th><td>${rowData[COLS.SHED_COL_N - 1] || '-'}</td></tr>
        <tr><th>Station Testing (Simulator)</th><td>${rowData[COLS.STATION_TESTING - 1] || '-'}</td></tr>
        <tr><th>Station Observations</th><td>${rowData[COLS.STATION_OBSERVATIONS - 1] || '-'}</td></tr>
        <tr><th>Station Attention Detail</th><td>${rowData[COLS.STATION_WORK_ATTENTION - 1] || '-'}</td></tr>
      </table>

      <div class="section-title">Sign-Off & Closing Verification</div>
      <table>
        <tr><th>Attention Date & Time</th><td>${attDateFormatted} @ ${attTimeFormatted}</td></tr>
        <tr><th>Employee ID & Name</th><td>[${rowData[COLS.EMP_ID - 1]}] ${rowData[COLS.NAME - 1]}</td></tr>
        <tr><th>Designation</th><td>${rowData[COLS.DESIGNATION - 1] || '-'}</td></tr>
        <tr><th>Final Action Remarks</th><td>${rowData[COLS.REMARKS - 1] || '-'}</td></tr>
        <tr><th>Last Updated</th><td>${rowData[COLS.LAST_UPDATED_TIMESTAMP - 1] || '-'} by ${rowData[COLS.LAST_UPDATED_BY - 1] || '-'}</td></tr>
      </table>
    </body>
    </html>
  `;

  var htmlOutput = HtmlService.createHtmlOutput(htmlContent);
  var blob = htmlOutput.getAs('application/pdf').setName("JobCard_" + jobNo + ".pdf");
  return Utilities.base64Encode(blob.getBytes());
}

function formatDate(dateVal) {
  if (!dateVal) return "";
  var d = new Date(dateVal);
  if (isNaN(d.getTime())) return dateVal.toString();
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

function formatTime(timeVal) {
  if (!timeVal) return "";
  if (timeVal instanceof Date) return Utilities.formatDate(timeVal, Session.getScriptTimeZone(), "HH:mm");
  var str = timeVal.toString();
  var parsedDate = new Date(str);
  if (!isNaN(parsedDate.getTime()) && str.includes("GMT")) {
    return Utilities.formatDate(parsedDate, Session.getScriptTimeZone(), "HH:mm");
  }
  var match = str.match(/(\d{1,2}):(\d{2})/);
  if (match) return match[1].padStart(2, '0') + ":" + match[2];
  return str;
}

/**
 * ============================================================================
 * WORK CLEARANCE - LIVE ENGINEER WORK WINDOWS (NMS BOARD)
 * ============================================================================
 * Field/Service engineers declare a work window before starting: which Station
 * they're at, when they start/end, who is on the team, and what work type.
 * NMS watches the live board so they can hold loco movement toward that
 * location and prevent detention.
 *
 * Purely informational - there is no approval gate; an entry is visible to NMS
 * the moment it is submitted.
 *
 * STORAGE: this data can live in its own spreadsheet, separate from the job
 * cards - run createWorkClearanceSpreadsheet() or setWorkClearanceSpreadsheetId()
 * once from the Apps Script editor. Unconfigured, it falls back to the bound
 * spreadsheet. Both tabs below are created automatically on first use.
 *
 * Sheet "WorkClearance" columns (1-based):
 *  1 clearanceId   6 contactNumber  11 status
 *  2 date          7 teamMembers    12 remarks
 *  3 sectionName   8 workTypes      13 createdTimestamp
 *  4 station       9 startTime      14 lastUpdatedTimestamp
 *  5 engineerName 10 endTime        15 completedTimestamp
 * ============================================================================
 */
const WC = {
  ID: 1, DATE: 2, SECTION: 3, STATION: 4, ENGINEER: 5, CONTACT: 6,
  TEAM: 7, WORK_TYPES: 8, START_TIME: 9, END_TIME: 10, STATUS: 11,
  REMARKS: 12, CREATED_TS: 13, UPDATED_TS: 14, COMPLETED_TS: 15
};
const WC_TOTAL_COLUMNS = 15;
const WC_HEADERS = ["clearanceId", "date", "sectionName", "station", "engineerName", "contactNumber",
                    "teamMembers", "workTypes", "startTime", "endTime", "status", "remarks",
                    "createdTimestamp", "lastUpdatedTimestamp", "completedTimestamp"];
const DEFAULT_WORK_TYPES = ["Tower Maintenance", "TCAS System Maintenance", "Relay Room Maintenance",
                            "Earth Maintenance", "SMOCIP Maintenance"];

/**
 * Work Clearance can live in its OWN spreadsheet, separate from the job card
 * one - useful when NMS should get access to the work board without being given
 * access to every job card. Point it at one with setWorkClearanceSpreadsheetId()
 * or createWorkClearanceSpreadsheet(); with nothing configured it falls back to
 * the bound spreadsheet, so existing setups keep working untouched.
 */
function getWorkClearanceSpreadsheet() {
  var id = PropertiesService.getScriptProperties().getProperty('WORK_CLEARANCE_SPREADSHEET_ID');
  if (!id) return SpreadsheetApp.getActiveSpreadsheet();
  try {
    return SpreadsheetApp.openById(id);
  } catch (err) {
    // A bad/inaccessible id must not silently write work entries into the job
    // card spreadsheet instead - fail loudly so it gets fixed.
    throw new Error("Cannot open the configured Work Clearance spreadsheet (id: " + id +
                    "). Check the id and that this account has edit access. " + err.message);
  }
}

/** Accepts a full Google Sheets URL or a bare id, and stores it for Work Clearance. */
function setWorkClearanceSpreadsheetId(idOrUrl) {
  var raw = (idOrUrl || "").toString().trim();
  if (!raw) throw new Error("Spreadsheet id or URL is required.");

  var match = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  var id = match ? match[1] : raw;

  var ss;
  try {
    ss = SpreadsheetApp.openById(id);
  } catch (err) {
    throw new Error("Could not open that spreadsheet. Check the id/URL and that this account has edit access. " + err.message);
  }

  PropertiesService.getScriptProperties().setProperty('WORK_CLEARANCE_SPREADSHEET_ID', id);
  ensureWorkClearanceSheets();
  Logger.log("Work Clearance now uses: " + ss.getName() + " (" + ss.getUrl() + ")");
  return { message: "Work Clearance now uses '" + ss.getName() + "'.", id: id, url: ss.getUrl() };
}

/** Creates a fresh spreadsheet for Work Clearance and points the app at it. */
function createWorkClearanceSpreadsheet() {
  var ss = SpreadsheetApp.create("KAVACH Work Clearance");
  PropertiesService.getScriptProperties().setProperty('WORK_CLEARANCE_SPREADSHEET_ID', ss.getId());
  ensureWorkClearanceSheets();

  // Drop the empty default tab a new spreadsheet ships with. Only safe here:
  // in the BOUND spreadsheet "Sheet1" holds legacy job card data.
  var leftover = ss.getSheetByName(LEGACY_SHEET_NAME);
  if (leftover && ss.getSheets().length > 1 && leftover.getLastRow() === 0) {
    ss.deleteSheet(leftover);
  }

  Logger.log("Created Work Clearance spreadsheet: " + ss.getUrl());
  return { message: "Created 'KAVACH Work Clearance'.", id: ss.getId(), url: ss.getUrl() };
}

/** Reverts Work Clearance to the bound job card spreadsheet. */
function clearWorkClearanceSpreadsheetId() {
  PropertiesService.getScriptProperties().deleteProperty('WORK_CLEARANCE_SPREADSHEET_ID');
  Logger.log("Work Clearance reverted to the bound job card spreadsheet.");
  return { message: "Work Clearance now uses the job card spreadsheet." };
}

/** Where is Work Clearance data currently stored? Run from the editor to confirm. */
function getWorkClearanceSpreadsheetInfo() {
  var id = PropertiesService.getScriptProperties().getProperty('WORK_CLEARANCE_SPREADSHEET_ID');
  var ss = getWorkClearanceSpreadsheet();
  var info = {
    usingSeparateSpreadsheet: !!id,
    name: ss.getName(),
    id: ss.getId(),
    url: ss.getUrl()
  };
  Logger.log(JSON.stringify(info, null, 2));
  return info;
}

/** Creates the WorkClearance / WorkTypes sheets on first use so no manual setup is needed. */
function ensureWorkClearanceSheets() {
  var ss = getWorkClearanceSpreadsheet();

  var wcSheet = ss.getSheetByName(WORK_CLEARANCE_SHEET_NAME);
  if (!wcSheet) {
    wcSheet = ss.insertSheet(WORK_CLEARANCE_SHEET_NAME);
    wcSheet.getRange(1, 1, 1, WC_HEADERS.length).setValues([WC_HEADERS]).setFontWeight("bold");
    wcSheet.setFrozenRows(1);
  }

  var wtSheet = ss.getSheetByName(WORK_TYPES_SHEET_NAME);
  if (!wtSheet) {
    wtSheet = ss.insertSheet(WORK_TYPES_SHEET_NAME);
    wtSheet.getRange(1, 1).setValue("workType").setFontWeight("bold");
    wtSheet.setFrozenRows(1);
    var seed = DEFAULT_WORK_TYPES.map(function(t) { return [t]; });
    wtSheet.getRange(2, 1, seed.length, 1).setValues(seed);
  }

  return { workClearance: wcSheet, workTypes: wtSheet };
}

/**
 * Builds a Date from "yyyy-MM-dd" + "HH:mm". Both this and nowInIST() construct
 * Dates from IST wall-clock components the same way, so comparisons between them
 * are correct regardless of what timezone the script project itself is set to.
 */
function buildISTDateTime(dateStr, timeStr) {
  if (!dateStr || !timeStr) return null;
  var d = dateStr.toString().trim().split("-");
  var t = timeStr.toString().trim().split(":");
  if (d.length < 3 || t.length < 2) return null;
  var dt = new Date(parseInt(d[0], 10), parseInt(d[1], 10) - 1, parseInt(d[2], 10),
                    parseInt(t[0], 10), parseInt(t[1], 10), 0);
  return isNaN(dt.getTime()) ? null : dt;
}

function nowInIST() {
  var parts = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd-HH-mm").split("-");
  return new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10),
                  parseInt(parts[3], 10), parseInt(parts[4], 10), 0);
}

/** Work types available in the multi-select, extendable by users at runtime. */
function getWorkTypesList() {
  var sheets = ensureWorkClearanceSheets();
  var sheet = sheets.workTypes;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return DEFAULT_WORK_TYPES.slice();

  var values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var seen = {};
  var types = [];
  values.forEach(function(row) {
    var t = (row[0] || "").toString().trim();
    var key = t.toLowerCase();
    if (t && !seen[key]) { seen[key] = true; types.push(t); }
  });
  return types.length ? types : DEFAULT_WORK_TYPES.slice();
}

/** Adds a new Work-Type option so it appears in the multi-select for everyone. */
function registerNewWorkType(workType) {
  var trimmed = (workType || "").toString().trim();
  if (!trimmed) throw new Error("Work type is required.");
  if (trimmed.length > 60) throw new Error("Work type is too long (max 60 characters).");

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheets = ensureWorkClearanceSheets();
    var sheet = sheets.workTypes;
    var lastRow = sheet.getLastRow();

    if (lastRow >= 2) {
      var existing = sheet.getRange(2, 1, lastRow - 1, 1).getValues()
        .map(function(r) { return (r[0] || "").toString().trim().toLowerCase(); });
      if (existing.indexOf(trimmed.toLowerCase()) !== -1) {
        throw new Error("Work type '" + trimmed + "' already exists.");
      }
    }

    sheet.getRange(lastRow + 1, 1).setValue(trimmed);
    return { message: "Work type '" + trimmed + "' added.", workType: trimmed };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Live board data. Status is derived on read: an entry the engineer never closed
 * flips to OVERDUE once its End Time passes, so NMS is never shown a stale
 * "still working" window as if it were current.
 */
function getWorkClearances() {
  try {
    var sheets = ensureWorkClearanceSheets();
    var sheet = sheets.workClearance;
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    var values = sheet.getRange(2, 1, lastRow - 1, WC_TOTAL_COLUMNS).getDisplayValues();
    var now = nowInIST();
    var list = [];

    for (var i = 0; i < values.length; i++) {
      var row = values[i];
      var id = row[WC.ID - 1] ? row[WC.ID - 1].toString().trim() : "";
      if (!id) continue;

      var storedStatus = (row[WC.STATUS - 1] || "").toString().trim().toUpperCase();
      var dateStr = row[WC.DATE - 1] ? row[WC.DATE - 1].toString().trim() : "";
      var startStr = formatTime(row[WC.START_TIME - 1]);
      var endStr = formatTime(row[WC.END_TIME - 1]);

      var startDt = buildISTDateTime(dateStr, startStr);
      var endDt = buildISTDateTime(dateStr, endStr);
      // Work window crossing midnight: end time earlier than start means it ends next day.
      if (startDt && endDt && endDt <= startDt) endDt = new Date(endDt.getTime() + 24 * 60 * 60 * 1000);

      var derivedStatus = storedStatus;
      var minutesRemaining = null;
      if (storedStatus !== "COMPLETED") {
        if (endDt) {
          minutesRemaining = Math.round((endDt.getTime() - now.getTime()) / 60000);
          derivedStatus = (minutesRemaining < 0) ? "OVERDUE" : "ACTIVE";
        } else {
          derivedStatus = "ACTIVE";
        }
      }

      var workTypesStr = row[WC.WORK_TYPES - 1] ? row[WC.WORK_TYPES - 1].toString().trim() : "";

      list.push({
        clearanceId: id,
        date: dateStr,
        sectionName: row[WC.SECTION - 1] ? row[WC.SECTION - 1].toString().trim() : "",
        station: row[WC.STATION - 1] ? row[WC.STATION - 1].toString().trim() : "",
        engineerName: row[WC.ENGINEER - 1] ? row[WC.ENGINEER - 1].toString().trim() : "",
        contactNumber: row[WC.CONTACT - 1] ? row[WC.CONTACT - 1].toString().trim() : "",
        teamMembers: row[WC.TEAM - 1] ? row[WC.TEAM - 1].toString().trim() : "",
        workTypes: workTypesStr,
        workTypesList: workTypesStr ? workTypesStr.split(",").map(function(s) { return s.trim(); }).filter(String) : [],
        startTime: startStr,
        endTime: endStr,
        status: derivedStatus,
        minutesRemaining: minutesRemaining,
        remarks: row[WC.REMARKS - 1] ? row[WC.REMARKS - 1].toString().trim() : "",
        createdTimestamp: row[WC.CREATED_TS - 1] ? row[WC.CREATED_TS - 1].toString().trim() : "",
        lastUpdatedTimestamp: row[WC.UPDATED_TS - 1] ? row[WC.UPDATED_TS - 1].toString().trim() : "",
        completedTimestamp: row[WC.COMPLETED_TS - 1] ? row[WC.COMPLETED_TS - 1].toString().trim() : ""
      });
    }

    // Newest first - NMS cares about what just started, not the oldest entry.
    list.reverse();
    return list;
  } catch (err) {
    Logger.log("Error in getWorkClearances: " + err.toString());
    return [];
  }
}

/** Finds a clearance row by id. Returns -1 when not present. */
function findWorkClearanceRow(sheet, clearanceId) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  var ids = sheet.getRange(2, WC.ID, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (ids[i][0] && ids[i][0].toString().trim() === clearanceId.toString().trim()) return i + 2;
  }
  return -1;
}

/**
 * Logs a new work window. Returns any already-active windows at the same
 * station as a non-blocking warning, so two teams don't unknowingly work the
 * same location at once.
 */
function saveWorkClearance(formObject) {
  var station = (formObject.station || "").toString().trim();
  var engineerName = (formObject.engineerName || "").toString().trim();
  var contactNumber = (formObject.contactNumber || "").toString().trim();
  var date = (formObject.date || "").toString().trim();
  var startTime = (formObject.startTime || "").toString().trim();
  var endTime = (formObject.endTime || "").toString().trim();

  if (!station) throw new Error("Work Location (Station) is required.");
  if (!engineerName) throw new Error("Engineer Name is required.");
  if (!contactNumber) throw new Error("Contact Number is required.");
  if (!date || !startTime || !endTime) throw new Error("Date, Start Time and End Time are required.");

  var workTypes = (formObject.workTypes || "").toString().trim();
  if (!workTypes) throw new Error("Please select at least one Work Type.");

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheets = ensureWorkClearanceSheets();
    var sheet = sheets.workClearance;

    var clearanceId = "WC" + Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyyMMddHHmmss");
    var currentTime = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd/MM/yyyy HH:mm:ss");
    var targetRow = sheet.getLastRow() + 1;

    var values = [[
      clearanceId, date,
      (formObject.sectionName || "").toString().trim(),
      station, engineerName, contactNumber,
      (formObject.teamMembers || "").toString().trim(),
      workTypes, startTime, endTime, "ACTIVE",
      (formObject.remarks || "").toString().trim(),
      currentTime, currentTime, ""
    ]];
    sheet.getRange(targetRow, 1, 1, WC_TOTAL_COLUMNS).setValues(values);

    var conflicts = getWorkClearances().filter(function(w) {
      return w.clearanceId !== clearanceId &&
             w.status !== "COMPLETED" &&
             w.station.toLowerCase() === station.toLowerCase();
    }).map(function(w) {
      return w.engineerName + " (" + w.startTime + "-" + w.endTime + ")";
    });

    return {
      message: "Work logged at " + station + ". NMS can see it now.",
      clearanceId: clearanceId,
      conflicts: conflicts
    };
  } finally {
    lock.releaseLock();
  }
}

/** Marks a work window finished - NMS can release loco movement for that location. */
function completeWorkClearance(clearanceId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheets = ensureWorkClearanceSheets();
    var sheet = sheets.workClearance;
    var rowIndex = findWorkClearanceRow(sheet, clearanceId);
    if (rowIndex === -1) throw new Error("Work entry not found.");

    var currentTime = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd/MM/yyyy HH:mm:ss");
    sheet.getRange(rowIndex, WC.STATUS).setValue("COMPLETED");
    sheet.getRange(rowIndex, WC.UPDATED_TS).setValue(currentTime);
    sheet.getRange(rowIndex, WC.COMPLETED_TS).setValue(currentTime);

    return { message: "Work marked complete." };
  } finally {
    lock.releaseLock();
  }
}

/** Field work often runs long - extends the declared end time without re-entering the form. */
function extendWorkClearance(clearanceId, minutes) {
  var mins = parseInt(minutes, 10);
  if (isNaN(mins) || mins <= 0) throw new Error("Invalid extension duration.");

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheets = ensureWorkClearanceSheets();
    var sheet = sheets.workClearance;
    var rowIndex = findWorkClearanceRow(sheet, clearanceId);
    if (rowIndex === -1) throw new Error("Work entry not found.");

    var rowVals = sheet.getRange(rowIndex, 1, 1, WC_TOTAL_COLUMNS).getDisplayValues()[0];
    if ((rowVals[WC.STATUS - 1] || "").toString().trim().toUpperCase() === "COMPLETED") {
      throw new Error("This work is already marked complete.");
    }

    var endDt = buildISTDateTime(rowVals[WC.DATE - 1], formatTime(rowVals[WC.END_TIME - 1]));
    if (!endDt) throw new Error("Existing end time could not be read.");

    var extended = new Date(endDt.getTime() + mins * 60000);
    var newEnd = Utilities.formatDate(extended, Session.getScriptTimeZone(), "HH:mm");
    var currentTime = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd/MM/yyyy HH:mm:ss");

    sheet.getRange(rowIndex, WC.END_TIME).setValue(newEnd);
    sheet.getRange(rowIndex, WC.STATUS).setValue("ACTIVE");
    sheet.getRange(rowIndex, WC.UPDATED_TS).setValue(currentTime);

    return { message: "Extended by " + mins + " min. New end time " + newEnd + ".", endTime: newEnd };
  } finally {
    lock.releaseLock();
  }
}
