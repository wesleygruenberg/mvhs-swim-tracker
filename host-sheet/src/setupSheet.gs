// ===== Host wrapper (bound to the Sheet) =====

// Build the Coach Tools menu on every open
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Swim Tools')
    .addItem('Open Attendance', 'openAttendanceSidebar')
    .addItem(
      'Set Up Attendance Status Tracking',
      'initializeAttendanceStatusTracking'
    )
    .addItem('Refresh Attendance Dashboard Sheet', 'createAttendanceSummary')
    .addItem(
      'Generate Final Attendance Report (Sheet + Doc)',
      'generateFinalAttendanceReport'
    )
    .addItem('Show Attendance Web App Link', 'showAttendanceWebLink')
    .addSeparator()
    .addItem('Add Swimmer…', 'openAddSwimmerSidebar')
    .addItem('Remove Swimmer…', 'removeSwimmer')
    .addSeparator()
    .addItem('Refresh Tryout Rankings', 'buildLiveTryoutRankings')
    .addItem(
      'Assign Top 15 Varsity / Remaining JV',
      'assignVarsityLevelsFromTryoutRankings'
    )
    .addItem('Refresh Squad Colors', 'applySquadColorCoding')
    .addItem('Refresh Roster Announcement', 'generateRosterAnnouncement')
    .addItem('Refresh PR Page', 'refreshPRPage')
    .addSeparator()
    .addItem('Add Roster Export Columns to Swimmers', 'addRosterExportColumns')
    .addItem('Export Roster CSV', 'exportRosterCsv')
    .addSeparator()
    .addItem('Optimize Relay Assignments', 'optimizeRelayAssignments')
    .addItem('Refresh Relay Swimmer Availability', 'refreshRelayAvailability')
    .addItem(
      'Regenerate All Relays (Unlock All)',
      'regenerateAllRelayAssignments'
    )
    .addItem(
      'Show Relay Participation Exceptions',
      'refreshRelayEventExceptionControls'
    )
    .addItem(
      'Apply Relay Participation Exceptions',
      'applyRelayEventExceptionsAndOptimize'
    )
    .addItem(
      'Build Relay Swimmer Assignment Summary',
      'buildRelaySwimmerSummary'
    )
    .addItem(
      'Re-evaluate Relay Meet (no assignment changes)',
      'refreshRelayNamesAndPrintOutputs'
    )
    .addItem('Generate Relay PDFs (Letter)', 'generateRelayPdfs')
    .addItem('Create Relay Print Sheet', 'createCompactRelayPrintSheet')
    .addItem(
      'Renumber Relay Events (Mavericks Invite)',
      'renumberRelayEventsForMavericksInvite'
    )
    .addItem(
      'Generate Relay Entry Cards (Google Doc)',
      'generateRelayEntryCards'
    )
    .addSeparator()
    .addItem(
      'Set Up Standard Meet Optimizer',
      'initializeStandardMeetOptimizer'
    )
    .addItem(
      'Sync Standard Meet Entry Counts (from template)',
      'syncStandardMeetEntryCounts'
    )
    .addItem(
      'Optimize Standard Meet Assignments',
      'optimizeStandardMeetAssignments'
    )
    .addItem(
      'Regenerate All Standard Meet Assignments (Unlock All)',
      'regenerateAllStandardMeetAssignments'
    )
    .addItem(
      'Show Standard Meet Participation Exceptions',
      'refreshStandardMeetExceptionControls'
    )
    .addItem(
      'Apply Standard Meet Participation Exceptions',
      'applyStandardMeetExceptionsAndOptimize'
    )
    .addItem(
      'Build Standard Meet Swimmer Assignment Summary',
      'buildStandardMeetSwimmerSummary'
    )
    .addItem(
      'Re-evaluate Standard Meet (no assignment changes)',
      'refreshStandardMeetAndPrintOutputs'
    )
    .addItem('Create Standard Meet Print Sheet', 'createStandardMeetPrintSheet')
    .addItem(
      'Generate Standard Meet Entry Cards',
      'generateStandardMeetEntryCards'
    )
    .addSeparator()
    .addItem('Run Meet Verification (dev)', 'showMeetVerification')
    .addToUi();
  try {
    ensureSquadColorCoding_(SpreadsheetApp.getActive());
  } catch (error) {
    console.error('Squad color refresh skipped:', error);
  }
}

function onEdit(event) {
  if (!event) return;
  const sheetName = event.range.getSheet().getName();
  if (sheetName === 'Swimmers') {
    handleRosterEdit_(event);
  } else if (sheetName === RELAY_V1.assignments) {
    handleRelayAssignmentEdit_(event);
  } else if (sheetName === STANDARD_MEET_V1.assignments) {
    handleStandardMeetAssignmentEdit_(event);
  }
}

// 1:1 wrappers to the library (keep these small and boring)
function refreshAll() {
  CoachToolsCore.refreshAll();
}
function aboutCoachTools() {
  CoachToolsCore.aboutCoachTools();
}

function openBulkImportSidebar() {
  const html = CoachToolsCore.buildBulkImportSidebar();
  SpreadsheetApp.getUi().showSidebar(html);
}
function openAddResultSidebar() {
  const html = CoachToolsCore.buildAddResultSidebar();
  SpreadsheetApp.getUi().showSidebar(html);
}
function openAddSwimmerSidebar() {
  CoachToolsCore.openAddSwimmerSidebar();
}
function openAddMeetSidebar() {
  const html = CoachToolsCore.buildAddMeetSidebar();
  SpreadsheetApp.getUi().showSidebar(html);
}
function openAddEventSidebar() {
  const html = CoachToolsCore.buildAddEventSidebar();
  SpreadsheetApp.getUi().showSidebar(html);
}
function openAttendanceSidebar() {
  const t = HtmlService.createTemplateFromFile('AttendanceUI');
  t.defaultDate = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd'
  );
  t.isWebApp = false;
  SpreadsheetApp.getUi().showSidebar(
    t.evaluate().setTitle('Attendance').setWidth(360)
  );
}

function createAttendanceSummary() {
  const result = refreshAttendanceDashboardSheet();
  SpreadsheetApp.getUi().alert(
    `Attendance Dashboard refreshed with ${result.rows} daily row(s).`
  );
}

function createTestAttendanceData() {
  CoachToolsCore.createTestAttendanceData();
}

// NEW: Web app entrypoint for phones
function doGet(e) {
  const access = getAttendanceCoachAccess_();
  if (!access.authorized) {
    return HtmlService.createHtmlOutput(
      '<!doctype html><html><head><meta name="viewport" content="width=device-width, initial-scale=1">' +
        '<style>body{margin:0;padding:32px 20px;font-family:Arial,sans-serif;color:#243b53;background:#f4f7fa}' +
        'main{max-width:520px;margin:auto;padding:24px;background:#fff;border:1px solid #d8dee8;border-radius:8px}' +
        'h1{margin:0 0 12px;font-size:22px}p{line-height:1.5;color:#52606d}</style></head>' +
        '<body><main><h1>Attendance access denied</h1>' +
        '<p>Open this app with the Google account authorized by the team administrator.</p>' +
        '</main></body></html>'
    ).setTitle('Attendance access denied');
  }
  getAttendanceSpreadsheet_();
  const t = HtmlService.createTemplateFromFile('AttendanceUI');
  t.defaultDate = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd'
  );
  t.isWebApp = true;
  return t
    .evaluate()
    .setTitle('Attendance')
    .addMetaTag(
      'viewport',
      'width=device-width, initial-scale=1, maximum-scale=1'
    );
}

// Helper: show the current deployment URL in a dialog
function showAttendanceWebLink() {
  const url = getWebAppUrl_();
  SpreadsheetApp.getUi().alert(
    url
      ? 'Attendance Web App URL:\n\n' +
          url +
          '\n\nOpen on your phone and "Add to Home Screen."'
      : 'No web app deployment found.\nUse: Deploy → New deployment → Web app.'
  );
}

// Try to read the web app URL from the last deployment (best-effort)
function getWebAppUrl_() {
  try {
    return (
      ScriptApp.getService().getUrl() ||
      PropertiesService.getScriptProperties().getProperty(
        'ATTENDANCE_WEB_APP_URL'
      ) ||
      ''
    );
  } catch (e) {
    return '';
  }
}

function refreshPRs() {
  CoachToolsCore.refreshPRs();
}
function checkLineup() {
  CoachToolsCore.checkLineup();
}
function buildCoachPacket() {
  CoachToolsCore.buildCoachPacket();
}
function createSnapshot() {
  CoachToolsCore.createSnapshot();
}
function applyMeetPresets() {
  CoachToolsCore.applyMeetPresets();
}
function ensureMeetPresetsTemplate() {
  CoachToolsCore.ensureMeetEventsTemplate();
}
function setupValidations() {
  CoachToolsCore.setupValidations();
}
function enableJVSupport() {
  CoachToolsCore.enableJVSupport();
}
function adminClearSampleData() {
  CoachToolsCore.adminClearSampleData();
}
function generateSampleTeam50() {
  CoachToolsCore.generateSampleTeam50();
}
function cloneMakeCleanCopy() {
  CoachToolsCore.cloneMakeCleanCopy();
}
function cloneNewSeasonCarryForward() {
  CoachToolsCore.cloneNewSeasonCarryForward();
}
function cloneCleanBaseline() {
  CoachToolsCore.cloneCleanBaseline();
}
function ensureSettingsSheet() {
  CoachToolsCore.ensureSettingsSheet();
}
function applyLimitsFromSettings() {
  CoachToolsCore.applyLimitsFromSettings();
}
function ensureMeetsHasJVColumn() {
  CoachToolsCore.ensureMeetsHasJVColumn();
}
function generateRosterRankingsFromCSV() {
  CoachToolsCore.generateRosterRankingsFromCSV();
}
function createRawTryoutResultsSheet() {
  CoachToolsCore.createRawTryoutResultsSheet();
}
function generateTryoutRankingsFromSheet() {
  CoachToolsCore.generateTryoutRankingsFromSheet();
}
function generateVarsityJVSquads() {
  CoachToolsCore.generateVarsityJVSquads();
}
function processCompleteTryouts() {
  CoachToolsCore.processCompleteTryouts();
}
function generateRosterAnnouncement() {
  generateRosterAnnouncementFromCurrentRoster_();
}
function applySwimmersColorCoding() {
  CoachToolsCore.applySwimmersColorCoding();
}
function createPRsFromTryouts() {
  CoachToolsCore.createPRsFromTryouts();
}
function setupRelayEvents() {
  CoachToolsCore.setupRelayEvents();
}
function generateRelayAssignments() {
  CoachToolsCore.generateRelayAssignments();
}
function refreshSwimmerAssignmentSummary() {
  CoachToolsCore.refreshSwimmerAssignmentSummary();
}
function refreshAllRelayAssignments() {
  CoachToolsCore.refreshAllRelayAssignments();
}
function createMyRelayEntrySheet() {
  CoachToolsCore.createMyRelayEntrySheet();
}
function createBlankRelayEntrySheets() {
  CoachToolsCore.createBlankRelayEntrySheets();
}
function setupTeamRelayMeetConfig() {
  CoachToolsCore.setupTeamRelayMeetConfig();
}
function validateRelayAssignmentsHeaders() {
  CoachToolsCore.validateRelayAssignmentsHeaders();
}

// Heat sheet wrapper functions
function setupLaneAssignments() {
  CoachToolsCore.setupLaneAssignments();
}
function generateRelayHeatSheet() {
  CoachToolsCore.generateRelayHeatSheet();
}

// HS Meet wrapper functions
function HSMeet_onSetupEvents() {
  CoachToolsCore.HSMeet_onSetupEvents();
}
function HSMeet_onGenerateAll() {
  CoachToolsCore.HSMeet_onGenerateAll();
}
function HSMeet_onGenerateSelectedEvent() {
  CoachToolsCore.HSMeet_onGenerateSelectedEvent();
}
function HSMeet_onToggleLockSelectedEvent() {
  CoachToolsCore.HSMeet_onToggleLockSelectedEvent();
}
function HSMeet_onRegenerateSelectedEvent() {
  CoachToolsCore.HSMeet_onRegenerateSelectedEvent();
}
function HSMeet_onOpenSummary() {
  CoachToolsCore.HSMeet_onOpenSummary();
}
function HSMeet_onCreateMyTeamEntry() {
  CoachToolsCore.HSMeet_onCreateMyTeamEntry();
}
function HSMeet_onCreateBlankOpponentEntries() {
  CoachToolsCore.HSMeet_onCreateBlankOpponentEntries();
}

function buildAttendanceSidebar() {
  const t = HtmlService.createTemplateFromFile('AttendanceUI');
  // Default date = today in local time (yyyy-mm-dd)
  t.defaultDate = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd'
  );
  return t
    .evaluate()
    .setTitle('Attendance')
    .setSandboxMode(HtmlService.SandboxMode.IFRAME)
    .setWidth(360);
}

// Helper for HTML template includes
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
