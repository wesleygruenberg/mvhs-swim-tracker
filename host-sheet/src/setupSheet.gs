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
    .addItem('Show Attendance Web App Link', 'showAttendanceWebLink')
    .addSeparator()
    .addItem('Remove Swimmer…', 'removeSwimmer')
    .addSeparator()
    .addItem('Refresh Tryout Rankings', 'buildLiveTryoutRankings')
    .addItem(
      'Assign Top 15 Varsity / Remaining JV',
      'assignVarsityLevelsFromTryoutRankings'
    )
    .addItem('Refresh Squad Colors', 'applySquadColorCoding')
    .addItem('Refresh Roster Announcement', 'generateRosterAnnouncement')
    .addSeparator()
    .addItem('Optimize Relay Assignments', 'optimizeRelayAssignments')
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
    .addItem('Build Swimmer Assignment Summary', 'buildRelaySwimmerSummary')
    .addItem('Create Letter Print Sheet', 'createCompactRelayPrintSheet')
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
  CoachToolsCore.createAttendanceSummary();
}

function createTestAttendanceData() {
  CoachToolsCore.createTestAttendanceData();
}

// NEW: Web app entrypoint for phones
function doGet(e) {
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
