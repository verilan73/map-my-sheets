// ===== Map My Sheets – Add-on wrapper =====
const LIB = dm_scripts_library;

// Safe accessor (avoid DocumentProperties at global scope)
function docProps() {
  const dp = PropertiesService.getDocumentProperties();
  if (!dp) throw new Error('No document context. Run from a Sheet.');
  return dp;
}

const DEFAULTS = { startCell: 'A1', bandingTheme: 'BLUE' };

// ---------- Classic menu (manual only) ----------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Index Tools')
    .addItem('Build / Refresh Index', 'runIndexNow')
    .addItem('Settings…', 'openSettings')
    .addSeparator()
    .addItem('Help', 'openHelpFromMenu_')
    .addToUi();
}
function onInstall(e) { onOpen(e); }

// ---------- Core build ----------
function buildIndex_() {
  const props = docProps().getProperties();
  const startCell = props.startCell || DEFAULTS.startCell;
  const bandingTheme = props.bandingTheme || DEFAULTS.bandingTheme;
  SpreadsheetApp.getActive().toast('Building index…', 'Map My Sheets', 3);
  LIB.updateIndexSheet(startCell, bandingTheme);
  SpreadsheetApp.getActive().toast('Index updated', 'Map My Sheets', 3);
}

// Menu / Sidebar entrypoint (no CardService)
function runIndexNow() {
  try { buildIndex_(); }
  catch (err) { SpreadsheetApp.getActive().toast('Error: ' + err, 'Map My Sheets', 5); throw err; }
}

// Card button entrypoint (returns ActionResponse so spinner closes)
function runIndexNowCard(e) {
  try {
    buildIndex_();
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification().setText('Index updated'))
      .build();
  } catch (err) {
    SpreadsheetApp.getActive().toast('Error: ' + err, 'Map My Sheets', 5);
    return CardService.newActionResponseBuilder()
      .setNotification(CardService.newNotification().setText('Error – see toast'))
      .build();
  }
}

// ---------- Settings sidebar ----------
function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Map My Sheets – Settings')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}
function openSettingsSidebar() {
  openSettings();
  return CardService.newActionResponseBuilder().build();
}

// ---------- Settings bridge for Sidebar.html ----------
function getSettings() {
  const s = docProps().getProperties();
  return {
    startCell: s.startCell || DEFAULTS.startCell,
    bandingTheme: s.bandingTheme || DEFAULTS.bandingTheme,
  };
}
function saveSettings(startCell, bandingTheme) {
  const cell = String(startCell || DEFAULTS.startCell).trim().toUpperCase();
  if (!/^[A-Z]+[1-9]\d*$/.test(cell)) throw new Error('Header start cell must look like A1, B3, C10…');
  const theme = String(bandingTheme || DEFAULTS.bandingTheme).trim().toUpperCase();
  docProps().setProperties({ startCell: cell, bandingTheme: theme }, true);
  return getSettings();
}

// ---------- Editor add-on homepage ----------
function onHomepage(e) {
  if (!docProps().getProperty('mms_seen_onboarding')) {
    return showHelpCard_(true); // first-run welcome
  }
  return showMainCard_();
}

function showMainCard_() {
  return CardService.newCardBuilder()
    .setHeader(CardService.newCardHeader().setTitle('Map My Sheets'))
    .addSection(
      CardService.newCardSection()
        .addWidget(CardService.newTextParagraph()
          .setText('Build a clickable index of all sheets. Add a Note in A1 of each sheet to show a description.'))
        .addWidget(CardService.newTextButton()
          .setText('Build / Refresh Index')
          .setOnClickAction(CardService.newAction().setFunctionName('runIndexNowCard')))
        .addWidget(CardService.newTextButton()
          .setText('Settings')
          .setOnClickAction(CardService.newAction().setFunctionName('openSettingsSidebar')))
        .addWidget(CardService.newTextButton()
          .setText('Help & About')
          .setOnClickAction(CardService.newAction().setFunctionName('openHelp')))
    )
    .build();
}

function openHelp() {
  const nav = CardService.newNavigation().updateCard(showHelpCard_(false));
  return CardService.newActionResponseBuilder().setNavigation(nav).build();
}
function openHelpFromMenu_() { SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutput(helpHtml_()).setTitle('Map My Sheets – Help')); }

function showHelpCard_(firstRun) {
  const card = CardService.newCardBuilder()
    .setHeader(CardService.newCardHeader().setTitle(firstRun ? 'Welcome to Map My Sheets' : 'Map My Sheets – Help'))
    .addSection(
      CardService.newCardSection()
        .addWidget(CardService.newTextParagraph().setText(helpHtml_()))
        .addWidget(CardService.newButtonSet()
          .addButton(CardService.newTextButton().setText('Back').setOnClickAction(CardService.newAction().setFunctionName('goHome')))
          .addButton(CardService.newTextButton().setText('Build / Refresh Index').setOnClickAction(CardService.newAction().setFunctionName('runIndexNowCard')))
          .addButton(CardService.newTextButton().setText('Settings').setOnClickAction(CardService.newAction().setFunctionName('openSettingsSidebar')))
        )
    )
    .build();
  if (firstRun) docProps().setProperty('mms_seen_onboarding', '1');
  return card;
}

function helpHtml_() {
  return [
    '<b>What it does</b><br>Creates a clickable index of sheets.',
    '<br><br><b>Add descriptions</b><br>Put a Note in cell A1 of each sheet.',
    '<br><br><b>Update</b><br>Use <i>Build / Refresh Index</i> whenever you want to refresh.',
  ].join('');
}

function goHome() {
  const nav = CardService.newNavigation().updateCard(showMainCard_());
  return CardService.newActionResponseBuilder().setNavigation(nav).build();
}