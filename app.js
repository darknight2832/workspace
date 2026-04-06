const STORAGE_KEY = 'opp_hub_state_v1';
const THEME_KEY = 'opp_hub_theme_v1';
const DENSITY_KEY = 'opp_hub_density_v1';
const FOCUS_MODE_KEY = 'opp_hub_focus_mode_v1';
const PRESENTATION_LOCK_KEY = 'opp_hub_presentation_lock_v1';
const UI_PAGE_KEY = 'opp_hub_active_page_v1';
const APP_TITLE_KEY = 'opp_hub_app_title_v1';
const IMPORT_DATA_ONLY_KEY = 'opp_hub_import_data_only_v1';
const DEFAULT_FILE_NAME = 'Business Opportunities.xlsx';
const ALL_SHEETS_VALUE = '__ALL__';
const ALL_ANALYTICS_COLUMNS_VALUE = '__ALL_COLUMNS__';

const DENSITY_MODES = ['comfortable', 'compact'];
const DEFAULT_DENSITY = 'comfortable';
const THEME_OPTIONS = ['light', 'dark', 'midnight', 'emerald'];

const APP_PAGE_KEYS = ['overview', 'workbench', 'insights', 'workflow', 'security'];
const DEFAULT_APP_PAGE = 'overview';
const DEFAULT_APP_TITLE = 'Opportunity Intelligence Hub';

const APP_PAGE_META = {
  overview: {
    eyebrow: 'Opportunity Command Center',
    title: 'Overview',
    description: 'Monitor pipeline health, value momentum, and win probability trends at a glance.',
  },
  workbench: {
    eyebrow: 'Execution Workspace',
    title: 'Workbench',
    description: 'Manage opportunities quickly with table edits, filters, and kanban stage movement.',
  },
  insights: {
    eyebrow: 'Decision Intelligence',
    title: 'Insights',
    description: 'Compare sheets, model scenarios, and forecast weighted outcomes for better planning.',
  },
  workflow: {
    eyebrow: 'Team Operations',
    title: 'Workflow',
    description: 'Handle review queues, notifications, and role-based operational approvals efficiently.',
  },
  security: {
    eyebrow: 'Access & Protection',
    title: 'Security',
    description: 'Manage account credentials, timeout policies, and access hygiene in one place.',
  },
};

const PAGE_SHORTCUT_MAP = {
  '1': 'overview',
  '2': 'workbench',
  '3': 'insights',
  '4': 'workflow',
  '5': 'security',
};

const CURRENCY_LOCALE_MAP = {
  INR: 'en-IN',
  USD: 'en-US',
  EUR: 'de-DE',
  GBP: 'en-GB',
  AED: 'en-AE',
};

const FORECAST_PRESETS = {
  conservative: { horizonMonths: 3, probabilityBoost: -10 },
  base: { horizonMonths: 6, probabilityBoost: 0 },
  aggressive: { horizonMonths: 12, probabilityBoost: 15 },
};

const DEFAULT_SUPER_ADMIN_EMAIL = 'mindbridge.management@mbi.com';
const DEFAULT_SUPER_ADMIN_PASSWORD = 'mindbridge.management@123';

const ROLES = {
  SUPER_ADMIN: 'super_admin',
  SPECIALIST_MANAGER: 'specialist/manager',
  TECHNOLOGIST: 'technologist',
};

const ROLE_LABELS = {
  [ROLES.SUPER_ADMIN]: 'Super Admin',
  [ROLES.SPECIALIST_MANAGER]: 'Specialist/Manager',
  [ROLES.TECHNOLOGIST]: 'Technologist',
};

const DEFAULT_SESSION_TIMEOUT_MINUTES = 30;
const SESSION_TIMEOUT_OPTIONS_MINUTES = [15, 30, 60];
const SESSION_TIMEOUT_CHECK_INTERVAL_MS = 1000;
const SESSION_ACTIVITY_PERSIST_INTERVAL_MS = 30 * 1000;

const BASE_STAGE_ORDER = ['Lead', 'Qualified', 'Proposal', 'Negotiation', 'Closed Won', 'Closed Lost'];
const PRIORITY_ORDER = ['High', 'Medium', 'Low'];

const DEFAULT_COLUMNS = [
  'Company',
  'Opportunity',
  'Stage',
  'Value',
  'Probability',
  'Owner',
  'Priority',
  'Close Date',
  'Next Action',
  'Notes',
];

const PLACEHOLDER_COLUMN_PATTERNS = [/^__EMPTY/i, /^unnamed[\s:_-]*\d*$/i, /^column\d+$/i];

const FALLBACK_FIELD_KEYS = {
  company: 'Company',
  opportunity: 'Opportunity',
  stage: 'Stage',
  value: 'Value',
  probability: 'Probability',
  owner: 'Owner',
  priority: 'Priority',
  closeDate: 'Close Date',
  nextAction: 'Next Action',
  notes: 'Notes',
};

const FIELD_ALIASES = {
  company: ['company', 'account', 'client', 'business', 'organization', 'org', 'msme name'],
  opportunity: [
    'opportunity',
    'deal',
    'project',
    'opportunity name',
    'deal name',
    'opportunity #',
    'description of the opportunity',
  ],
  stage: ['stage', 'status', 'pipeline', 'deal stage', 'sales stage', 'project completion status', 'po receipt status'],
  value: ['value', 'amount', 'deal value', 'revenue', 'budget', 'contract value', 'quotation', 'final alignment', 'cost'],
  probability: [
    'probability',
    'win probability',
    'likelihood',
    'chance',
    'confidence',
    'payment receipt status in %',
    'payment receipt status',
  ],
  owner: ['owner', 'assignee', 'sales rep', 'manager', 'assigned', 'district', 'location'],
  priority: ['priority', 'importance', 'urgency'],
  closeDate: ['close date', 'closing date', 'expected close', 'target close', 'eta', 'project completion target date', 'target date'],
  nextAction: ['next action', 'next step', 'follow up', 'follow-up', 'action', 'proposal sent', 'initial alignment at site'],
  notes: ['notes', 'remarks', 'comment', 'description', 'po not received', 'po to be received', 'po received'],
};

const chartPalette = ['#2459ff', '#14b8a6', '#f59e0b', '#8b5cf6', '#ef4444', '#22c55e', '#06b6d4', '#f97316'];

const state = {
  opportunities: [],
  columns: [...DEFAULT_COLUMNS],
  mappings: {},
  currency: 'INR',
  workbook: {
    sourceName: '',
    sheets: {},
    sheetNames: [],
    selectedSheet: ALL_SHEETS_VALUE,
  },
  compare: {
    leftSheet: '',
    rightSheet: '',
  },
  auth: {
    users: [],
    currentUserId: null,
    reviewRequests: [],
    notifications: [],
    statusRequestTargetId: null,
    lastActivityAt: null,
    security: {
      sessionTimeoutMinutes: DEFAULT_SESSION_TIMEOUT_MINUTES,
    },
  },
  forecast: {
    scenario: 'base',
    horizonMonths: 6,
    probabilityBoost: 0,
  },
  filters: {
    search: '',
    stage: '',
    owner: '',
    priority: '',
  },
  ui: {
    activePage: DEFAULT_APP_PAGE,
    appTitle: DEFAULT_APP_TITLE,
    importDataOnly: false,
    analyticsColumn: ALL_ANALYTICS_COLUMNS_VALUE,
  },
  sort: {
    key: null,
    dir: 'asc',
  },
  charts: {
    stage: null,
    owner: null,
    trend: null,
    probability: null,
    forecast: null,
    compare: null,
    analytics: null,
  },
  history: [],
  future: [],
  editingId: null,
  recordFormMode: 'direct',
  lastUpdated: null,
};

const sessionRuntime = {
  monitorId: null,
  activityBound: false,
  lastPersistAt: 0,
};

const elements = {
  appShell: document.getElementById('appShell'),
  authScreen: document.getElementById('authScreen'),
  pageNav: document.getElementById('pageNav'),
  pageTabs: Array.from(document.querySelectorAll('button[data-page-tab]')),
  pagePanels: Array.from(document.querySelectorAll('.app-page[data-page]')),
  pageHeroEyebrow: document.getElementById('pageHeroEyebrow'),
  pageHeroTitle: document.getElementById('pageHeroTitle'),
  pageHeroDescription: document.getElementById('pageHeroDescription'),
  pageHeroContextChip: document.getElementById('pageHeroContextChip'),
  appTitle: document.getElementById('appTitle'),
  loginForm: document.getElementById('loginForm'),
  loginEmail: document.getElementById('loginEmail'),
  loginPassword: document.getElementById('loginPassword'),
  loginHintText: document.getElementById('loginHintText'),
  revealDefaultPasswordBtn: document.getElementById('revealDefaultPasswordBtn'),
  defaultPasswordHint: document.getElementById('defaultPasswordHint'),
  defaultPasswordValue: document.getElementById('defaultPasswordValue'),
  currentUserBadge: document.getElementById('currentUserBadge'),
  logoutBtn: document.getElementById('logoutBtn'),
  topbarNotificationCount: document.getElementById('topbarNotificationCount'),
  pendingCreateRequestCount: document.getElementById('pendingCreateRequestCount'),
  sessionCountdown: document.getElementById('sessionCountdown'),
  importFileLabel: document.getElementById('importFileLabel'),
  fileInput: document.getElementById('fileInput'),
  importDataOnlyToggle: document.getElementById('importDataOnlyToggle'),
  sheetSelect: document.getElementById('sheetSelect'),
  currencySelect: document.getElementById('currencySelect'),
  autoLoadBtn: document.getElementById('autoLoadBtn'),
  addRecordBtn: document.getElementById('addRecordBtn'),
  addColumnBtn: document.getElementById('addColumnBtn'),
  exportXlsxBtn: document.getElementById('exportXlsxBtn'),
  exportCsvBtn: document.getElementById('exportCsvBtn'),
  undoBtn: document.getElementById('undoBtn'),
  redoBtn: document.getElementById('redoBtn'),
  resetDataBtn: document.getElementById('resetDataBtn'),
  themeSelect: document.getElementById('themeSelect'),
  themeToggleBtn: document.getElementById('themeToggleBtn'),
  densityToggleBtn: document.getElementById('densityToggleBtn'),
  focusModeBtn: document.getElementById('focusModeBtn'),
  presentationLockBtn: document.getElementById('presentationLockBtn'),
  presentationLockBadge: document.getElementById('presentationLockBadge'),
  loadDemoBtn: document.getElementById('loadDemoBtn'),
  searchInput: document.getElementById('searchInput'),
  stageFilter: document.getElementById('stageFilter'),
  ownerFilter: document.getElementById('ownerFilter'),
  priorityFilter: document.getElementById('priorityFilter'),
  clearFiltersBtn: document.getElementById('clearFiltersBtn'),
  onboarding: document.getElementById('onboarding'),
  table: document.getElementById('opportunityTable'),
  tableHead: document.querySelector('#opportunityTable thead'),
  tableBody: document.querySelector('#opportunityTable tbody'),
  tableCountLabel: document.getElementById('tableCountLabel'),
  kanbanBoard: document.getElementById('kanbanBoard'),
  recordModal: document.getElementById('recordModal'),
  closeModalBtn: document.getElementById('closeModalBtn'),
  cancelModalBtn: document.getElementById('cancelModalBtn'),
  modalTitle: document.getElementById('modalTitle'),
  recordForm: document.getElementById('recordForm'),
  formFields: document.getElementById('formFields'),
  toastContainer: document.getElementById('toastContainer'),
  lastUpdatedLabel: document.getElementById('lastUpdatedLabel'),
  kpiTotalOpps: document.getElementById('kpiTotalOpps'),
  kpiPipelineValue: document.getElementById('kpiPipelineValue'),
  kpiWeightedValue: document.getElementById('kpiWeightedValue'),
  kpiAvgProbability: document.getElementById('kpiAvgProbability'),
  kpiWinRate: document.getElementById('kpiWinRate'),
  kpiClosingSoon: document.getElementById('kpiClosingSoon'),
  stageChart: document.getElementById('stageChart'),
  ownerChart: document.getElementById('ownerChart'),
  trendChart: document.getElementById('trendChart'),
  probabilityChart: document.getElementById('probabilityChart'),
  compareLeftSheetSelect: document.getElementById('compareLeftSheetSelect'),
  compareRightSheetSelect: document.getElementById('compareRightSheetSelect'),
  swapCompareSheetsBtn: document.getElementById('swapCompareSheetsBtn'),
  exportCompareCsvBtn: document.getElementById('exportCompareCsvBtn'),
  printCompareReportBtn: document.getElementById('printCompareReportBtn'),
  compareHelperText: document.getElementById('compareHelperText'),
  compareKpiOppsDelta: document.getElementById('compareKpiOppsDelta'),
  compareKpiOppsValues: document.getElementById('compareKpiOppsValues'),
  compareKpiPipelineDelta: document.getElementById('compareKpiPipelineDelta'),
  compareKpiPipelineValues: document.getElementById('compareKpiPipelineValues'),
  compareKpiWeightedDelta: document.getElementById('compareKpiWeightedDelta'),
  compareKpiWeightedValues: document.getElementById('compareKpiWeightedValues'),
  compareKpiProbabilityDelta: document.getElementById('compareKpiProbabilityDelta'),
  compareKpiProbabilityValues: document.getElementById('compareKpiProbabilityValues'),
  sheetCompareChart: document.getElementById('sheetCompareChart'),
  adminSection: document.getElementById('adminSection'),
  createUserForm: document.getElementById('createUserForm'),
  newUserName: document.getElementById('newUserName'),
  newUserEmail: document.getElementById('newUserEmail'),
  newUserPassword: document.getElementById('newUserPassword'),
  newUserRole: document.getElementById('newUserRole'),
  userTableBody: document.getElementById('userTableBody'),
  reviewSection: document.getElementById('reviewSection'),
  reviewQueueCount: document.getElementById('reviewQueueCount'),
  reviewTableBody: document.getElementById('reviewTableBody'),
  notificationsSection: document.getElementById('notificationsSection'),
  markAllReadBtn: document.getElementById('markAllReadBtn'),
  notificationsList: document.getElementById('notificationsList'),
  securitySection: document.getElementById('securitySection'),
  adminSecuritySettings: document.getElementById('adminSecuritySettings'),
  sessionTimeoutForm: document.getElementById('sessionTimeoutForm'),
  sessionTimeoutSelect: document.getElementById('sessionTimeoutSelect'),
  changePasswordForm: document.getElementById('changePasswordForm'),
  currentPasswordInput: document.getElementById('currentPasswordInput'),
  newPasswordInput: document.getElementById('newPasswordInput'),
  confirmNewPasswordInput: document.getElementById('confirmNewPasswordInput'),
  sessionStatusText: document.getElementById('sessionStatusText'),
  statusRequestModal: document.getElementById('statusRequestModal'),
  statusRequestForm: document.getElementById('statusRequestForm'),
  statusRequestOpportunityLabel: document.getElementById('statusRequestOpportunityLabel'),
  proposedStageSelect: document.getElementById('proposedStageSelect'),
  statusRequestNote: document.getElementById('statusRequestNote'),
  closeStatusRequestModalBtn: document.getElementById('closeStatusRequestModalBtn'),
  cancelStatusRequestBtn: document.getElementById('cancelStatusRequestBtn'),
  forecastScenarioSelect: document.getElementById('forecastScenarioSelect'),
  forecastHorizonSelect: document.getElementById('forecastHorizonSelect'),
  forecastBoostRange: document.getElementById('forecastBoostRange'),
  forecastBoostValue: document.getElementById('forecastBoostValue'),
  forecastWeightedValue: document.getElementById('forecastWeightedValue'),
  forecastBestCaseValue: document.getElementById('forecastBestCaseValue'),
  forecastLikelyDeals: document.getElementById('forecastLikelyDeals'),
  forecastChart: document.getElementById('forecastChart'),
  analyticsColumnSelect: document.getElementById('analyticsColumnSelect'),
  analyticsHelperText: document.getElementById('analyticsHelperText'),
  analyticsTotalRows: document.getElementById('analyticsTotalRows'),
  analyticsFilledValues: document.getElementById('analyticsFilledValues'),
  analyticsUniqueValues: document.getElementById('analyticsUniqueValues'),
  analyticsDetectedType: document.getElementById('analyticsDetectedType'),
  analyticsBreakdownLabelHeader: document.getElementById('analyticsBreakdownLabelHeader'),
  analyticsBreakdownBody: document.getElementById('analyticsBreakdownBody'),
  analyticsDetailChart: document.getElementById('analyticsDetailChart'),
  exportAnalyticsCsvBtn: document.getElementById('exportAnalyticsCsvBtn'),
  printAnalyticsReportBtn: document.getElementById('printAnalyticsReportBtn'),
  busyOverlay: document.getElementById('busyOverlay'),
  busyMessage: document.getElementById('busyMessage'),
};

document.addEventListener('DOMContentLoaded', init);

function init() {
  state.mappings = detectMappings(state.columns);
  state.ui.activePage = sanitizeAppPage(localStorage.getItem(UI_PAGE_KEY));
  state.ui.appTitle = sanitizeAppTitle(localStorage.getItem(APP_TITLE_KEY));
  state.ui.importDataOnly = sanitizeImportDataOnlyPreference(localStorage.getItem(IMPORT_DATA_ONLY_KEY));
  applyTheme(localStorage.getItem(THEME_KEY) || inferPreferredTheme());
  applyDensity(localStorage.getItem(DENSITY_KEY) || DEFAULT_DENSITY);
  applyFocusMode(localStorage.getItem(FOCUS_MODE_KEY) === '1');
  applyPresentationLock(localStorage.getItem(PRESENTATION_LOCK_KEY) === '1');
  applyAppTitle(state.ui.appTitle, { persist: false });
  initializeAuthHint();
  bindEvents();
  initializeSessionTimeoutMonitoring();
  updateSheetSelector();
  updateCompareSheetSelectors();

  const loaded = loadStateFromStorage();
  ensureDefaultSuperAdminUser();

  if (!loaded) {
    saveStateToStorage();
  }

  syncControlValues();
  renderAll();

  if (loaded) {
    showToast('Loaded saved workspace data.', 'success');
    return;
  }
}

function bindEvents() {
  if (elements.pageNav) {
    elements.pageNav.addEventListener('click', (event) => {
      const button = event.target.closest('button[data-page-tab]');
      if (!button) {
        return;
      }

      setActiveAppPage(button.dataset.pageTab);
    });
  }

  elements.loginForm.addEventListener('submit', (event) => {
    event.preventDefault();
    handleLogin();
  });

  elements.logoutBtn.addEventListener('click', () => {
    logoutCurrentUser();
  });

  elements.changePasswordForm.addEventListener('submit', (event) => {
    event.preventDefault();
    handleChangePassword();
  });

  elements.sessionTimeoutForm.addEventListener('submit', (event) => {
    event.preventDefault();
    handleSessionTimeoutUpdate();
  });

  elements.fileInput.addEventListener('change', async (event) => {
    const file = event.target.files?.[0];
    if (!file) {
      return;
    }

    await importFromFile(file);
    event.target.value = '';
  });

  if (elements.importDataOnlyToggle) {
    elements.importDataOnlyToggle.addEventListener('change', (event) => {
      const enabled = Boolean(event.target.checked);
      state.ui.importDataOnly = enabled;
      localStorage.setItem(IMPORT_DATA_ONLY_KEY, enabled ? '1' : '0');
      showToast(enabled ? 'Import mode: Data-only (no headers).' : 'Import mode: Auto-detect headers.', 'success');
    });
  }

  elements.sheetSelect.addEventListener('change', (event) => {
    const selectedSheet = event.target.value;
    if (!state.workbook.sheetNames.length) {
      return;
    }

    applyWorkbookSelection(selectedSheet, {
      trackHistory: state.opportunities.length > 0,
      silent: false,
    });
  });

  elements.currencySelect.addEventListener('change', (event) => {
    state.currency = event.target.value || 'INR';
    saveStateToStorage();
    renderAll();
    showToast(`Currency switched to ${state.currency}.`, 'success');
  });

  elements.compareLeftSheetSelect.addEventListener('change', (event) => {
    state.compare.leftSheet = event.target.value || '';
    ensureCompareSheetSelection();
    saveStateToStorage();
    renderAll();
  });

  elements.compareRightSheetSelect.addEventListener('change', (event) => {
    state.compare.rightSheet = event.target.value || '';
    ensureCompareSheetSelection();
    saveStateToStorage();
    renderAll();
  });

  elements.swapCompareSheetsBtn.addEventListener('click', () => {
    if (!state.workbook.sheetNames.length) {
      return;
    }

    const previousLeft = state.compare.leftSheet;
    state.compare.leftSheet = state.compare.rightSheet;
    state.compare.rightSheet = previousLeft;

    ensureCompareSheetSelection();
    saveStateToStorage();
    renderAll();
  });

  elements.createUserForm.addEventListener('submit', (event) => {
    event.preventDefault();
    handleCreateUser();
  });

  elements.userTableBody.addEventListener('click', (event) => {
    const button = event.target.closest('button[data-user-action]');
    if (!button) {
      return;
    }

    const action = button.dataset.userAction;
    const userId = button.dataset.userId;

    if (action === 'reset-password') {
      handleAdminPasswordReset(userId);
    }
  });

  elements.reviewTableBody.addEventListener('click', (event) => {
    const button = event.target.closest('button[data-review-action]');
    if (!button) {
      return;
    }

    const action = button.dataset.reviewAction;
    const requestId = button.dataset.requestId;

    if (action === 'approve') {
      handleReviewDecision(requestId, 'approved');
      return;
    }

    if (action === 'reject') {
      handleReviewDecision(requestId, 'rejected');
    }
  });

  elements.notificationsList.addEventListener('click', (event) => {
    const button = event.target.closest('button[data-notification-action]');
    if (!button) {
      return;
    }

    const action = button.dataset.notificationAction;
    const notificationId = button.dataset.notificationId;

    if (action === 'read') {
      markNotificationRead(notificationId);
    }
  });

  elements.markAllReadBtn.addEventListener('click', () => {
    markAllNotificationsRead();
  });

  elements.exportCompareCsvBtn.addEventListener('click', () => {
    exportCompareReportCsv();
  });

  elements.printCompareReportBtn.addEventListener('click', () => {
    openCompareReportPrintView();
  });

  if (elements.exportAnalyticsCsvBtn) {
    elements.exportAnalyticsCsvBtn.addEventListener('click', () => {
      exportColumnAnalyticsCsv();
    });
  }

  if (elements.printAnalyticsReportBtn) {
    elements.printAnalyticsReportBtn.addEventListener('click', () => {
      openColumnAnalyticsPrintView();
    });
  }

  elements.autoLoadBtn.addEventListener('click', async () => {
    const loaded = await loadDefaultWorkbook({ silent: false });
    if (!loaded) {
      showToast(`Could not find ${DEFAULT_FILE_NAME} in project root.`, 'error');
    }
  });

  elements.loadDemoBtn.addEventListener('click', () => {
    loadDemoData();
  });

  elements.addRecordBtn.addEventListener('click', () => {
    if (isManagerLevel()) {
      addOpportunityInlineRow();
      return;
    }

    openRecordModal();
  });

  if (elements.addColumnBtn) {
    elements.addColumnBtn.addEventListener('click', () => {
      promptAddColumn();
    });
  }

  elements.exportXlsxBtn.addEventListener('click', () => {
    exportToXlsx();
  });

  elements.exportCsvBtn.addEventListener('click', () => {
    exportToCsv();
  });

  elements.undoBtn.addEventListener('click', () => {
    undo();
  });

  elements.redoBtn.addEventListener('click', () => {
    redo();
  });

  elements.resetDataBtn.addEventListener('click', () => {
    resetData();
  });

  if (elements.pendingCreateRequestCount) {
    elements.pendingCreateRequestCount.addEventListener('click', () => {
      openPendingCreateRequestQueue();
    });
  }

  if (elements.themeSelect) {
    elements.themeSelect.addEventListener('change', (event) => {
      const nextTheme = event.target.value;
      applyTheme(nextTheme);
      renderAll();
      showToast(`Theme switched to ${sanitizeTheme(nextTheme)}.`, 'success');
    });
  }

  elements.themeToggleBtn.addEventListener('click', () => {
    cycleTheme();
    renderAll();
  });

  if (elements.densityToggleBtn) {
    elements.densityToggleBtn.addEventListener('click', () => {
      const currentMode = sanitizeDensityMode(document.documentElement.getAttribute('data-density'));
      const nextMode = currentMode === 'compact' ? 'comfortable' : 'compact';
      applyDensity(nextMode);
      showToast(
        nextMode === 'compact' ? 'Compact density enabled.' : 'Comfortable density enabled.',
        'success',
      );
    });
  }

  if (elements.revealDefaultPasswordBtn) {
    elements.revealDefaultPasswordBtn.addEventListener('click', () => {
      toggleDefaultPasswordHint();
    });
  }

  if (elements.focusModeBtn) {
    elements.focusModeBtn.addEventListener('click', () => {
      const nextValue = !isFocusModeEnabled();
      applyFocusMode(nextValue);
      renderAll();
      showToast(nextValue ? 'Focus mode enabled.' : 'Focus mode disabled.', 'success');
    });
  }

  if (elements.presentationLockBtn) {
    elements.presentationLockBtn.addEventListener('click', () => {
      const nextValue = !isPresentationLockEnabled();
      applyPresentationLock(nextValue, { showToastMessage: true });
      renderAll();
    });
  }

  elements.forecastScenarioSelect.addEventListener('change', (event) => {
    const nextScenario = event.target.value || 'base';
    applyForecastScenario(nextScenario, { showToastMessage: true });
    saveStateToStorage();
    renderAll();
  });

  elements.forecastHorizonSelect.addEventListener('change', (event) => {
    const months = Number(event.target.value);
    state.forecast.horizonMonths = Number.isFinite(months) ? Math.max(1, months) : 6;
    state.forecast.scenario = detectForecastScenario(
      state.forecast.horizonMonths,
      state.forecast.probabilityBoost,
    );
    saveStateToStorage();
    renderAll();
  });

  elements.forecastBoostRange.addEventListener('input', (event) => {
    const boost = Number(event.target.value);
    state.forecast.probabilityBoost = Number.isFinite(boost) ? boost : 0;
    state.forecast.scenario = detectForecastScenario(
      state.forecast.horizonMonths,
      state.forecast.probabilityBoost,
    );
    saveStateToStorage();
    renderAll();
  });

  if (elements.analyticsColumnSelect) {
    elements.analyticsColumnSelect.addEventListener('change', (event) => {
      state.ui.analyticsColumn = String(event.target.value || ALL_ANALYTICS_COLUMNS_VALUE).trim();
      renderAll();
    });
  }

  elements.searchInput.addEventListener('input', (event) => {
    state.filters.search = event.target.value || '';
    renderAll();
  });

  elements.stageFilter.addEventListener('change', (event) => {
    state.filters.stage = event.target.value || '';
    renderAll();
  });

  elements.ownerFilter.addEventListener('change', (event) => {
    state.filters.owner = event.target.value || '';
    renderAll();
  });

  elements.priorityFilter.addEventListener('change', (event) => {
    state.filters.priority = normalizePriorityValue(event.target.value, { allowEmpty: true });
    renderAll();
  });

  elements.clearFiltersBtn.addEventListener('click', () => {
    state.filters = { search: '', stage: '', owner: '', priority: '' };
    elements.searchInput.value = '';
    renderAll();
  });

  elements.table.addEventListener('click', handleTableClick);
  elements.table.addEventListener('dblclick', handleTableHeaderDoubleClick);
  elements.table.addEventListener('change', handleCellSelectChange);
  elements.table.addEventListener('blur', handleCellEditorBlur, true);
  elements.table.addEventListener('keydown', handleCellEditorKeydown);

  if (elements.appTitle) {
    elements.appTitle.addEventListener('keydown', handleAppTitleKeydown);
    elements.appTitle.addEventListener('blur', handleAppTitleBlur);
  }

  elements.recordForm.addEventListener('submit', (event) => {
    event.preventDefault();
    saveRecordFromModal();
  });

  elements.closeModalBtn.addEventListener('click', closeRecordModal);
  elements.cancelModalBtn.addEventListener('click', closeRecordModal);

  elements.recordModal.addEventListener('click', (event) => {
    if (event.target === elements.recordModal) {
      closeRecordModal();
    }
  });

  elements.statusRequestForm.addEventListener('submit', (event) => {
    event.preventDefault();
    submitStatusRequest();
  });

  elements.cancelStatusRequestBtn.addEventListener('click', closeStatusRequestModal);
  elements.closeStatusRequestModalBtn.addEventListener('click', closeStatusRequestModal);

  elements.statusRequestModal.addEventListener('click', (event) => {
    if (event.target === elements.statusRequestModal) {
      closeStatusRequestModal();
    }
  });

  elements.kanbanBoard.addEventListener('dragstart', onKanbanDragStart);
  elements.kanbanBoard.addEventListener('dragend', onKanbanDragEnd);
  elements.kanbanBoard.addEventListener('dragover', onKanbanDragOver);
  elements.kanbanBoard.addEventListener('dragleave', onKanbanDragLeave);
  elements.kanbanBoard.addEventListener('drop', onKanbanDrop);

  elements.kanbanBoard.addEventListener('change', (event) => {
    const select = event.target.closest('.card-stage-select');
    if (!select) {
      return;
    }

    const recordId = select.dataset.id;
    const nextStage = select.value;
    moveRecordToStage(recordId, nextStage);
  });

  elements.kanbanBoard.addEventListener('click', (event) => {
    const button = event.target.closest('button[data-action="request-status"]');
    if (!button) {
      return;
    }

    openStatusRequestModal(button.dataset.id);
  });

  document.addEventListener('keydown', (event) => {
    if (event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey) {
      const altKey = String(event.key || '').toLowerCase();

      if (altKey === 'l') {
        event.preventDefault();
        const nextValue = !isPresentationLockEnabled();
        applyPresentationLock(nextValue, { showToastMessage: true });
        renderAll();
        return;
      }

      if (event.key === '0') {
        event.preventDefault();
        const nextValue = !isFocusModeEnabled();
        applyFocusMode(nextValue);
        renderAll();
        showToast(nextValue ? 'Focus mode enabled.' : 'Focus mode disabled.', 'success');
        return;
      }

      const shortcutPage = PAGE_SHORTCUT_MAP[event.key];
      if (shortcutPage) {
        event.preventDefault();
        setActiveAppPage(shortcutPage);
        return;
      }
    }

    const isMac = navigator.platform.toLowerCase().includes('mac');
    const metaKey = isMac ? event.metaKey : event.ctrlKey;

    if (!metaKey) {
      return;
    }

    const key = event.key.toLowerCase();

    if (key === 's') {
      event.preventDefault();
      saveStateToStorage();
      showToast('Saved to local workspace.', 'success');
    }

    if (key === 'z' && !event.shiftKey) {
      event.preventDefault();
      undo();
    }

    if (key === 'y' || (key === 'z' && event.shiftKey)) {
      event.preventDefault();
      redo();
    }
  });
}

function initializeSessionTimeoutMonitoring() {
  if (!sessionRuntime.activityBound) {
    const activityEvents = ['pointerdown', 'keydown', 'mousedown', 'touchstart', 'scroll'];
    activityEvents.forEach((eventName) => {
      window.addEventListener(
        eventName,
        () => {
          registerUserActivity();
        },
        { passive: true },
      );
    });

    document.addEventListener('visibilitychange', () => {
      if (!document.hidden) {
        evaluateSessionTimeout();
      }
    });

    sessionRuntime.activityBound = true;
  }

  if (sessionRuntime.monitorId) {
    clearInterval(sessionRuntime.monitorId);
  }

  sessionRuntime.monitorId = window.setInterval(() => {
    evaluateSessionTimeout();
  }, SESSION_TIMEOUT_CHECK_INTERVAL_MS);

  updateSessionStatusLabel();
}

function sanitizeSessionTimeoutMinutes(value) {
  const parsed = Number(value);
  if (SESSION_TIMEOUT_OPTIONS_MINUTES.includes(parsed)) {
    return parsed;
  }

  return DEFAULT_SESSION_TIMEOUT_MINUTES;
}

function getSessionTimeoutMinutes() {
  return sanitizeSessionTimeoutMinutes(state.auth.security?.sessionTimeoutMinutes);
}

function getSessionTimeoutMs() {
  return getSessionTimeoutMinutes() * 60 * 1000;
}

function handleSessionTimeoutUpdate() {
  if (guardPresentationLock('Session timeout updates')) {
    return;
  }

  if (!isSuperAdmin()) {
    showToast('Only super admin can change session timeout.', 'error');
    return;
  }

  const currentUser = getCurrentUser();
  if (!currentUser) {
    showToast('Please log in again.', 'error');
    return;
  }

  const selected = sanitizeSessionTimeoutMinutes(elements.sessionTimeoutSelect.value);
  const current = getSessionTimeoutMinutes();

  if (selected === current) {
    showToast(`Session timeout is already set to ${selected} minutes.`, 'success');
    return;
  }

  state.auth.security.sessionTimeoutMinutes = selected;
  createSessionTimeoutAuditNotification({
    previousMinutes: current,
    nextMinutes: selected,
    changedBy: currentUser,
  });
  registerUserActivity({ persist: true, force: true });
  saveStateToStorage();
  renderAll();
  evaluateSessionTimeout();
  showToast(`Session timeout updated to ${selected} minutes.`, 'success');
}

function createSessionTimeoutAuditNotification({ previousMinutes, nextMinutes, changedBy }) {
  const actorLabel = String(changedBy?.name || changedBy?.email || 'Super Admin').trim();

  const recipients = state.auth.users.filter((user) =>
    [ROLES.SUPER_ADMIN, ROLES.SPECIALIST_MANAGER].includes(normalizeRoleValue(user.role)),
  );

  const recipientIds = new Set(recipients.map((user) => user.id));
  if (changedBy?.id) {
    recipientIds.add(changedBy.id);
  }

  recipientIds.forEach((userId) => {
    createNotification({
      userId,
      title: 'Session Timeout Policy Updated',
      message: `${actorLabel} changed inactivity timeout from ${previousMinutes} to ${nextMinutes} minutes.`,
      type: 'audit',
    });
  });
}

function registerUserActivity(options = {}) {
  const { persist = false, force = false } = options;
  const user = getCurrentUser();

  if (!user) {
    return;
  }

  const now = Date.now();
  state.auth.lastActivityAt = now;
  updateSessionStatusLabel();

  const shouldPersist =
    force || persist || now - sessionRuntime.lastPersistAt >= SESSION_ACTIVITY_PERSIST_INTERVAL_MS;

  if (shouldPersist) {
    sessionRuntime.lastPersistAt = now;
    saveStateToStorage();
  }
}

function evaluateSessionTimeout() {
  const user = getCurrentUser();

  if (!user) {
    updateSessionStatusLabel();
    return;
  }

  const lastActivityAt = Number(state.auth.lastActivityAt);
  if (!Number.isFinite(lastActivityAt) || lastActivityAt <= 0) {
    registerUserActivity({ persist: true, force: true });
    return;
  }

  const sessionTimeoutMs = getSessionTimeoutMs();
  const inactiveMs = Date.now() - lastActivityAt;
  if (inactiveMs >= sessionTimeoutMs) {
    const timeoutMinutes = getSessionTimeoutMinutes();
    logoutCurrentUser({
      message: `Session ended after ${timeoutMinutes} minutes of inactivity. Please sign in again.`,
      type: 'error',
    });
    return;
  }

  updateSessionStatusLabel();
}

function getRemainingSessionMs() {
  const user = getCurrentUser();
  if (!user) {
    return getSessionTimeoutMs();
  }

  const lastActivityAt = Number(state.auth.lastActivityAt);
  if (!Number.isFinite(lastActivityAt) || lastActivityAt <= 0) {
    return getSessionTimeoutMs();
  }

  return Math.max(0, getSessionTimeoutMs() - (Date.now() - lastActivityAt));
}

function formatClockDuration(durationMs) {
  const totalSeconds = Math.max(0, Math.ceil(durationMs / 1000));
  const minutes = Math.floor(totalSeconds / 60)
    .toString()
    .padStart(2, '0');
  const seconds = (totalSeconds % 60).toString().padStart(2, '0');
  return `${minutes}:${seconds}`;
}

function updateSessionStatusLabel() {
  if (!elements.sessionStatusText || !elements.sessionCountdown) {
    return;
  }

  const user = getCurrentUser();
  if (!user) {
    elements.sessionCountdown.classList.add('hidden');
    elements.sessionStatusText.textContent = `Auto-logout after ${getSessionTimeoutMinutes()} minutes of inactivity.`;
    return;
  }

  const remainingMs = getRemainingSessionMs();
  const countdown = formatClockDuration(remainingMs);
  elements.sessionCountdown.classList.remove('hidden');
  elements.sessionCountdown.textContent = countdown;

  const suffix = user.mustChangePassword ? ' Password reset required: please change it now.' : '';
  elements.sessionStatusText.textContent = `Auto-logout in ${countdown} if inactive (${getSessionTimeoutMinutes()} min policy).${suffix}`;
}

function isStrongPassword(password) {
  const value = String(password || '');
  return value.length >= 8 && /[A-Za-z]/.test(value) && /\d/.test(value);
}

function generateTemporaryPassword() {
  const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789!@#$%';
  const length = 12;
  const chars = [];

  if (window.crypto && typeof window.crypto.getRandomValues === 'function') {
    const bytes = new Uint8Array(length);
    window.crypto.getRandomValues(bytes);
    for (let i = 0; i < length; i += 1) {
      chars.push(alphabet[bytes[i] % alphabet.length]);
    }
  } else {
    for (let i = 0; i < length; i += 1) {
      chars.push(alphabet[Math.floor(Math.random() * alphabet.length)]);
    }
  }

  return chars.join('');
}

function handleChangePassword() {
  if (guardPresentationLock('Password changes')) {
    return;
  }

  const currentUser = getCurrentUser();
  if (!currentUser) {
    showToast('Please log in again.', 'error');
    return;
  }

  const currentPassword = String(elements.currentPasswordInput.value || '');
  const newPassword = String(elements.newPasswordInput.value || '');
  const confirmPassword = String(elements.confirmNewPasswordInput.value || '');

  if (!currentPassword || !newPassword || !confirmPassword) {
    showToast('Please complete all password fields.', 'error');
    return;
  }

  if (currentPassword !== String(currentUser.password || '')) {
    showToast('Current password is incorrect.', 'error');
    return;
  }

  if (newPassword !== confirmPassword) {
    showToast('New password and confirmation do not match.', 'error');
    return;
  }

  if (newPassword === currentPassword) {
    showToast('New password must be different from current password.', 'error');
    return;
  }

  if (!isStrongPassword(newPassword)) {
    showToast('Password must be at least 8 characters with letters and numbers.', 'error');
    return;
  }

  currentUser.password = newPassword;
  currentUser.mustChangePassword = false;
  currentUser.passwordUpdatedAt = new Date().toISOString();

  elements.changePasswordForm.reset();
  registerUserActivity({ persist: true, force: true });
  saveStateToStorage();
  renderAll();
  showToast('Password updated successfully.', 'success');
}

async function importFromFile(file) {
  if (!window.XLSX) {
    showToast('Excel parser is not available. Please refresh.', 'error');
    return;
  }

  if (guardPresentationLock('File import')) {
    return;
  }

  setBusyState(true, `Importing ${file.name}...`);

  try {
    const buffer = await file.arrayBuffer();
    const hasExistingRows = state.opportunities.length > 0;
    const appendToExisting = hasExistingRows
      ? confirm('Add imported records to existing app data?\n\nOK = Add to current data\nCancel = Replace current data')
      : false;

    importFromArrayBuffer(buffer, file.name, {
      trackHistory: hasExistingRows,
      append: appendToExisting,
      forceNoHeader: Boolean(state.ui.importDataOnly),
    });
  } catch (error) {
    console.error(error);
    showToast('Could not import the selected file.', 'error');
  } finally {
    setBusyState(false);
  }
}

async function loadDefaultWorkbook({ silent }) {
  if (guardPresentationLock('Default file loading')) {
    return false;
  }

  const shouldShowBusy = !silent;

  if (shouldShowBusy) {
    setBusyState(true, `Loading ${DEFAULT_FILE_NAME}...`);
  }

  try {
    const response = await fetch(encodeURI(DEFAULT_FILE_NAME), { cache: 'no-store' });
    if (!response.ok) {
      return false;
    }

    const buffer = await response.arrayBuffer();
    importFromArrayBuffer(buffer, DEFAULT_FILE_NAME, {
      trackHistory: false,
      silent,
      forceNoHeader: Boolean(state.ui.importDataOnly),
    });
    return true;
  } catch {
    return false;
  } finally {
    if (shouldShowBusy) {
      setBusyState(false);
    }
  }
}

function isBusinessOpportunitiesWorkbook(sourceName) {
  const normalized = String(sourceName || '').trim().toLowerCase();
  if (!normalized) {
    return false;
  }

  const defaultName = DEFAULT_FILE_NAME.toLowerCase();
  return (
    normalized === defaultName ||
    normalized.endsWith(`/${defaultName}`) ||
    normalized.endsWith(`\\${defaultName}`)
  );
}

function importFromArrayBuffer(buffer, sourceName, options = {}) {
  const { trackHistory = false, silent = false, append = false, forceNoHeader = false } = options;

  if (!window.XLSX) {
    showToast('Excel parser is not available.', 'error');
    return;
  }

  try {
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
    const preserveWorkbookHeaders = isBusinessOpportunitiesWorkbook(sourceName);
    const effectiveForceNoHeader = forceNoHeader && !preserveWorkbookHeaders;
    const sheets = extractWorkbookSheets(workbook, { forceNoHeader: effectiveForceNoHeader });
    const usableSheetNames = Object.keys(sheets).filter((sheetName) => (sheets[sheetName] || []).length > 0);

    if (!usableSheetNames.length) {
      showToast('No usable rows found across sheets.', 'error');
      return;
    }

    if (append) {
      const rowsToAppend = usableSheetNames.flatMap((sheetName) =>
        cloneRowsWithSheet(sheets[sheetName] || [], sheetName),
      );

      if (!rowsToAppend.length) {
        showToast('Imported workbook has no rows to append.', 'error');
        return;
      }

      appendImportedRows(rowsToAppend, {
        trackHistory,
        silent,
        sourceName,
      });
      return;
    }

    setWorkbookContext({
      sourceName,
      sheets,
      sheetNames: usableSheetNames,
    });

    const defaultSelection = usableSheetNames.length > 1 ? ALL_SHEETS_VALUE : usableSheetNames[0];
    const applied = applyWorkbookSelection(defaultSelection, {
      trackHistory,
      silent: true,
    });

    if (!applied) {
      return;
    }

    if (!silent) {
      const scopeLabel =
        defaultSelection === ALL_SHEETS_VALUE
          ? `all ${usableSheetNames.length} sheets`
          : `sheet "${defaultSelection}"`;
      showToast(`Imported ${state.opportunities.length} records from ${sourceName} (${scopeLabel}).`, 'success');
    }
  } catch (error) {
    console.error(error);
    showToast('Unable to parse this Excel/CSV file.', 'error');
  }
}

function appendImportedRows(rows, options = {}) {
  const { trackHistory = false, silent = false, sourceName = 'Imported Workbook' } = options;

  const appendedRows = rows.map((row) => ({
    ...row,
    _id: createId(),
  }));

  const mergedRows = [...state.opportunities.map((row) => ({ ...row })), ...appendedRows];
  clearWorkbookContext();
  hydrateData(mergedRows, trackHistory, { includeDefaultColumns: false });

  if (!silent) {
    showToast(`Added ${appendedRows.length} records from ${sourceName}.`, 'success');
  }
}

function extractWorkbookSheets(workbook, options = {}) {
  const { forceNoHeader = false } = options;
  const result = {};

  (workbook.SheetNames || []).forEach((sheetName) => {
    const worksheet = workbook.Sheets[sheetName];
    const rawRows = parseSheetRowsWithHeaderCorrection(worksheet, { forceNoHeader });

    result[sheetName] = normalizeRows(rawRows);
  });

  return result;
}

function parseSheetRowsWithHeaderCorrection(worksheet, options = {}) {
  const { forceNoHeader = false } = options;

  if (!worksheet || !window.XLSX) {
    return [];
  }

  if (forceNoHeader) {
    return parseSheetRowsWithoutHeader(worksheet);
  }

  let headerShift = 0;
  let parsedRows = parseSheetRowsFromStart(worksheet, headerShift);

  while (headerShift < 3 && shouldShiftHeaderRow(parsedRows)) {
    headerShift += 1;
    parsedRows = parseSheetRowsFromStart(worksheet, headerShift);
  }

  if (shouldTreatFirstRowAsData(parsedRows)) {
    const rowsWithoutHeader = parseSheetRowsWithoutHeader(worksheet);
    if (rowsWithoutHeader.length) {
      return rowsWithoutHeader;
    }
  }

  return parsedRows;
}

function parseSheetRowsFromStart(worksheet, startRow) {
  return XLSX.utils.sheet_to_json(worksheet, {
    defval: '',
    raw: false,
    range: startRow,
  });
}

function shouldShiftHeaderRow(rows) {
  if (!Array.isArray(rows) || !rows.length) {
    return false;
  }

  const headerKeys = Object.keys(rows[0] || {});
  if (!headerKeys.length) {
    return false;
  }

  const emptyHeaders = headerKeys.filter((key) => /^__EMPTY/i.test(String(key))).length;
  const emptyHeaderRatio = headerKeys.length ? emptyHeaders / headerKeys.length : 0;

  const mostlyEmptyHeaders = headerKeys.length >= 4 && emptyHeaderRatio >= 0.5;
  const hasMergedTitleHeader = headerKeys.some((key) => {
    const text = String(key || '').trim();
    return text.length > 28 && !/^__EMPTY/i.test(text);
  });

  const secondRow = rows[1] || null;
  const secondRowTextCellCount = secondRow
    ? Object.values(secondRow).filter((value) => {
        const text = String(value ?? '').trim();
        if (!text) {
          return false;
        }

        return Number.isNaN(Number(text));
      }).length
    : 0;

  const secondRowLooksLikeHeaders = secondRow
    ? secondRowTextCellCount >= Math.max(3, Math.floor(headerKeys.length * 0.35))
    : false;

  return mostlyEmptyHeaders || (hasMergedTitleHeader && secondRowLooksLikeHeaders);
}

function shouldTreatFirstRowAsData(rows) {
  if (!Array.isArray(rows) || !rows.length) {
    return false;
  }

  const firstRow = rows[0] || {};
  const headerKeys = Object.keys(firstRow);
  if (headerKeys.length < 3) {
    return false;
  }

  const knownHeaderHits = headerKeys.filter((key) => isKnownHeaderLabel(key)).length;
  if (knownHeaderHits >= 1) {
    return false;
  }

  const headerCategories = headerKeys.map((key) => categorizeHeaderCandidateToken(key));
  const firstRowCategories = headerKeys.map((key) => categorizeHeaderCandidateToken(firstRow[key]));
  const profileSimilarity = computeHeaderCategorySimilarity(headerCategories, firstRowCategories);

  const numericOrBooleanHeaderCount = headerKeys.filter(
    (key) => isHeaderDetectionNumericToken(key) || isHeaderDetectionBooleanToken(key),
  ).length;
  const numericOrBooleanHeaderRatio = headerKeys.length
    ? numericOrBooleanHeaderCount / headerKeys.length
    : 0;

  return profileSimilarity >= 0.55 && numericOrBooleanHeaderRatio >= 0.2;
}

function parseSheetRowsWithoutHeader(worksheet) {
  if (!worksheet || !window.XLSX) {
    return [];
  }

  const matrixRows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    defval: '',
    raw: false,
    blankrows: false,
  });

  const cleanedRows = matrixRows
    .filter((row) => Array.isArray(row))
    .map((row) => row.map((value) => normalizeValue(value)))
    .filter((row) => row.some((value) => hasMeaningfulCellValue(value)));

  if (!cleanedRows.length) {
    return [];
  }

  const maxColumns = Math.max(...cleanedRows.map((row) => row.length));
  if (!Number.isFinite(maxColumns) || maxColumns <= 0) {
    return [];
  }

  const generatedHeaders = Array.from({ length: maxColumns }, (_, index) => `Column ${index + 1}`);

  return cleanedRows
    .map((row) => {
      const mapped = {};

      generatedHeaders.forEach((header, index) => {
        mapped[header] = normalizeValue(row[index]);
      });

      return mapped;
    })
    .filter((row) => Object.values(row).some((value) => hasMeaningfulCellValue(value)));
}

function isKnownHeaderLabel(value) {
  const token = normalizeToken(value);
  if (!token) {
    return false;
  }

  const knownLabels = [
    ...DEFAULT_COLUMNS,
    ...Object.values(FALLBACK_FIELD_KEYS),
    ...Object.values(FIELD_ALIASES).flat(),
  ];

  return knownLabels.some((label) => {
    const knownToken = normalizeToken(label);
    if (!knownToken) {
      return false;
    }

    return token === knownToken || token.includes(knownToken) || knownToken.includes(token);
  });
}

function isHeaderDetectionNumericToken(value) {
  const text = String(value ?? '').trim();
  if (!text) {
    return false;
  }

  const normalized = text.replace(/,/g, '').replace(/\s+/g, '');
  return /^-?\d+(\.\d+)?%?$/.test(normalized);
}

function isHeaderDetectionBooleanToken(value) {
  return /^(yes|no|true|false|y|n)$/i.test(String(value ?? '').trim());
}

function categorizeHeaderCandidateToken(value) {
  const text = String(value ?? '').trim();
  if (!text) {
    return 'empty';
  }

  if (/^[-–—]+$/.test(text)) {
    return 'symbol';
  }

  if (isHeaderDetectionBooleanToken(text)) {
    return 'boolean';
  }

  if (isHeaderDetectionNumericToken(text)) {
    return 'number';
  }

  const parsedDate = parseDate(text);
  if (parsedDate) {
    return 'date';
  }

  return text.length > 24 ? 'long-text' : 'text';
}

function computeHeaderCategorySimilarity(leftCategories, rightCategories) {
  const maxLength = Math.max(leftCategories.length, rightCategories.length);
  if (!maxLength) {
    return 0;
  }

  let comparable = 0;
  let matches = 0;

  for (let index = 0; index < maxLength; index += 1) {
    const left = leftCategories[index] || 'empty';
    const right = rightCategories[index] || 'empty';

    if (left === 'empty' && right === 'empty') {
      continue;
    }

    comparable += 1;
    if (left === right) {
      matches += 1;
    }
  }

  return comparable ? matches / comparable : 0;
}

function setWorkbookContext({ sourceName, sheets, sheetNames }) {
  state.workbook = {
    sourceName,
    sheets,
    sheetNames,
    selectedSheet: sheetNames.length > 1 ? ALL_SHEETS_VALUE : sheetNames[0] || ALL_SHEETS_VALUE,
  };

  if (sheetNames.length) {
    state.compare.leftSheet = sheetNames[0] || '';
    state.compare.rightSheet = sheetNames[1] || sheetNames[0] || '';
  }

  updateSheetSelector();
  updateCompareSheetSelectors();
}

function clearWorkbookContext() {
  state.workbook = {
    sourceName: '',
    sheets: {},
    sheetNames: [],
    selectedSheet: ALL_SHEETS_VALUE,
  };

  state.compare.leftSheet = '';
  state.compare.rightSheet = '';

  updateSheetSelector();
  updateCompareSheetSelectors();
}

function applyWorkbookSelection(selection, options = {}) {
  const { trackHistory = false, silent = false } = options;

  if (!state.workbook.sheetNames.length) {
    return false;
  }

  let nextSelection = selection;

  if (nextSelection === ALL_SHEETS_VALUE && state.workbook.sheetNames.length <= 1) {
    nextSelection = state.workbook.sheetNames[0];
  }

  if (nextSelection !== ALL_SHEETS_VALUE && !state.workbook.sheetNames.includes(nextSelection)) {
    nextSelection = state.workbook.sheetNames[0];
  }

  const rows = buildRowsForWorkbookSelection(nextSelection);
  if (!rows.length) {
    showToast('Selected sheet has no usable records.', 'error');
    return false;
  }

  state.workbook.selectedSheet = nextSelection;
  updateSheetSelector();
  ensureCompareSheetSelection();
  updateCompareSheetSelectors();

  hydrateData(rows, trackHistory, { includeDefaultColumns: false });

  if (!silent) {
    const selectedLabel = nextSelection === ALL_SHEETS_VALUE ? 'all sheets' : `sheet "${nextSelection}"`;
    showToast(`Now showing ${selectedLabel} (${rows.length} records).`, 'success');
  }

  return true;
}

function buildRowsForWorkbookSelection(selection) {
  if (selection === ALL_SHEETS_VALUE) {
    return state.workbook.sheetNames.flatMap((sheetName) =>
      cloneRowsWithSheet(state.workbook.sheets[sheetName] || [], sheetName),
    );
  }

  return cloneRowsWithSheet(state.workbook.sheets[selection] || [], selection);
}

function cloneRowsWithSheet(rows, sheetName) {
  const sheetColumn = 'Source Sheet';

  return rows.map((row) => {
    const cloned = { ...row };
    if (!String(cloned[sheetColumn] ?? '').trim()) {
      cloned[sheetColumn] = sheetName;
    }

    return cloned;
  });
}

function updateSheetSelector() {
  const hasSheets = state.workbook.sheetNames.length > 0;
  const sheetCount = state.workbook.sheetNames.length;

  elements.sheetSelect.innerHTML = '';

  if (!hasSheets) {
    const option = document.createElement('option');
    option.value = ALL_SHEETS_VALUE;
    option.textContent = 'No workbook loaded';
    elements.sheetSelect.appendChild(option);
    elements.sheetSelect.disabled = true;
    return;
  }

  if (sheetCount > 1) {
    const allOption = document.createElement('option');
    allOption.value = ALL_SHEETS_VALUE;
    allOption.textContent = `All Sheets (${sheetCount})`;
    elements.sheetSelect.appendChild(allOption);
  }

  state.workbook.sheetNames.forEach((sheetName) => {
    const option = document.createElement('option');
    option.value = sheetName;
    option.textContent = sheetName;
    elements.sheetSelect.appendChild(option);
  });

  const availableValues = [
    ...(sheetCount > 1 ? [ALL_SHEETS_VALUE] : []),
    ...state.workbook.sheetNames,
  ];

  if (!availableValues.includes(state.workbook.selectedSheet)) {
    state.workbook.selectedSheet = sheetCount > 1 ? ALL_SHEETS_VALUE : state.workbook.sheetNames[0];
  }

  elements.sheetSelect.value = state.workbook.selectedSheet;
  elements.sheetSelect.disabled = sheetCount <= 1;
}

function ensureCompareSheetSelection() {
  const sheetNames = state.workbook.sheetNames;

  if (sheetNames.length < 2) {
    state.compare.leftSheet = sheetNames[0] || '';
    state.compare.rightSheet = sheetNames[0] || '';
    return;
  }

  if (!sheetNames.includes(state.compare.leftSheet)) {
    state.compare.leftSheet = sheetNames[0];
  }

  if (!sheetNames.includes(state.compare.rightSheet) || state.compare.rightSheet === state.compare.leftSheet) {
    state.compare.rightSheet = sheetNames.find((name) => name !== state.compare.leftSheet) || sheetNames[0];
  }
}

function updateCompareSheetSelectors() {
  const sheetNames = state.workbook.sheetNames;
  const canCompare = sheetNames.length >= 2;

  elements.compareLeftSheetSelect.innerHTML = '';
  elements.compareRightSheetSelect.innerHTML = '';

  if (!canCompare) {
    const leftOption = document.createElement('option');
    leftOption.value = '';
    leftOption.textContent = 'Sheet A';
    const rightOption = document.createElement('option');
    rightOption.value = '';
    rightOption.textContent = 'Sheet B';

    elements.compareLeftSheetSelect.appendChild(leftOption);
    elements.compareRightSheetSelect.appendChild(rightOption);
    elements.compareLeftSheetSelect.disabled = true;
    elements.compareRightSheetSelect.disabled = true;
    elements.swapCompareSheetsBtn.disabled = true;
    elements.exportCompareCsvBtn.disabled = true;
    elements.printCompareReportBtn.disabled = true;
    return;
  }

  ensureCompareSheetSelection();

  sheetNames.forEach((sheetName) => {
    const leftOption = document.createElement('option');
    leftOption.value = sheetName;
    leftOption.textContent = sheetName;

    const rightOption = document.createElement('option');
    rightOption.value = sheetName;
    rightOption.textContent = sheetName;

    elements.compareLeftSheetSelect.appendChild(leftOption);
    elements.compareRightSheetSelect.appendChild(rightOption);
  });

  elements.compareLeftSheetSelect.value = state.compare.leftSheet;
  elements.compareRightSheetSelect.value = state.compare.rightSheet;
  elements.compareLeftSheetSelect.disabled = false;
  elements.compareRightSheetSelect.disabled = false;
  elements.swapCompareSheetsBtn.disabled = false;
  elements.exportCompareCsvBtn.disabled = false;
  elements.printCompareReportBtn.disabled = false;
}

function syncWorkbookWithCurrentRows() {
  if (!state.workbook.sheetNames.length) {
    return;
  }

  const activeSheet = state.workbook.selectedSheet;
  const sourceSheetKey = 'Source Sheet';

  if (activeSheet !== ALL_SHEETS_VALUE && state.workbook.sheetNames.includes(activeSheet)) {
    state.workbook.sheets[activeSheet] = state.opportunities.map((row) => {
      const cloned = { ...row };
      cloned[sourceSheetKey] = activeSheet;
      return cloned;
    });

    return;
  }

  const grouped = new Map(state.workbook.sheetNames.map((sheetName) => [sheetName, []]));

  state.opportunities.forEach((row) => {
    const candidate = String(row[sourceSheetKey] || '').trim();
    const targetSheet = state.workbook.sheetNames.includes(candidate)
      ? candidate
      : state.workbook.sheetNames[0];

    const cloned = { ...row };
    cloned[sourceSheetKey] = targetSheet;
    grouped.get(targetSheet).push(cloned);
  });

  state.workbook.sheetNames.forEach((sheetName) => {
    state.workbook.sheets[sheetName] = grouped.get(sheetName) || [];
  });
}

function rebuildWorkbookContextFromRowsIfPossible() {
  if (state.workbook.sheetNames.length) {
    return;
  }

  const sourceSheetKey = 'Source Sheet';
  const sheetNames = uniqueValues(state.opportunities.map((row) => row[sourceSheetKey]));

  if (!sheetNames.length) {
    return;
  }

  const sheets = {};

  sheetNames.forEach((sheetName) => {
    sheets[sheetName] = state.opportunities
      .filter((row) => String(row[sourceSheetKey] || '').trim() === sheetName)
      .map((row) => ({ ...row }));
  });

  setWorkbookContext({
    sourceName: 'Local Snapshot',
    sheets,
    sheetNames,
  });
}

function loadDemoData() {
  if (guardPresentationLock('Demo data loading')) {
    return;
  }

  clearWorkbookContext();

  const demoRows = [
    {
      _id: createId(),
      Company: 'Aster Labs',
      Opportunity: 'Enterprise Security Rollout',
      Stage: 'Proposal',
      Value: 1800000,
      Probability: 62,
      Owner: 'Nisha',
      Priority: 'High',
      'Close Date': isoDateFromOffset(18),
      'Next Action': 'Finalize commercial terms',
      Notes: 'Legal review expected this week',
    },
    {
      _id: createId(),
      Company: 'Bluekart Retail',
      Opportunity: 'Analytics Dashboard Subscription',
      Stage: 'Negotiation',
      Value: 950000,
      Probability: 78,
      Owner: 'Rahul',
      Priority: 'Medium',
      'Close Date': isoDateFromOffset(10),
      'Next Action': 'Procurement approval call',
      Notes: 'Need SOC2 compliance document',
    },
    {
      _id: createId(),
      Company: 'CityBuild Infra',
      Opportunity: 'Project Management Suite',
      Stage: 'Qualified',
      Value: 640000,
      Probability: 45,
      Owner: 'Aanya',
      Priority: 'High',
      'Close Date': isoDateFromOffset(40),
      'Next Action': 'Demo for PMO team',
      Notes: 'Interested in annual contract',
    },
    {
      _id: createId(),
      Company: 'DeltaCare Hospitals',
      Opportunity: 'Patient Workflow Automation',
      Stage: 'Lead',
      Value: 450000,
      Probability: 22,
      Owner: 'Kiran',
      Priority: 'Low',
      'Close Date': isoDateFromOffset(65),
      'Next Action': 'Schedule discovery session',
      Notes: 'Requires integration details',
    },
    {
      _id: createId(),
      Company: 'EcoFleet Mobility',
      Opportunity: 'IoT Command Platform',
      Stage: 'Closed Won',
      Value: 2200000,
      Probability: 100,
      Owner: 'Rahul',
      Priority: 'High',
      'Close Date': isoDateFromOffset(-4),
      'Next Action': 'Kickoff implementation',
      Notes: 'Won after 3rd negotiation round',
    },
    {
      _id: createId(),
      Company: 'FinMosaic',
      Opportunity: 'Risk Compliance Engine',
      Stage: 'Closed Lost',
      Value: 1200000,
      Probability: 0,
      Owner: 'Nisha',
      Priority: 'Medium',
      'Close Date': isoDateFromOffset(-9),
      'Next Action': 'Quarterly re-engagement',
      Notes: 'Lost on pricing',
    },
  ];

  hydrateData(demoRows, state.opportunities.length > 0);
  showToast('Loaded demo dataset.', 'success');
}

function hydrateData(rows, trackHistory, options = {}) {
  const { includeDefaultColumns = state.workbook.sheetNames.length === 0 } = options;

  if (trackHistory) {
    snapshotForUndo();
  }

  state.opportunities = rows.map((row) => ({ ...row }));

  const importedColumns = deriveColumns(state.opportunities);
  state.columns = mergeWithDefaultColumns(importedColumns, { includeDefaultColumns });
  state.mappings = detectMappings(state.columns);

  applyDefaultsToRows(state.opportunities);
  rebuildWorkbookContextFromRowsIfPossible();
  state.lastUpdated = new Date().toISOString();

  saveStateToStorage();
  renderAll();
}

function normalizeRows(rawRows) {
  const normalizedRows = rawRows
    .map((rawRow) => normalizeSingleRow(rawRow))
    .filter((row) => {
      if (!row) {
        return false;
      }

      return Object.entries(row).some(([key, value]) => {
        if (key === '_id') {
          return false;
        }

        return String(value ?? '').trim() !== '';
      });
    });

  const requiredDescriptionColumn = resolveDescriptionOfOpportunityColumn(normalizedRows);
  const filteredRows = requiredDescriptionColumn
    ? normalizedRows.filter((row) => hasMeaningfulCellValue(row[requiredDescriptionColumn]))
    : normalizedRows;

  return pruneLowSignalColumns(filteredRows);
}

function resolveDescriptionOfOpportunityColumn(rows) {
  if (!Array.isArray(rows) || !rows.length) {
    return null;
  }

  const targetToken = normalizeToken('Description of the Opportunity');
  const columnNames = uniqueValues(
    rows.flatMap((row) => Object.keys(row || {}).filter((column) => column !== '_id')),
  );

  if (!columnNames.length) {
    return null;
  }

  const exactMatch = columnNames.find((columnName) => normalizeToken(columnName) === targetToken);
  if (exactMatch) {
    return exactMatch;
  }

  return (
    columnNames.find((columnName) => {
      const token = normalizeToken(columnName);
      return token.includes(targetToken) || targetToken.includes(token);
    }) || null
  );
}

function normalizeSingleRow(rawRow) {
  if (!rawRow || typeof rawRow !== 'object') {
    return null;
  }

  const row = { _id: createId() };

  Object.entries(rawRow).forEach(([key, value]) => {
    const cleanKey = String(key).trim();
    if (!cleanKey) {
      return;
    }

    row[cleanKey] = normalizeValue(value);
  });

  return row;
}

function pruneLowSignalColumns(rows) {
  if (!Array.isArray(rows) || !rows.length) {
    return [];
  }

  const columnStats = new Map();

  rows.forEach((row) => {
    Object.entries(row).forEach(([columnName, value]) => {
      if (columnName === '_id') {
        return;
      }

      if (!columnStats.has(columnName)) {
        columnStats.set(columnName, {
          total: 0,
          nonEmpty: 0,
        });
      }

      const stats = columnStats.get(columnName);
      stats.total += 1;

      if (hasMeaningfulCellValue(value)) {
        stats.nonEmpty += 1;
      }
    });
  });

  const columnsToDrop = new Set();

  columnStats.forEach((stats, columnName) => {
    if (!isPlaceholderColumnName(columnName)) {
      return;
    }

    const nonEmptyRatio = stats.total ? stats.nonEmpty / stats.total : 0;
    if (stats.nonEmpty === 0 || nonEmptyRatio < 0.18) {
      columnsToDrop.add(columnName);
    }
  });

  if (!columnsToDrop.size) {
    return rows;
  }

  return rows.map((row) => {
    const nextRow = {};

    Object.entries(row).forEach(([columnName, value]) => {
      if (!columnsToDrop.has(columnName)) {
        nextRow[columnName] = value;
      }
    });

    return nextRow;
  });
}

function isPlaceholderColumnName(columnName) {
  const value = String(columnName || '').trim();
  if (!value) {
    return true;
  }

  return PLACEHOLDER_COLUMN_PATTERNS.some((pattern) => pattern.test(value));
}

function hasMeaningfulCellValue(value) {
  const text = String(value ?? '').trim();
  if (!text) {
    return false;
  }

  return !['-', '--'].includes(text);
}

function normalizeValue(value) {
  if (value === null || value === undefined) {
    return '';
  }

  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : '';
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.toISOString().slice(0, 10);
  }

  const text = String(value).trim();
  if (!text) {
    return '';
  }

  const numberCandidate = text.replace(/[,%\s]/g, '').replace(/[^\d.-]/g, '');
  if (/^-?\d+(\.\d+)?$/.test(numberCandidate)) {
    const parsed = Number(numberCandidate);
    if (Number.isFinite(parsed)) {
      return parsed;
    }
  }

  if (/\d{4}-\d{2}-\d{2}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}/.test(text)) {
    const date = new Date(text);
    if (!Number.isNaN(date.getTime())) {
      return date.toISOString().slice(0, 10);
    }
  }

  return text;
}

function deriveColumns(rows) {
  const columns = new Set();

  rows.forEach((row) => {
    Object.keys(row).forEach((key) => {
      if (key !== '_id') {
        columns.add(key);
      }
    });
  });

  return [...columns];
}

function mergeWithDefaultColumns(columns, options = {}) {
  const { includeDefaultColumns = true } = options;
  const merged = [...new Set(columns.filter(Boolean))];

  if (!merged.length) {
    return [...DEFAULT_COLUMNS];
  }

  if (!includeDefaultColumns) {
    return merged;
  }

  DEFAULT_COLUMNS.forEach((col) => {
    if (!merged.includes(col)) {
      merged.push(col);
    }
  });

  return merged;
}

function detectMappings(columns) {
  const mappings = {};

  Object.entries(FIELD_ALIASES).forEach(([field, aliases]) => {
    const best = findBestColumnMatch(columns, aliases);
    if (best) {
      mappings[field] = best;
      return;
    }

    const fallback = FALLBACK_FIELD_KEYS[field];
    if (columns.includes(fallback)) {
      mappings[field] = fallback;
    }
  });

  return mappings;
}

function findBestColumnMatch(columns, aliases) {
  let bestColumn = null;
  let bestScore = -1;

  const normalizedAliases = aliases.map((alias) => normalizeToken(alias));

  columns.forEach((column) => {
    const normalizedColumn = normalizeToken(column);

    normalizedAliases.forEach((alias) => {
      let score = 0;

      if (normalizedColumn === alias) {
        score = 100;
      } else if (normalizedColumn.includes(alias)) {
        score = 75;
      } else if (alias.includes(normalizedColumn)) {
        score = 60;
      }

      if (score > bestScore) {
        bestScore = score;
        bestColumn = column;
      }
    });
  });

  return bestColumn;
}

function normalizeToken(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function resolveFieldKey(field) {
  const mapped = state.mappings[field];
  if (mapped && state.columns.includes(mapped)) {
    return mapped;
  }

  const fallback = FALLBACK_FIELD_KEYS[field];
  if (fallback && state.columns.includes(fallback)) {
    return fallback;
  }

  const aliases = FIELD_ALIASES[field] || [];
  const dynamic = state.columns.find((col) => {
    const normalizedCol = normalizeToken(col);
    return aliases.some((alias) => normalizedCol.includes(normalizeToken(alias)));
  });

  if (dynamic) {
    return dynamic;
  }

  return fallback || state.columns[0];
}

function applyDefaultsToRows(rows) {
  const stageKey = resolveFieldKey('stage');
  const probabilityKey = resolveFieldKey('probability');
  const priorityKey = resolveFieldKey('priority');
  const hasPriorityColumn = state.columns.includes(priorityKey);

  rows.forEach((row) => {
    if (!row._id) {
      row._id = createId();
    }

    state.columns.forEach((column) => {
      if (!(column in row)) {
        row[column] = '';
      }
    });

    if (!String(row[stageKey] || '').trim()) {
      row[stageKey] = BASE_STAGE_ORDER[0];
    }

    if (String(row[probabilityKey] || '').trim() === '') {
      row[probabilityKey] = 50;
    }

    if (hasPriorityColumn) {
      row[priorityKey] = normalizePriorityValue(row[priorityKey], { allowEmpty: false, fallback: 'Medium' });
    }
  });
}

function normalizePriorityValue(value, options = {}) {
  const { allowEmpty = false, fallback = 'Medium' } = options;
  const raw = String(value ?? '').trim();

  if (!raw) {
    return allowEmpty ? '' : fallback;
  }

  const matched = PRIORITY_ORDER.find(
    (priorityOption) => priorityOption.toLowerCase() === raw.toLowerCase(),
  );

  if (matched) {
    return matched;
  }

  return allowEmpty ? '' : fallback;
}

function getFieldValue(row, field) {
  const key = resolveFieldKey(field);
  return row?.[key];
}

function setFieldValue(row, field, value) {
  const key = resolveFieldKey(field);
  if (!state.columns.includes(key)) {
    state.columns.push(key);
  }

  row[key] = value;
}

function renderAll() {
  renderAuthState();

  const currentUser = getCurrentUser();
  if (!currentUser) {
    return;
  }

  syncControlValues();
  updateCompareSheetSelectors();
  updateOnboardingVisibility();
  populateFilterOptions();

  const filteredRows = getFilteredRows();
  const forecastSummary = buildForecastSummary(filteredRows);

  updateKpis(filteredRows);
  updateForecastWidgets(forecastSummary);
  renderTable(filteredRows);
  renderKanban(filteredRows);
  renderCharts(filteredRows, forecastSummary);
  renderSheetComparison();
  renderColumnAnalytics(filteredRows);
  renderRolePanels();
  syncPresentationLockUiState();
  renderNotificationsPanel();
  syncPageNavigation();
  updateLastUpdatedLabel();
  updateUndoRedoButtons();
}

function sanitizeAppPage(pageValue) {
  const page = String(pageValue || '')
    .trim()
    .toLowerCase();

  if (APP_PAGE_KEYS.includes(page)) {
    return page;
  }

  return DEFAULT_APP_PAGE;
}

function sanitizeImportDataOnlyPreference(value) {
  return value === true || value === '1' || value === 'true';
}

function sanitizeAppTitle(titleValue) {
  const sanitized = String(titleValue || '')
    .replace(/\s+/g, ' ')
    .trim();

  if (!sanitized) {
    return DEFAULT_APP_TITLE;
  }

  return sanitized.slice(0, 120);
}

function applyAppTitle(titleValue, options = {}) {
  const { persist = true } = options;
  const normalized = sanitizeAppTitle(titleValue);
  state.ui.appTitle = normalized;

  document.title = normalized;

  if (elements.appTitle) {
    elements.appTitle.textContent = normalized;
  }

  if (persist) {
    localStorage.setItem(APP_TITLE_KEY, normalized);
  }
}

function updateAppTitleEditAccess() {
  if (!elements.appTitle) {
    return;
  }

  const canEdit = canDirectManageOpportunities();
  elements.appTitle.setAttribute('contenteditable', canEdit ? 'true' : 'false');
  elements.appTitle.setAttribute('aria-label', canEdit ? 'Editable app title' : 'App title');
  elements.appTitle.title = canEdit ? 'Edit title' : '';
}

function handleAppTitleKeydown(event) {
  if (event.key !== 'Enter') {
    return;
  }

  event.preventDefault();
  event.target.blur();
}

function handleAppTitleBlur(event) {
  if (!canDirectManageOpportunities()) {
    applyAppTitle(state.ui.appTitle, { persist: false });
    return;
  }

  const nextTitle = sanitizeAppTitle(event.target.textContent);
  if (nextTitle === state.ui.appTitle) {
    event.target.textContent = state.ui.appTitle;
    return;
  }

  applyAppTitle(nextTitle);
  showToast('Title updated.', 'success');
}

function setActiveAppPage(pageValue, options = {}) {
  const { persist = true } = options;
  const nextPage = sanitizeAppPage(pageValue);
  state.ui.activePage = nextPage;

  if (persist) {
    localStorage.setItem(UI_PAGE_KEY, nextPage);
  }

  syncPageNavigation();
}

function syncPageNavigation() {
  const activePage = sanitizeAppPage(state.ui.activePage);
  state.ui.activePage = activePage;

  elements.pageTabs.forEach((button) => {
    const buttonPage = sanitizeAppPage(button.dataset.pageTab);
    const isActive = buttonPage === activePage;

    button.classList.toggle('active', isActive);
    if (isActive) {
      button.setAttribute('aria-current', 'page');
    } else {
      button.removeAttribute('aria-current');
    }
  });

  elements.pagePanels.forEach((panel) => {
    const panelPage = String(panel.dataset.page || '')
      .trim()
      .toLowerCase();
    panel.classList.toggle('page-hidden', panelPage !== activePage);
  });

  updatePageHero(activePage);
}

function updatePageHero(activePage) {
  if (!elements.pageHeroTitle || !elements.pageHeroDescription || !elements.pageHeroEyebrow) {
    return;
  }

  const pageMeta = APP_PAGE_META[activePage] || APP_PAGE_META[DEFAULT_APP_PAGE];
  elements.pageHeroEyebrow.textContent = pageMeta.eyebrow;
  elements.pageHeroTitle.textContent = pageMeta.title;
  elements.pageHeroDescription.textContent = pageMeta.description;

  if (!elements.pageHeroContextChip) {
    return;
  }

  let contextText = 'Ready';

  if (activePage === 'overview') {
    contextText = `${formatInteger(state.opportunities.length)} records active`;
  } else if (activePage === 'workbench') {
    const stageCount = getStageOptions(state.opportunities).length;
    contextText = `${formatInteger(stageCount)} stages tracked`;
  } else if (activePage === 'insights') {
    const sheetCount = state.workbook.sheetNames.length;
    contextText = sheetCount ? `${formatInteger(sheetCount)} workbook sheets` : 'No workbook loaded';
  } else if (activePage === 'workflow') {
    const pendingCount = state.auth.reviewRequests.filter((request) => request.status === 'pending').length;
    contextText = `${formatInteger(pendingCount)} pending approvals`;
  } else if (activePage === 'security') {
    contextText = `${getSessionTimeoutMinutes()} min timeout policy`;
  }

  if (isFocusModeEnabled()) {
    contextText = `${contextText} · Focus mode`;
  }

  if (isPresentationLockEnabled()) {
    contextText = `${contextText} · Presentation lock`;
  }

  elements.pageHeroContextChip.textContent = contextText;
}

function normalizeEmail(email) {
  return String(email || '').trim().toLowerCase();
}

function getCurrentUser() {
  if (!state.auth.currentUserId) {
    return null;
  }

  return state.auth.users.find((user) => user.id === state.auth.currentUserId) || null;
}

function hasRole(...allowedRoles) {
  const user = getCurrentUser();
  if (!user) {
    return false;
  }

  return allowedRoles.includes(user.role);
}

function isSuperAdmin() {
  return hasRole(ROLES.SUPER_ADMIN);
}

function isManagerLevel() {
  return hasRole(ROLES.SPECIALIST_MANAGER, ROLES.SUPER_ADMIN);
}

function isStandardUser() {
  return hasRole(ROLES.TECHNOLOGIST);
}

function canDirectManageOpportunities() {
  return isManagerLevel() && !isPresentationLockEnabled();
}

function canSubmitStatusRequest() {
  return isStandardUser() && !isPresentationLockEnabled();
}

function renderAuthState() {
  const user = getCurrentUser();

  if (!user) {
    elements.authScreen.classList.remove('hidden');
    elements.appShell.classList.add('hidden');
    elements.currentUserBadge.classList.add('hidden');
    elements.logoutBtn.classList.add('hidden');
    elements.topbarNotificationCount.classList.add('hidden');
    if (elements.pendingCreateRequestCount) {
      elements.pendingCreateRequestCount.classList.add('hidden');
      elements.pendingCreateRequestCount.disabled = true;
    }
    elements.sessionCountdown.classList.add('hidden');
    updateSessionStatusLabel();
    updateAppTitleEditAccess();
    return;
  }

  elements.authScreen.classList.add('hidden');
  elements.appShell.classList.remove('hidden');
  elements.currentUserBadge.classList.remove('hidden');
  elements.logoutBtn.classList.remove('hidden');

  const displayName = String(user.name || user.email || 'User').trim();
  const roleLabel = ROLE_LABELS[user.role] || user.role;
  elements.currentUserBadge.textContent = `${displayName} · ${roleLabel}`;

  const unreadCount = getUnreadNotificationsCount(user.id);
  elements.topbarNotificationCount.textContent = String(unreadCount);

  if (unreadCount > 0) {
    elements.topbarNotificationCount.classList.remove('hidden');
  } else {
    elements.topbarNotificationCount.classList.add('hidden');
  }

  updateSessionStatusLabel();
  updateAppTitleEditAccess();
}

function renderRolePanels() {
  const presentationLocked = isPresentationLockEnabled();
  const managerLevel = isManagerLevel();
  const requestLevel = isStandardUser();

  elements.addRecordBtn.classList.toggle('hidden', !(managerLevel || requestLevel));
  elements.addRecordBtn.textContent = managerLevel ? '+ Add Opportunity' : 'Request Opportunity';
  elements.resetDataBtn.classList.toggle('hidden', !isSuperAdmin());
  elements.addRecordBtn.disabled = presentationLocked || (!managerLevel && !requestLevel);
  elements.resetDataBtn.disabled = !isSuperAdmin() || presentationLocked;

  if (elements.addColumnBtn) {
    elements.addColumnBtn.classList.toggle('hidden', !managerLevel);
    elements.addColumnBtn.disabled = presentationLocked || !managerLevel || isFocusModeEnabled();
  }

  updatePendingCreateRequestBadge();
  updateAppTitleEditAccess();

  if (isSuperAdmin()) {
    elements.adminSection.classList.remove('hidden');
    renderUserManagementPanel();
  } else {
    elements.adminSection.classList.add('hidden');
  }

  if (isManagerLevel()) {
    elements.reviewSection.classList.remove('hidden');
    renderReviewQueuePanel();
  } else {
    elements.reviewSection.classList.add('hidden');
  }

  elements.notificationsSection.classList.remove('hidden');
  elements.securitySection.classList.remove('hidden');
  elements.adminSecuritySettings.classList.toggle('hidden', !isSuperAdmin());
}

function getPendingCreateRequestCount() {
  return state.auth.reviewRequests.filter(
    (request) => request.status === 'pending' && String(request.requestType || 'status') === 'create',
  ).length;
}

function updatePendingCreateRequestBadge() {
  if (!elements.pendingCreateRequestCount) {
    return;
  }

  if (!isManagerLevel()) {
    elements.pendingCreateRequestCount.classList.add('hidden');
    elements.pendingCreateRequestCount.disabled = true;
    return;
  }

  const pendingCreateRequests = getPendingCreateRequestCount();
  const requestWord = pendingCreateRequests === 1 ? 'request' : 'requests';

  elements.pendingCreateRequestCount.textContent = `Create ${pendingCreateRequests}`;
  elements.pendingCreateRequestCount.setAttribute(
    'aria-label',
    `Open workflow queue with ${pendingCreateRequests} pending create ${requestWord}`,
  );
  elements.pendingCreateRequestCount.title = `Open workflow queue (${pendingCreateRequests} pending create ${requestWord})`;

  const isHidden = pendingCreateRequests <= 0;
  elements.pendingCreateRequestCount.classList.toggle('hidden', isHidden);
  elements.pendingCreateRequestCount.disabled = isHidden;
}

function openPendingCreateRequestQueue() {
  if (!isManagerLevel()) {
    return;
  }

  const pendingCreateRequests = getPendingCreateRequestCount();
  if (pendingCreateRequests <= 0) {
    return;
  }

  acknowledgePendingCreateBadgeClick();

  setActiveAppPage('workflow');

  requestAnimationFrame(() => {
    if (elements.reviewSection) {
      elements.reviewSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }

    const firstCreateRequestRow = getFirstPendingCreateRequestRow();
    if (firstCreateRequestRow) {
      highlightReviewRow(firstCreateRequestRow);
    }
  });

  showToast(
    pendingCreateRequests === 1
      ? 'Showing 1 pending create request.'
      : `Showing ${pendingCreateRequests} pending create requests.`,
    'success',
  );
}

function acknowledgePendingCreateBadgeClick() {
  const badge = elements.pendingCreateRequestCount;
  if (!(badge instanceof HTMLElement)) {
    return;
  }

  badge.classList.remove('badge-acknowledge');
  void badge.offsetWidth;
  badge.classList.add('badge-acknowledge');

  window.setTimeout(() => {
    badge.classList.remove('badge-acknowledge');
  }, 520);
}

function getFirstPendingCreateRequestRow() {
  if (!elements.reviewTableBody) {
    return null;
  }

  return elements.reviewTableBody.querySelector('tr[data-request-type="create"]');
}

function highlightReviewRow(row) {
  if (!(row instanceof HTMLElement)) {
    return;
  }

  row.scrollIntoView({ behavior: 'smooth', block: 'center' });
  row.classList.remove('review-row-highlight');
  void row.offsetWidth;
  row.classList.add('review-row-highlight');

  window.setTimeout(() => {
    row.classList.remove('review-row-highlight');
  }, 2600);
}

function normalizeRoleValue(role) {
  const value = String(role || '').trim().toLowerCase();

  if (value === 'manager') {
    return ROLES.SPECIALIST_MANAGER;
  }

  if (value === 'user') {
    return ROLES.TECHNOLOGIST;
  }

  if (Object.values(ROLES).includes(value)) {
    return value;
  }

  return ROLES.TECHNOLOGIST;
}

function sanitizeAuthState(rawAuth) {
  const safeUsers = Array.isArray(rawAuth?.users)
    ? rawAuth.users.map((user) => ({
        id: String(user.id || createId()),
        name: String(user.name || '').trim(),
        email: normalizeEmail(user.email),
        password: String(user.password || ''),
        role: normalizeRoleValue(user.role),
        mustChangePassword: Boolean(user.mustChangePassword),
        passwordUpdatedAt: user.passwordUpdatedAt || null,
        createdAt: user.createdAt || new Date().toISOString(),
        createdBy: String(user.createdBy || 'system'),
      }))
    : [];

  const rawCurrentUserId = String(rawAuth?.currentUserId || '').trim();
  const currentUserId = safeUsers.some((user) => user.id === rawCurrentUserId) ? rawCurrentUserId : null;
  const parsedLastActivityAt = Number(rawAuth?.lastActivityAt);
  const sessionTimeoutMinutes = sanitizeSessionTimeoutMinutes(rawAuth?.security?.sessionTimeoutMinutes);

  return {
    users: safeUsers,
    currentUserId,
    reviewRequests: Array.isArray(rawAuth?.reviewRequests)
      ? rawAuth.reviewRequests.map((request) => {
          const requestType = String(request.requestType || 'status').trim().toLowerCase() === 'create'
            ? 'create'
            : 'status';

          const safeDraft =
            requestType === 'create' && request.opportunityDraft && typeof request.opportunityDraft === 'object'
              ? Object.entries(request.opportunityDraft).reduce((acc, [key, value]) => {
                  const cleanKey = String(key || '').trim();
                  if (!cleanKey || cleanKey === '_id') {
                    return acc;
                  }

                  acc[cleanKey] = normalizeValue(value);
                  return acc;
                }, {})
              : null;

          return {
            id: String(request.id || createId()),
            requestType,
            opportunityDraft: safeDraft,
            opportunityId: String(request.opportunityId || ''),
            currentStage: String(request.currentStage || ''),
            proposedStage: String(request.proposedStage || ''),
            note: String(request.note || ''),
            status: String(request.status || 'pending'),
            submittedByUserId: String(request.submittedByUserId || ''),
            submittedAt: request.submittedAt || new Date().toISOString(),
            reviewedByUserId: request.reviewedByUserId ? String(request.reviewedByUserId) : null,
            reviewedAt: request.reviewedAt || null,
            reviewNote: String(request.reviewNote || ''),
          };
        })
      : [],
    notifications: Array.isArray(rawAuth?.notifications)
      ? rawAuth.notifications.map((notification) => ({
          id: String(notification.id || createId()),
          userId: String(notification.userId || ''),
          title: String(notification.title || 'Notification'),
          message: String(notification.message || ''),
          type: String(notification.type || 'info'),
          createdAt: notification.createdAt || new Date().toISOString(),
          readAt: notification.readAt || null,
        }))
      : [],
    statusRequestTargetId: null,
    lastActivityAt:
      Number.isFinite(parsedLastActivityAt) && parsedLastActivityAt > 0 ? parsedLastActivityAt : null,
    security: {
      sessionTimeoutMinutes,
    },
  };
}

function ensureDefaultSuperAdminUser() {
  if (!Array.isArray(state.auth.users)) {
    state.auth.users = [];
  }

  const existing = state.auth.users.find(
    (user) => normalizeEmail(user.email) === normalizeEmail(DEFAULT_SUPER_ADMIN_EMAIL),
  );

  if (existing) {
    existing.role = ROLES.SUPER_ADMIN;
    existing.name = existing.name || 'Mindbridge Super Admin';
    existing.password = existing.password || DEFAULT_SUPER_ADMIN_PASSWORD;
    const usingDefaultPassword = String(existing.password || '') === DEFAULT_SUPER_ADMIN_PASSWORD;
    existing.mustChangePassword = Boolean(existing.mustChangePassword) || usingDefaultPassword;
    existing.passwordUpdatedAt = existing.passwordUpdatedAt || new Date().toISOString();
    return;
  }

  state.auth.users.push({
    id: createId(),
    name: 'Mindbridge Super Admin',
    email: DEFAULT_SUPER_ADMIN_EMAIL,
    password: DEFAULT_SUPER_ADMIN_PASSWORD,
    role: ROLES.SUPER_ADMIN,
    mustChangePassword: true,
    passwordUpdatedAt: new Date().toISOString(),
    createdAt: new Date().toISOString(),
    createdBy: 'system',
  });
}

function handleLogin() {
  const email = normalizeEmail(elements.loginEmail.value);
  const password = String(elements.loginPassword.value || '');

  if (!email || !password) {
    showToast('Please enter both email and password.', 'error');
    return;
  }

  const user = state.auth.users.find(
    (candidate) => normalizeEmail(candidate.email) === email && String(candidate.password) === password,
  );

  if (!user) {
    showToast('Invalid email or password.', 'error');
    return;
  }

  state.auth.currentUserId = user.id;
  state.auth.statusRequestTargetId = null;
  state.auth.lastActivityAt = Date.now();
  sessionRuntime.lastPersistAt = state.auth.lastActivityAt;
  elements.loginForm.reset();
  saveStateToStorage();
  renderAll();
  if (user.mustChangePassword) {
    showToast('Login successful. Please change your password now.', 'error');
  } else {
    showToast(`Welcome ${user.name || user.email}!`, 'success');
  }
}

function logoutCurrentUser(options = {}) {
  const {
    showMessage = true,
    message = 'Logged out successfully.',
    type = 'success',
  } = options;

  state.auth.currentUserId = null;
  state.auth.statusRequestTargetId = null;
  state.auth.lastActivityAt = null;
  saveStateToStorage();
  renderAll();

  if (showMessage) {
    showToast(message, type);
  }
}

function renderUserManagementPanel() {
  if (!isSuperAdmin()) {
    return;
  }

  const presentationLocked = isPresentationLockEnabled();
  const users = [...state.auth.users].sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt))).reverse();

  elements.userTableBody.innerHTML = '';

  users.forEach((user) => {
    const isProtectedUser = normalizeRoleValue(user.role) === ROLES.SUPER_ADMIN;
    const isSelf = user.id === getCurrentUser()?.id;

    const actionCell = isProtectedUser || isSelf
      ? '<span class="muted">—</span>'
      : presentationLocked
        ? '<span class="inline-pill lock-inline-pill">Locked</span>'
        : `<button class="btn btn-ghost" type="button" data-user-action="reset-password" data-user-id="${escapeAttribute(
            user.id,
          )}">Reset Password</button>`;

    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${escapeHtml(user.name || '—')}</td>
      <td>${escapeHtml(user.email)}</td>
      <td>${escapeHtml(ROLE_LABELS[user.role] || user.role)}</td>
      <td>${escapeHtml(formatDateTime(user.createdAt))}</td>
      <td>${actionCell}</td>
    `;
    elements.userTableBody.appendChild(tr);
  });
}

function handleCreateUser() {
  if (guardPresentationLock('User creation')) {
    return;
  }

  if (!isSuperAdmin()) {
    showToast('Only super admin can create users.', 'error');
    return;
  }

  const name = String(elements.newUserName.value || '').trim();
  const email = normalizeEmail(elements.newUserEmail.value);
  const password = String(elements.newUserPassword.value || '');
  const role = normalizeRoleValue(elements.newUserRole.value);

  if (!name || !email || !password) {
    showToast('Please fill all user fields.', 'error');
    return;
  }

  if (![ROLES.SPECIALIST_MANAGER, ROLES.TECHNOLOGIST].includes(role)) {
    showToast('Invalid role selected.', 'error');
    return;
  }

  const duplicate = state.auth.users.some((user) => normalizeEmail(user.email) === email);
  if (duplicate) {
    showToast('A user with this email already exists.', 'error');
    return;
  }

  const creator = getCurrentUser();
  state.auth.users.push({
    id: createId(),
    name,
    email,
    password,
    role,
    mustChangePassword: true,
    passwordUpdatedAt: new Date().toISOString(),
    createdAt: new Date().toISOString(),
    createdBy: creator?.id || 'system',
  });

  elements.createUserForm.reset();
  elements.newUserRole.value = ROLES.SPECIALIST_MANAGER;
  saveStateToStorage();
  renderAll();
  showToast('User created successfully.', 'success');
}

function handleAdminPasswordReset(userId) {
  if (guardPresentationLock('Admin password reset')) {
    return;
  }

  if (!isSuperAdmin()) {
    showToast('Only super admin can reset passwords.', 'error');
    return;
  }

  const targetUser = state.auth.users.find((user) => user.id === userId);
  if (!targetUser) {
    showToast('User not found.', 'error');
    return;
  }

  const targetRole = normalizeRoleValue(targetUser.role);
  if (targetRole === ROLES.SUPER_ADMIN) {
    showToast('Super admin password cannot be reset from this action.', 'error');
    return;
  }

  if (targetUser.id === getCurrentUser()?.id) {
    showToast('Use Account Security section to change your own password.', 'error');
    return;
  }

  const suggested = generateTemporaryPassword();
  const input = prompt(`Set temporary password for ${targetUser.email}:`, suggested);

  if (input === null) {
    return;
  }

  const nextPassword = String(input || '').trim();
  if (!isStrongPassword(nextPassword)) {
    showToast('Temporary password must be at least 8 characters with letters and numbers.', 'error');
    return;
  }

  targetUser.password = nextPassword;
  targetUser.mustChangePassword = true;
  targetUser.passwordUpdatedAt = new Date().toISOString();

  createNotification({
    userId: targetUser.id,
    title: 'Password Reset Required',
    message: 'Your password was reset by Super Admin. Please change it after login.',
    type: 'security',
  });

  saveStateToStorage();
  renderAll();
  showToast(`Password reset complete for ${targetUser.email}. Share temporary password securely.`, 'success');
}

function renderReviewQueuePanel() {
  if (!isManagerLevel()) {
    return;
  }

  const presentationLocked = isPresentationLockEnabled();
  const pending = state.auth.reviewRequests
    .filter((request) => request.status === 'pending')
    .sort((a, b) => String(b.submittedAt).localeCompare(String(a.submittedAt)));

  elements.reviewQueueCount.textContent = `${pending.length} pending`;
  elements.reviewTableBody.innerHTML = '';

  if (!pending.length) {
    const row = document.createElement('tr');
    row.innerHTML = `<td colspan="7" class="empty-state">No pending requests.</td>`;
    elements.reviewTableBody.appendChild(row);
    return;
  }

  pending.forEach((request) => {
    const requestType = String(request.requestType || 'status');
    const isCreateRequest = requestType === 'create';
    const opportunity = state.opportunities.find((row) => row._id === request.opportunityId);
    const submitter = state.auth.users.find((user) => user.id === request.submittedByUserId);
    const draft = isCreateRequest && request.opportunityDraft && typeof request.opportunityDraft === 'object'
      ? request.opportunityDraft
      : null;

    const company = isCreateRequest
      ? String(draft?.[resolveFieldKey('company')] || draft?.[FALLBACK_FIELD_KEYS.company] || '').trim()
      : opportunity
        ? String(getFieldValue(opportunity, 'company') || '').trim()
        : '';
    const opportunityName = isCreateRequest
      ? String(draft?.[resolveFieldKey('opportunity')] || draft?.[FALLBACK_FIELD_KEYS.opportunity] || '').trim()
      : opportunity
        ? String(getFieldValue(opportunity, 'opportunity') || '').trim()
        : '';
    const label = company || opportunityName || 'Unknown Opportunity';
    const currentValue = isCreateRequest ? 'New Opportunity' : request.currentStage || '—';
    const proposedValue = isCreateRequest ? 'Create Opportunity' : request.proposedStage || '—';
    const requestNote = request.note || (isCreateRequest ? 'Requested a new opportunity submission.' : '—');

    const actionMarkup = presentationLocked
      ? '<span class="inline-pill lock-inline-pill">Locked</span>'
      : `<div class="table-action-btns">
          <button class="btn btn-primary" type="button" data-review-action="approve" data-request-id="${escapeAttribute(
            request.id,
          )}">Approve</button>
          <button class="btn btn-danger" type="button" data-review-action="reject" data-request-id="${escapeAttribute(
            request.id,
          )}">Reject</button>
        </div>`;

    const tr = document.createElement('tr');
    tr.dataset.reviewRequestId = request.id;
    tr.dataset.requestType = requestType;
    tr.innerHTML = `
      <td>${escapeHtml(label)}</td>
      <td>${escapeHtml(currentValue)}</td>
      <td>${escapeHtml(proposedValue)}</td>
      <td>${escapeHtml(submitter?.name || submitter?.email || 'Unknown')}</td>
      <td>${escapeHtml(formatDateTime(request.submittedAt))}</td>
      <td>${escapeHtml(requestNote)}</td>
      <td>${actionMarkup}</td>
    `;

    elements.reviewTableBody.appendChild(tr);
  });
}

function renderNotificationsPanel() {
  const currentUser = getCurrentUser();
  if (!currentUser) {
    return;
  }

  const presentationLocked = isPresentationLockEnabled();
  const list = state.auth.notifications
    .filter((notification) => notification.userId === currentUser.id)
    .sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));

  elements.notificationsList.innerHTML = '';

  if (!list.length) {
    const item = document.createElement('li');
    item.className = 'notification-item';
    item.innerHTML = '<div class="notification-message muted">No notifications yet.</div>';
    elements.notificationsList.appendChild(item);
    return;
  }

  list.forEach((notification) => {
    const item = document.createElement('li');
    item.className = `notification-item ${notification.readAt ? '' : 'unread'}`;

    item.innerHTML = `
      <div class="notification-head">
        <span class="notification-title">${escapeHtml(notification.title)}</span>
        <span class="inline-pill">${escapeHtml(formatDateTime(notification.createdAt))}</span>
      </div>
      <div class="notification-message">${escapeHtml(notification.message)}</div>
      <div class="notification-meta">
        <span class="muted">${escapeHtml(notification.type || 'info')}</span>
        ${
          notification.readAt
            ? '<span class="inline-pill">Read</span>'
            : presentationLocked
              ? '<span class="inline-pill lock-inline-pill">Locked</span>'
            : `<button class="btn btn-ghost" type="button" data-notification-action="read" data-notification-id="${escapeAttribute(
                notification.id,
              )}">Mark Read</button>`
        }
      </div>
    `;

    elements.notificationsList.appendChild(item);
  });
}

function createNotification({ userId, title, message, type = 'info' }) {
  state.auth.notifications.unshift({
    id: createId(),
    userId,
    title,
    message,
    type,
    createdAt: new Date().toISOString(),
    readAt: null,
  });

  if (state.auth.notifications.length > 5000) {
    state.auth.notifications.length = 5000;
  }
}

function getUnreadNotificationsCount(userId) {
  if (!userId) {
    return 0;
  }

  return state.auth.notifications.filter((notification) => notification.userId === userId && !notification.readAt)
    .length;
}

function markNotificationRead(notificationId) {
  if (guardPresentationLock('Notification updates')) {
    return;
  }

  const currentUser = getCurrentUser();
  if (!currentUser) {
    return;
  }

  const notification = state.auth.notifications.find(
    (item) => item.id === notificationId && item.userId === currentUser.id,
  );

  if (!notification || notification.readAt) {
    return;
  }

  notification.readAt = new Date().toISOString();
  saveStateToStorage();
  renderAll();
}

function markAllNotificationsRead() {
  if (guardPresentationLock('Notification updates')) {
    return;
  }

  const currentUser = getCurrentUser();
  if (!currentUser) {
    return;
  }

  let changed = false;
  state.auth.notifications.forEach((notification) => {
    if (notification.userId === currentUser.id && !notification.readAt) {
      notification.readAt = new Date().toISOString();
      changed = true;
    }
  });

  if (!changed) {
    return;
  }

  saveStateToStorage();
  renderAll();
  showToast('All notifications marked as read.', 'success');
}

function openStatusRequestModal(recordId) {
  if (guardPresentationLock('Status request submission')) {
    return;
  }

  if (!canSubmitStatusRequest()) {
    showToast('Only technologists can submit status requests.', 'error');
    return;
  }

  const record = state.opportunities.find((row) => row._id === recordId);
  if (!record) {
    showToast('Could not find selected opportunity.', 'error');
    return;
  }

  state.auth.statusRequestTargetId = recordId;

  const stageKey = resolveFieldKey('stage');
  const currentStage = String(record[stageKey] || BASE_STAGE_ORDER[0]).trim() || BASE_STAGE_ORDER[0];
  const company = String(getFieldValue(record, 'company') || '').trim();
  const oppName = String(getFieldValue(record, 'opportunity') || '').trim();
  const label = company || oppName || 'Selected Opportunity';

  elements.statusRequestOpportunityLabel.textContent = `${label} · Current Status: ${currentStage}`;

  const stageOptions = getStageOptions(state.opportunities);
  elements.proposedStageSelect.innerHTML = '';
  stageOptions.forEach((stage) => {
    const option = document.createElement('option');
    option.value = stage;
    option.textContent = stage;
    if (stage === currentStage) {
      option.selected = true;
    }

    elements.proposedStageSelect.appendChild(option);
  });

  elements.statusRequestNote.value = '';
  elements.statusRequestModal.classList.remove('hidden');
  elements.statusRequestModal.setAttribute('aria-hidden', 'false');
}

function closeStatusRequestModal() {
  state.auth.statusRequestTargetId = null;
  elements.statusRequestModal.classList.add('hidden');
  elements.statusRequestModal.setAttribute('aria-hidden', 'true');
  elements.statusRequestForm.reset();
}

function submitStatusRequest() {
  if (guardPresentationLock('Status request submission')) {
    return;
  }

  if (!canSubmitStatusRequest()) {
    showToast('Only technologists can submit status requests.', 'error');
    return;
  }

  const opportunityId = state.auth.statusRequestTargetId;
  const record = state.opportunities.find((row) => row._id === opportunityId);
  const currentUser = getCurrentUser();

  if (!record || !currentUser) {
    showToast('Unable to submit request. Please try again.', 'error');
    return;
  }

  const stageKey = resolveFieldKey('stage');
  const currentStage = String(record[stageKey] || '').trim();
  const proposedStage = String(elements.proposedStageSelect.value || '').trim();
  const note = String(elements.statusRequestNote.value || '').trim();

  if (!proposedStage) {
    showToast('Please choose a proposed status.', 'error');
    return;
  }

  if (proposedStage === currentStage) {
    showToast('Proposed status must be different from current status.', 'error');
    return;
  }

  const existingPending = state.auth.reviewRequests.find(
    (request) =>
      request.opportunityId === opportunityId && request.status === 'pending' && String(request.requestType || 'status') === 'status',
  );

  if (existingPending) {
    showToast('A pending request already exists for this opportunity.', 'error');
    return;
  }

  const request = {
    id: createId(),
    requestType: 'status',
    opportunityDraft: null,
    opportunityId,
    currentStage,
    proposedStage,
    note,
    status: 'pending',
    submittedByUserId: currentUser.id,
    submittedAt: new Date().toISOString(),
    reviewedByUserId: null,
    reviewedAt: null,
    reviewNote: '',
  };

  state.auth.reviewRequests.unshift(request);

  const requesterName = currentUser.name || currentUser.email;
  const managers = state.auth.users.filter((user) =>
    [ROLES.SUPER_ADMIN, ROLES.SPECIALIST_MANAGER].includes(normalizeRoleValue(user.role)),
  );

  managers.forEach((managerUser) => {
    createNotification({
      userId: managerUser.id,
      title: 'New Status Review Request',
      message: `${requesterName} submitted ${request.currentStage} → ${request.proposedStage} for review.`,
      type: 'review',
    });
  });

  saveStateToStorage();
  closeStatusRequestModal();
  renderAll();
  showToast('Status update submitted for manager review.', 'success');
}

function handleReviewDecision(requestId, decision) {
  if (guardPresentationLock('Review decisions')) {
    return;
  }

  if (!isManagerLevel()) {
    showToast('Only specialist/manager or super admin can review.', 'error');
    return;
  }

  const request = state.auth.reviewRequests.find(
    (item) => item.id === requestId && String(item.status || '') === 'pending',
  );

  if (!request) {
    showToast('Review request not found.', 'error');
    return;
  }

  const reviewer = getCurrentUser();
  if (!reviewer) {
    return;
  }

  let reviewNote = '';
  if (decision === 'rejected') {
    const note = prompt('Optional rejection note:', '');
    if (note === null) {
      return;
    }

    reviewNote = String(note || '').trim();
  }

  request.status = decision;
  request.reviewedByUserId = reviewer.id;
  request.reviewedAt = new Date().toISOString();
  request.reviewNote = reviewNote;
  const requestType = String(request.requestType || 'status');
  const isCreateRequest = requestType === 'create';

  if (decision === 'approved') {
    if (isCreateRequest) {
      const draft = request.opportunityDraft && typeof request.opportunityDraft === 'object'
        ? request.opportunityDraft
        : null;

      if (draft) {
        snapshotForUndo();

        const newRow = { _id: createId() };
        state.columns.forEach((column) => {
          newRow[column] = draft[column] ?? '';
        });

        Object.entries(draft).forEach(([column, value]) => {
          if (column === '_id') {
            return;
          }

          if (!state.columns.includes(column)) {
            state.columns.push(column);
          }

          newRow[column] = value;
        });

        const sourceSheetKey = 'Source Sheet';
        if (state.workbook.sheetNames.length && state.workbook.selectedSheet !== ALL_SHEETS_VALUE) {
          if (!state.columns.includes(sourceSheetKey)) {
            state.columns.push(sourceSheetKey);
          }
          newRow[sourceSheetKey] = state.workbook.selectedSheet;
        }

        state.opportunities.unshift(newRow);
        applyDefaultsToRows(state.opportunities);
        state.lastUpdated = new Date().toISOString();
        syncWorkbookWithCurrentRows();
      }
    } else {
      const record = state.opportunities.find((row) => row._id === request.opportunityId);
      if (record) {
        snapshotForUndo();
        const stageKey = resolveFieldKey('stage');
        record[stageKey] = request.proposedStage;
        state.lastUpdated = new Date().toISOString();
        syncWorkbookWithCurrentRows();
      }
    }
  }

  const reviewerName = reviewer.name || reviewer.email;
  const resultLabel = decision === 'approved' ? 'Approved' : 'Rejected';
  const createLabel = isCreateRequest
    ? String(request.opportunityDraft?.[resolveFieldKey('opportunity')] || request.opportunityDraft?.Opportunity || 'new opportunity').trim()
    : '';

  createNotification({
    userId: request.submittedByUserId,
    title: `${isCreateRequest ? 'Opportunity Request' : 'Status Request'} ${resultLabel}`,
    message:
      isCreateRequest
        ? decision === 'approved'
          ? `${reviewerName} approved your new opportunity request${createLabel ? ` for ${createLabel}` : ''}.`
          : `${reviewerName} rejected your new opportunity request${createLabel ? ` for ${createLabel}` : ''}.${
              reviewNote ? ` Note: ${reviewNote}` : ''
            }`
        : decision === 'approved'
          ? `${reviewerName} approved your request: ${request.currentStage} → ${request.proposedStage}.`
          : `${reviewerName} rejected your request: ${request.currentStage} → ${request.proposedStage}.${
              reviewNote ? ` Note: ${reviewNote}` : ''
            }`,
    type: decision,
  });

  saveStateToStorage();
  renderAll();
  showToast(`Request ${decision}.`, 'success');
}

function syncControlValues() {
  if (elements.themeSelect) {
    elements.themeSelect.value = sanitizeTheme(document.documentElement.getAttribute('data-theme'));
  }

  if (elements.currencySelect && elements.currencySelect.value !== state.currency) {
    elements.currencySelect.value = state.currency;
  }

  if (elements.sessionTimeoutSelect) {
    elements.sessionTimeoutSelect.value = String(getSessionTimeoutMinutes());
  }

  if (elements.forecastHorizonSelect) {
    elements.forecastHorizonSelect.value = String(state.forecast.horizonMonths);
  }

  if (elements.forecastScenarioSelect) {
    elements.forecastScenarioSelect.value = state.forecast.scenario || 'base';
  }

  if (elements.forecastBoostRange) {
    elements.forecastBoostRange.value = String(state.forecast.probabilityBoost);
  }

  if (elements.forecastBoostValue) {
    const boostLabel = `${state.forecast.probabilityBoost > 0 ? '+' : ''}${state.forecast.probabilityBoost}%`;
    elements.forecastBoostValue.textContent = boostLabel;
  }

  if (elements.importDataOnlyToggle) {
    elements.importDataOnlyToggle.checked = Boolean(state.ui.importDataOnly);
  }
}

function updateOnboardingVisibility() {
  elements.onboarding.style.display = state.opportunities.length ? 'none' : 'block';
}

function updateLastUpdatedLabel() {
  if (!state.lastUpdated) {
    elements.lastUpdatedLabel.textContent = 'No data loaded yet';
    return;
  }

  elements.lastUpdatedLabel.textContent = `Last updated: ${formatDateTime(state.lastUpdated)}`;
}

function populateFilterOptions() {
  const stageKey = resolveFieldKey('stage');
  const ownerKey = resolveFieldKey('owner');

  const stageValues = uniqueValues(state.opportunities.map((row) => row[stageKey]));
  const ownerValues = uniqueValues(state.opportunities.map((row) => row[ownerKey]));
  const priorityValues = [...PRIORITY_ORDER];

  state.filters.priority = normalizePriorityValue(state.filters.priority, { allowEmpty: true });

  updateSelectOptions(elements.stageFilter, stageValues, 'All stages', state.filters.stage);
  updateSelectOptions(elements.ownerFilter, ownerValues, 'All owners', state.filters.owner);
  updateSelectOptions(elements.priorityFilter, priorityValues, 'All priorities', state.filters.priority);
}

function updateSelectOptions(selectElement, values, placeholder, selectedValue) {
  const current = values.includes(selectedValue) ? selectedValue : '';

  selectElement.innerHTML = '';

  const defaultOption = document.createElement('option');
  defaultOption.value = '';
  defaultOption.textContent = placeholder;
  selectElement.appendChild(defaultOption);

  values.forEach((value) => {
    const option = document.createElement('option');
    option.value = value;
    option.textContent = value;
    if (value === current) {
      option.selected = true;
    }

    selectElement.appendChild(option);
  });

  if (!current) {
    selectElement.value = '';
  }
}

function uniqueValues(values) {
  return [...new Set(values.map((value) => String(value || '').trim()).filter(Boolean))].sort((a, b) =>
    a.localeCompare(b),
  );
}

function getFilteredRows() {
  const searchTerm = state.filters.search.trim().toLowerCase();
  const stageKey = resolveFieldKey('stage');
  const ownerKey = resolveFieldKey('owner');
  const priorityKey = resolveFieldKey('priority');

  const filtered = state.opportunities.filter((row) => {
    if (state.filters.stage) {
      const stageValue = String(row[stageKey] || '').trim();
      if (stageValue !== state.filters.stage) {
        return false;
      }
    }

    if (state.filters.owner) {
      const ownerValue = String(row[ownerKey] || '').trim();
      if (ownerValue !== state.filters.owner) {
        return false;
      }
    }

    if (state.filters.priority) {
      const priorityValue = String(row[priorityKey] || '').trim();
      if (priorityValue !== state.filters.priority) {
        return false;
      }
    }

    if (searchTerm) {
      const searchableText = state.columns
        .map((column) => String(row[column] ?? ''))
        .join(' ')
        .toLowerCase();

      if (!searchableText.includes(searchTerm)) {
        return false;
      }
    }

    return true;
  });

  if (!state.sort.key) {
    return filtered;
  }

  return filtered.sort((a, b) => compareValues(a[state.sort.key], b[state.sort.key], state.sort.dir));
}

function compareValues(a, b, direction) {
  const dir = direction === 'desc' ? -1 : 1;

  const numberA = parseNumber(a);
  const numberB = parseNumber(b);

  const isNumberA = Number.isFinite(numberA);
  const isNumberB = Number.isFinite(numberB);

  if (isNumberA && isNumberB) {
    return (numberA - numberB) * dir;
  }

  return String(a ?? '').localeCompare(String(b ?? ''), undefined, { numeric: true, sensitivity: 'base' }) * dir;
}

function updateKpis(rows) {
  const totalOpps = rows.length;

  const totalValue = rows.reduce((sum, row) => sum + getOpportunityValue(row), 0);
  const weightedValue = rows.reduce((sum, row) => sum + getOpportunityValue(row) * (getOpportunityProbability(row) / 100), 0);

  const avgProbability =
    rows.length > 0
      ? rows.reduce((sum, row) => sum + getOpportunityProbability(row), 0) / rows.length
      : 0;

  const stageKey = resolveFieldKey('stage');
  let wonCount = 0;
  let lostCount = 0;

  rows.forEach((row) => {
    const stage = String(row[stageKey] || '').toLowerCase();
    if (stage.includes('won')) {
      wonCount += 1;
    }

    if (stage.includes('lost')) {
      lostCount += 1;
    }
  });

  const winRate = wonCount + lostCount > 0 ? (wonCount / (wonCount + lostCount)) * 100 : 0;

  const closeDateKey = resolveFieldKey('closeDate');
  const now = new Date();
  const in30 = new Date();
  in30.setDate(in30.getDate() + 30);

  const closingSoon = rows.filter((row) => {
    const date = parseDate(row[closeDateKey]);
    if (!date) {
      return false;
    }

    return date >= now && date <= in30;
  }).length;

  elements.kpiTotalOpps.textContent = formatInteger(totalOpps);
  elements.kpiPipelineValue.textContent = formatCurrency(totalValue);
  elements.kpiWeightedValue.textContent = formatCurrency(weightedValue);
  elements.kpiAvgProbability.textContent = `${avgProbability.toFixed(1)}%`;
  elements.kpiWinRate.textContent = `${winRate.toFixed(1)}%`;
  elements.kpiClosingSoon.textContent = formatInteger(closingSoon);
}

function detectForecastScenario(horizonMonths, probabilityBoost) {
  const match = Object.entries(FORECAST_PRESETS).find(([, preset]) => {
    return preset.horizonMonths === horizonMonths && preset.probabilityBoost === probabilityBoost;
  });

  return match ? match[0] : 'custom';
}

function applyForecastScenario(scenarioKey, options = {}) {
  const { showToastMessage = false } = options;

  if (scenarioKey === 'custom') {
    state.forecast.scenario = 'custom';
    if (showToastMessage) {
      showToast('Custom scenario enabled.', 'success');
    }
    return;
  }

  const preset = FORECAST_PRESETS[scenarioKey] || FORECAST_PRESETS.base;
  state.forecast.scenario = scenarioKey in FORECAST_PRESETS ? scenarioKey : 'base';
  state.forecast.horizonMonths = preset.horizonMonths;
  state.forecast.probabilityBoost = preset.probabilityBoost;

  if (showToastMessage) {
    showToast(`Scenario set to ${state.forecast.scenario}.`, 'success');
  }
}

function normalizeForecastState(rawForecast) {
  const horizonMonths = Number(rawForecast?.horizonMonths);
  const probabilityBoost = Number(rawForecast?.probabilityBoost);

  const normalized = {
    scenario: String(rawForecast?.scenario || '').trim() || 'base',
    horizonMonths: Number.isFinite(horizonMonths) ? Math.max(1, horizonMonths) : FORECAST_PRESETS.base.horizonMonths,
    probabilityBoost: Number.isFinite(probabilityBoost)
      ? Math.max(-30, Math.min(30, probabilityBoost))
      : FORECAST_PRESETS.base.probabilityBoost,
  };

  normalized.scenario =
    normalized.scenario === 'custom'
      ? 'custom'
      : detectForecastScenario(normalized.horizonMonths, normalized.probabilityBoost);

  return normalized;
}

function normalizeCompareState(rawCompare) {
  return {
    leftSheet: String(rawCompare?.leftSheet || '').trim(),
    rightSheet: String(rawCompare?.rightSheet || '').trim(),
  };
}

function buildForecastSummary(rows) {
  const horizonMonths = Math.max(1, Number(state.forecast.horizonMonths) || 6);
  const probabilityBoost = Number(state.forecast.probabilityBoost) || 0;

  const monthLabels = buildForecastMonthLabels(horizonMonths);
  const baseMonthlyMap = new Map(monthLabels.map((label) => [label, 0]));
  const adjustedMonthlyMap = new Map(monthLabels.map((label) => [label, 0]));

  const closeDateKey = resolveFieldKey('closeDate');
  const now = new Date();
  now.setHours(0, 0, 0, 0);

  const horizonEnd = new Date(now);
  horizonEnd.setMonth(horizonEnd.getMonth() + horizonMonths);

  let weightedAdjustedValue = 0;
  let bestCaseValue = 0;
  let likelyClosures = 0;
  let consideredDeals = 0;

  rows.forEach((row) => {
    const closeDate = parseDate(row[closeDateKey]);
    if (!closeDate) {
      return;
    }

    const normalizedCloseDate = new Date(closeDate);
    normalizedCloseDate.setHours(0, 0, 0, 0);

    if (normalizedCloseDate < now || normalizedCloseDate > horizonEnd) {
      return;
    }

    const value = getOpportunityValue(row);
    if (value <= 0) {
      return;
    }

    consideredDeals += 1;

    const baseProbability = getOpportunityProbability(row);
    const adjustedProbability = Math.max(0, Math.min(100, baseProbability + probabilityBoost));

    const baseWeighted = value * (baseProbability / 100);
    const adjustedWeighted = value * (adjustedProbability / 100);

    const bucket = `${normalizedCloseDate.getFullYear()}-${String(normalizedCloseDate.getMonth() + 1).padStart(2, '0')}`;

    if (baseMonthlyMap.has(bucket)) {
      baseMonthlyMap.set(bucket, baseMonthlyMap.get(bucket) + baseWeighted);
      adjustedMonthlyMap.set(bucket, adjustedMonthlyMap.get(bucket) + adjustedWeighted);
    }

    weightedAdjustedValue += adjustedWeighted;
    bestCaseValue += value;

    if (adjustedProbability >= 60) {
      likelyClosures += 1;
    }
  });

  return {
    labels: monthLabels,
    baseSeries: monthLabels.map((label) => baseMonthlyMap.get(label) || 0),
    adjustedSeries: monthLabels.map((label) => adjustedMonthlyMap.get(label) || 0),
    weightedAdjustedValue,
    bestCaseValue,
    likelyClosures,
    consideredDeals,
  };
}

function buildForecastMonthLabels(horizonMonths) {
  const labels = [];
  const start = new Date();
  start.setDate(1);
  start.setHours(0, 0, 0, 0);

  for (let i = 0; i < horizonMonths; i += 1) {
    const cursor = new Date(start);
    cursor.setMonth(start.getMonth() + i);
    labels.push(`${cursor.getFullYear()}-${String(cursor.getMonth() + 1).padStart(2, '0')}`);
  }

  return labels;
}

function updateForecastWidgets(summary) {
  elements.forecastWeightedValue.textContent = formatCurrency(summary.weightedAdjustedValue);
  elements.forecastBestCaseValue.textContent = formatCurrency(summary.bestCaseValue);

  if (!summary.consideredDeals) {
    elements.forecastLikelyDeals.textContent = '0';
    return;
  }

  elements.forecastLikelyDeals.textContent = `${formatInteger(summary.likelyClosures)} / ${formatInteger(summary.consideredDeals)}`;
}

function renderSheetComparison() {
  const report = buildCurrentCompareReport();

  if (!report) {
    elements.compareHelperText.textContent = 'Import a workbook with at least two sheets to compare side-by-side.';
    resetSheetCompareKpis();
    renderEmptySheetCompareChart();
    return;
  }

  updateSheetCompareKpis({
    leftSheet: report.leftSheet,
    rightSheet: report.rightSheet,
    leftMetrics: report.leftMetrics,
    rightMetrics: report.rightMetrics,
  });

  elements.compareHelperText.textContent = `Comparing ${report.leftSheet} (A) vs ${report.rightSheet} (B)`;

  renderSheetCompareChart(report.stageComparison);
}

function buildCurrentCompareReport() {
  const sheetNames = state.workbook.sheetNames;

  if (sheetNames.length < 2) {
    return null;
  }

  ensureCompareSheetSelection();

  const leftSheet = state.compare.leftSheet;
  const rightSheet = state.compare.rightSheet;
  const leftRows = getRowsForSheetComparison(leftSheet);
  const rightRows = getRowsForSheetComparison(rightSheet);

  const leftMetrics = computeMetricsForRows(leftRows);
  const rightMetrics = computeMetricsForRows(rightRows);

  const stageComparison = buildStageComparisonSummary({
    leftLabel: leftSheet,
    rightLabel: rightSheet,
    leftRows,
    rightRows,
  });

  return {
    generatedAt: new Date().toISOString(),
    leftSheet,
    rightSheet,
    leftMetrics,
    rightMetrics,
    stageComparison,
  };
}

function buildCurrentColumnAnalyticsReport() {
  const rows = getFilteredRows();
  const availableColumns = state.columns.filter((column) => column !== '_id');
  const selectedColumn = sanitizeAnalyticsColumnSelection(state.ui.analyticsColumn, availableColumns);
  const analyticsReport = buildColumnAnalyticsReport(rows, availableColumns, selectedColumn);

  return {
    generatedAt: new Date().toISOString(),
    selectedColumn,
    selectedLabel: getAnalyticsViewLabel(selectedColumn),
    totalRows: analyticsReport.totalRows,
    filledValueCount: analyticsReport.filledValueCount,
    fillRate: analyticsReport.fillRate,
    uniqueValueCount: analyticsReport.uniqueValueCount,
    detectedType: analyticsReport.detectedType,
    helperText: analyticsReport.helperText,
    breakdownLabel: analyticsReport.breakdownLabel,
    breakdownRows: analyticsReport.breakdownRows,
  };
}

function getAnalyticsViewLabel(selection) {
  if (selection === ALL_ANALYTICS_COLUMNS_VALUE) {
    return 'All Columns Overview';
  }

  return String(selection || 'Unknown Column').trim() || 'Unknown Column';
}

function exportColumnAnalyticsCsv() {
  const report = buildCurrentColumnAnalyticsReport();
  if (!report.totalRows && !report.breakdownRows.length) {
    showToast('No analytics data available to export.', 'error');
    return;
  }

  const rows = buildColumnAnalyticsReportRows(report);
  const csv = convertRowsToCsv(rows);

  const selectedSafe = sanitizeFilenamePart(report.selectedLabel);
  const datePart = new Date().toISOString().slice(0, 10);

  downloadFile(
    `Column-Analytics-Report-${selectedSafe}-${datePart}.csv`,
    csv,
    'text/csv;charset=utf-8;',
  );

  showToast('Column analytics CSV exported.', 'success');
}

function buildColumnAnalyticsReportRows(report) {
  const rows = [
    {
      Section: 'Meta',
      Metric: 'Generated At',
      Count: formatDateTime(report.generatedAt),
      SharePct: '',
      Details: '',
    },
    {
      Section: 'Meta',
      Metric: 'Analytics View',
      Count: report.selectedLabel,
      SharePct: '',
      Details: '',
    },
    {
      Section: 'Meta',
      Metric: 'Currency',
      Count: state.currency,
      SharePct: '',
      Details: '',
    },
    {
      Section: 'Summary',
      Metric: 'Rows Scanned',
      Count: report.totalRows,
      SharePct: '',
      Details: '',
    },
    {
      Section: 'Summary',
      Metric: 'Filled Values',
      Count: report.filledValueCount,
      SharePct: Number(report.fillRate.toFixed(2)),
      Details: '',
    },
    {
      Section: 'Summary',
      Metric: 'Unique Values',
      Count: report.uniqueValueCount,
      SharePct: '',
      Details: report.detectedType,
    },
    {
      Section: 'Summary',
      Metric: 'Notes',
      Count: '',
      SharePct: '',
      Details: report.helperText,
    },
  ];

  report.breakdownRows.forEach((row) => {
    rows.push({
      Section: 'Breakdown',
      Metric: row.label,
      Count: row.count,
      SharePct: Number(row.share.toFixed(2)),
      Details: row.details || '',
    });
  });

  return rows;
}

function openColumnAnalyticsPrintView() {
  const report = buildCurrentColumnAnalyticsReport();
  if (!report.totalRows && !report.breakdownRows.length) {
    showToast('No analytics data available to print.', 'error');
    return;
  }

  const printWindow = window.open('', '_blank', 'noopener,noreferrer');
  if (!printWindow) {
    showToast('Popup blocked. Please allow popups for print/PDF.', 'error');
    return;
  }

  const generatedAt = formatDateTime(report.generatedAt);
  const maxPrintableRows = 250;
  const printableRows = report.breakdownRows.slice(0, maxPrintableRows);
  const omittedRows = Math.max(0, report.breakdownRows.length - printableRows.length);

  const breakdownMarkup = printableRows.length
    ? printableRows
        .map(
          (row) => `<tr>
            <td>${escapeHtml(row.label)}</td>
            <td>${formatInteger(row.count)}</td>
            <td>${formatPercent(row.share)}</td>
            <td>${escapeHtml(row.details || '—')}</td>
          </tr>`,
        )
        .join('')
    : '<tr><td colspan="4">No breakdown data available.</td></tr>';

  const omittedText = omittedRows
    ? `<p class="meta">Showing first ${formatInteger(maxPrintableRows)} breakdown rows (${formatInteger(
        omittedRows,
      )} additional rows omitted).</p>`
    : '';

  const html = `<!doctype html>
<html>
  <head>
    <meta charset="utf-8" />
    <title>Column Analytics Report</title>
    <style>
      body { font-family: Arial, Helvetica, sans-serif; padding: 24px; color: #111827; }
      h1 { margin: 0 0 6px; font-size: 22px; }
      p { margin: 0 0 12px; color: #4b5563; }
      .meta { margin-bottom: 16px; }
      table { width: 100%; border-collapse: collapse; margin: 14px 0 18px; }
      th, td { border: 1px solid #d1d5db; padding: 8px; text-align: left; font-size: 13px; vertical-align: top; }
      th { background: #f3f4f6; }
      .section-title { margin-top: 18px; font-size: 15px; }
    </style>
  </head>
  <body>
    <h1>Column Analytics Report</h1>
    <p class="meta">Generated: ${escapeHtml(generatedAt)} · Currency: ${escapeHtml(state.currency)} · View: ${escapeHtml(
      report.selectedLabel,
    )}</p>

    <h2 class="section-title">Summary</h2>
    <table>
      <thead>
        <tr>
          <th>Metric</th>
          <th>Value</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td>Rows Scanned</td>
          <td>${formatInteger(report.totalRows)}</td>
        </tr>
        <tr>
          <td>Filled Values</td>
          <td>${formatInteger(report.filledValueCount)} (${formatPercent(report.fillRate)})</td>
        </tr>
        <tr>
          <td>Unique Values</td>
          <td>${formatInteger(report.uniqueValueCount)}</td>
        </tr>
        <tr>
          <td>Detected Type</td>
          <td>${escapeHtml(report.detectedType)}</td>
        </tr>
        <tr>
          <td>Notes</td>
          <td>${escapeHtml(report.helperText)}</td>
        </tr>
      </tbody>
    </table>

    <h2 class="section-title">Breakdown (${escapeHtml(report.breakdownLabel)})</h2>
    ${omittedText}
    <table>
      <thead>
        <tr>
          <th>${escapeHtml(report.breakdownLabel)}</th>
          <th>Count</th>
          <th>Share</th>
          <th>Details</th>
        </tr>
      </thead>
      <tbody>
        ${breakdownMarkup}
      </tbody>
    </table>
  </body>
</html>`;

  printWindow.document.open();
  printWindow.document.write(html);
  printWindow.document.close();
  printWindow.focus();
  setTimeout(() => {
    printWindow.print();
  }, 250);

  showToast('Analytics print view opened. Save as PDF from the print dialog.', 'success');
}

function exportCompareReportCsv() {
  const report = buildCurrentCompareReport();
  if (!report) {
    showToast('Need at least two workbook sheets to export comparison report.', 'error');
    return;
  }

  const rows = buildCompareReportRows(report);
  const csv = convertRowsToCsv(rows);

  const leftSafe = sanitizeFilenamePart(report.leftSheet);
  const rightSafe = sanitizeFilenamePart(report.rightSheet);
  const datePart = new Date().toISOString().slice(0, 10);

  downloadFile(
    `Sheet-Compare-Report-${leftSafe}-vs-${rightSafe}-${datePart}.csv`,
    csv,
    'text/csv;charset=utf-8;',
  );

  showToast('Sheet comparison CSV exported.', 'success');
}

function openCompareReportPrintView() {
  const report = buildCurrentCompareReport();
  if (!report) {
    showToast('Need at least two workbook sheets to open print report.', 'error');
    return;
  }

  const printWindow = window.open('', '_blank', 'noopener,noreferrer');
  if (!printWindow) {
    showToast('Popup blocked. Please allow popups for print/PDF.', 'error');
    return;
  }

  const generatedAt = formatDateTime(report.generatedAt);
  const oppDelta = report.leftMetrics.totalOpps - report.rightMetrics.totalOpps;
  const valueDelta = report.leftMetrics.totalValue - report.rightMetrics.totalValue;
  const weightedDelta = report.leftMetrics.weightedValue - report.rightMetrics.weightedValue;
  const probDelta = report.leftMetrics.avgProbability - report.rightMetrics.avgProbability;

  const stageRows = report.stageComparison.labels
    .map((label, index) => {
      const left = report.stageComparison.leftData[index] || 0;
      const right = report.stageComparison.rightData[index] || 0;
      const delta = left - right;

      return `<tr>
        <td>${escapeHtml(label)}</td>
        <td>${formatInteger(left)}</td>
        <td>${formatInteger(right)}</td>
        <td>${formatSignedInteger(delta)}</td>
      </tr>`;
    })
    .join('');

  const html = `<!doctype html>
<html>
  <head>
    <meta charset="utf-8" />
    <title>Sheet Compare Report</title>
    <style>
      body { font-family: Arial, Helvetica, sans-serif; padding: 24px; color: #111827; }
      h1 { margin: 0 0 6px; font-size: 22px; }
      p { margin: 0 0 12px; color: #4b5563; }
      .meta { margin-bottom: 16px; }
      table { width: 100%; border-collapse: collapse; margin: 14px 0 18px; }
      th, td { border: 1px solid #d1d5db; padding: 8px; text-align: left; font-size: 13px; }
      th { background: #f3f4f6; }
      .section-title { margin-top: 18px; font-size: 15px; }
    </style>
  </head>
  <body>
    <h1>Sheet Compare Report</h1>
    <p class="meta">Generated: ${escapeHtml(generatedAt)} · Currency: ${escapeHtml(state.currency)}</p>

    <h2 class="section-title">Summary</h2>
    <table>
      <thead>
        <tr>
          <th>Metric</th>
          <th>${escapeHtml(report.leftSheet)} (A)</th>
          <th>${escapeHtml(report.rightSheet)} (B)</th>
          <th>Delta (A − B)</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td>Opportunities</td>
          <td>${formatInteger(report.leftMetrics.totalOpps)}</td>
          <td>${formatInteger(report.rightMetrics.totalOpps)}</td>
          <td>${formatSignedInteger(oppDelta)}</td>
        </tr>
        <tr>
          <td>Total Pipeline Value</td>
          <td>${escapeHtml(formatCurrency(report.leftMetrics.totalValue))}</td>
          <td>${escapeHtml(formatCurrency(report.rightMetrics.totalValue))}</td>
          <td>${escapeHtml(formatSignedCurrency(valueDelta))}</td>
        </tr>
        <tr>
          <td>Weighted Pipeline Value</td>
          <td>${escapeHtml(formatCurrency(report.leftMetrics.weightedValue))}</td>
          <td>${escapeHtml(formatCurrency(report.rightMetrics.weightedValue))}</td>
          <td>${escapeHtml(formatSignedCurrency(weightedDelta))}</td>
        </tr>
        <tr>
          <td>Average Probability</td>
          <td>${report.leftMetrics.avgProbability.toFixed(1)}%</td>
          <td>${report.rightMetrics.avgProbability.toFixed(1)}%</td>
          <td>${formatSignedPercent(probDelta)}</td>
        </tr>
      </tbody>
    </table>

    <h2 class="section-title">Stage Comparison</h2>
    <table>
      <thead>
        <tr>
          <th>Stage</th>
          <th>${escapeHtml(report.leftSheet)} (A)</th>
          <th>${escapeHtml(report.rightSheet)} (B)</th>
          <th>Delta (A − B)</th>
        </tr>
      </thead>
      <tbody>
        ${stageRows}
      </tbody>
    </table>
  </body>
</html>`;

  printWindow.document.open();
  printWindow.document.write(html);
  printWindow.document.close();
  printWindow.focus();
  setTimeout(() => {
    printWindow.print();
  }, 250);

  showToast('Print view opened. Save as PDF from the print dialog.', 'success');
}

function buildCompareReportRows(report) {
  const oppDelta = report.leftMetrics.totalOpps - report.rightMetrics.totalOpps;
  const valueDelta = report.leftMetrics.totalValue - report.rightMetrics.totalValue;
  const weightedDelta = report.leftMetrics.weightedValue - report.rightMetrics.weightedValue;
  const probDelta = report.leftMetrics.avgProbability - report.rightMetrics.avgProbability;

  const rows = [
    {
      Section: 'Meta',
      Metric: 'Generated At',
      SheetA: report.leftSheet,
      SheetB: report.rightSheet,
      Delta: formatDateTime(report.generatedAt),
    },
    {
      Section: 'Meta',
      Metric: 'Currency',
      SheetA: state.currency,
      SheetB: state.currency,
      Delta: state.currency,
    },
    {
      Section: 'Summary',
      Metric: 'Opportunities',
      SheetA: report.leftMetrics.totalOpps,
      SheetB: report.rightMetrics.totalOpps,
      Delta: oppDelta,
    },
    {
      Section: 'Summary',
      Metric: 'Total Pipeline Value',
      SheetA: report.leftMetrics.totalValue,
      SheetB: report.rightMetrics.totalValue,
      Delta: valueDelta,
    },
    {
      Section: 'Summary',
      Metric: 'Weighted Pipeline Value',
      SheetA: report.leftMetrics.weightedValue,
      SheetB: report.rightMetrics.weightedValue,
      Delta: weightedDelta,
    },
    {
      Section: 'Summary',
      Metric: 'Average Probability (%)',
      SheetA: Number(report.leftMetrics.avgProbability.toFixed(2)),
      SheetB: Number(report.rightMetrics.avgProbability.toFixed(2)),
      Delta: Number(probDelta.toFixed(2)),
    },
  ];

  report.stageComparison.labels.forEach((label, index) => {
    const left = report.stageComparison.leftData[index] || 0;
    const right = report.stageComparison.rightData[index] || 0;

    rows.push({
      Section: 'Stage Breakdown',
      Metric: label,
      SheetA: left,
      SheetB: right,
      Delta: left - right,
    });
  });

  return rows;
}

function convertRowsToCsv(rows) {
  if (window.XLSX) {
    const worksheet = XLSX.utils.json_to_sheet(rows);
    return XLSX.utils.sheet_to_csv(worksheet);
  }

  const headers = Object.keys(rows[0] || {});
  const escape = (value) => {
    const text = String(value ?? '');
    if (text.includes('"') || text.includes(',') || text.includes('\n')) {
      return `"${text.replaceAll('"', '""')}"`;
    }

    return text;
  };

  const lines = [headers.join(',')];
  rows.forEach((row) => {
    lines.push(headers.map((header) => escape(row[header])).join(','));
  });

  return lines.join('\n');
}

function sanitizeFilenamePart(text) {
  return String(text || 'sheet')
    .trim()
    .replace(/[^a-zA-Z0-9-_]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 40) || 'sheet';
}

function getRowsForSheetComparison(sheetName) {
  if (!sheetName) {
    return [];
  }

  if (state.workbook.sheets[sheetName]) {
    return cloneRowsWithSheet(state.workbook.sheets[sheetName], sheetName);
  }

  return state.opportunities.filter((row) => String(row['Source Sheet'] || '').trim() === sheetName);
}

function computeMetricsForRows(rows) {
  const totalOpps = rows.length;
  const totalValue = rows.reduce((sum, row) => sum + getOpportunityValue(row), 0);
  const weightedValue = rows.reduce((sum, row) => sum + getOpportunityValue(row) * (getOpportunityProbability(row) / 100), 0);
  const avgProbability =
    rows.length > 0
      ? rows.reduce((sum, row) => sum + getOpportunityProbability(row), 0) / rows.length
      : 0;

  return {
    totalOpps,
    totalValue,
    weightedValue,
    avgProbability,
  };
}

function updateSheetCompareKpis({ leftSheet, rightSheet, leftMetrics, rightMetrics }) {
  const oppDelta = leftMetrics.totalOpps - rightMetrics.totalOpps;
  const pipelineDelta = leftMetrics.totalValue - rightMetrics.totalValue;
  const weightedDelta = leftMetrics.weightedValue - rightMetrics.weightedValue;
  const probabilityDelta = leftMetrics.avgProbability - rightMetrics.avgProbability;

  elements.compareKpiOppsDelta.textContent = formatSignedInteger(oppDelta);
  elements.compareKpiOppsValues.textContent = `${leftSheet}: ${formatInteger(leftMetrics.totalOpps)} · ${rightSheet}: ${formatInteger(
    rightMetrics.totalOpps,
  )}`;

  elements.compareKpiPipelineDelta.textContent = formatSignedCurrency(pipelineDelta);
  elements.compareKpiPipelineValues.textContent = `${leftSheet}: ${formatCurrency(
    leftMetrics.totalValue,
  )} · ${rightSheet}: ${formatCurrency(rightMetrics.totalValue)}`;

  elements.compareKpiWeightedDelta.textContent = formatSignedCurrency(weightedDelta);
  elements.compareKpiWeightedValues.textContent = `${leftSheet}: ${formatCurrency(
    leftMetrics.weightedValue,
  )} · ${rightSheet}: ${formatCurrency(rightMetrics.weightedValue)}`;

  elements.compareKpiProbabilityDelta.textContent = formatSignedPercent(probabilityDelta);
  elements.compareKpiProbabilityValues.textContent = `${leftSheet}: ${leftMetrics.avgProbability.toFixed(1)}% · ${
    rightSheet
  }: ${rightMetrics.avgProbability.toFixed(1)}%`;
}

function resetSheetCompareKpis() {
  elements.compareKpiOppsDelta.textContent = '0';
  elements.compareKpiOppsValues.textContent = 'A: 0 · B: 0';
  elements.compareKpiPipelineDelta.textContent = formatCurrency(0);
  elements.compareKpiPipelineValues.textContent = `A: ${formatCurrency(0)} · B: ${formatCurrency(0)}`;
  elements.compareKpiWeightedDelta.textContent = formatCurrency(0);
  elements.compareKpiWeightedValues.textContent = `A: ${formatCurrency(0)} · B: ${formatCurrency(0)}`;
  elements.compareKpiProbabilityDelta.textContent = '0.0%';
  elements.compareKpiProbabilityValues.textContent = 'A: 0.0% · B: 0.0%';
}

function buildStageComparisonSummary({ leftLabel, rightLabel, leftRows, rightRows }) {
  const stageKey = resolveFieldKey('stage');

  const leftMap = new Map();
  const rightMap = new Map();

  leftRows.forEach((row) => {
    const stage = String(row[stageKey] || 'Unknown').trim() || 'Unknown';
    leftMap.set(stage, (leftMap.get(stage) || 0) + 1);
  });

  rightRows.forEach((row) => {
    const stage = String(row[stageKey] || 'Unknown').trim() || 'Unknown';
    rightMap.set(stage, (rightMap.get(stage) || 0) + 1);
  });

  const labels = uniqueValues([...leftMap.keys(), ...rightMap.keys()]);

  if (!labels.length) {
    return {
      labels: ['No Data'],
      leftLabel,
      rightLabel,
      leftData: [0],
      rightData: [0],
    };
  }

  return {
    labels,
    leftLabel,
    rightLabel,
    leftData: labels.map((label) => leftMap.get(label) || 0),
    rightData: labels.map((label) => rightMap.get(label) || 0),
  };
}

function renderSheetCompareChart(summary) {
  if (!window.Chart || !elements.sheetCompareChart) {
    return;
  }

  const textColor = getCssVar('--text');
  const borderColor = getCssVar('--border');

  state.charts.compare = new Chart(elements.sheetCompareChart, {
    type: 'bar',
    data: {
      labels: summary.labels,
      datasets: [
        {
          label: summary.leftLabel,
          data: summary.leftData,
          backgroundColor: 'rgba(36,89,255,0.45)',
          borderColor: '#2459ff',
          borderWidth: 1,
        },
        {
          label: summary.rightLabel,
          data: summary.rightData,
          backgroundColor: 'rgba(20,184,166,0.45)',
          borderColor: '#14b8a6',
          borderWidth: 1,
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          labels: {
            color: textColor,
          },
        },
      },
      scales: {
        x: {
          ticks: {
            color: textColor,
          },
          grid: {
            color: borderColor,
          },
        },
        y: {
          ticks: {
            color: textColor,
            precision: 0,
          },
          grid: {
            color: borderColor,
          },
        },
      },
    },
  });
}

function renderEmptySheetCompareChart() {
  renderSheetCompareChart({
    labels: ['No Data'],
    leftLabel: 'Sheet A',
    rightLabel: 'Sheet B',
    leftData: [0],
    rightData: [0],
  });
}

function renderTable(rows) {
  const headerRow = document.createElement('tr');
  const showActionsColumn = !isFocusModeEnabled();
  const canInlineEdit = canDirectManageOpportunities() && !isFocusModeEnabled();
  const priorityKey = resolveFieldKey('priority');

  state.columns.forEach((column) => {
    const headerCell = document.createElement('th');
    headerCell.dataset.column = column;
    headerCell.textContent = column;
    headerCell.title = canInlineEdit ? `${column} (double-click to rename)` : column;

    if (state.sort.key === column) {
      headerCell.classList.add(state.sort.dir === 'asc' ? 'sort-asc' : 'sort-desc');
    }

    headerRow.appendChild(headerCell);
  });

  if (showActionsColumn) {
    const actionHeader = document.createElement('th');
    actionHeader.textContent = 'Actions';
    headerRow.appendChild(actionHeader);
  }

  elements.tableHead.innerHTML = '';
  elements.tableHead.appendChild(headerRow);

  elements.tableBody.innerHTML = '';

  if (!rows.length) {
    const emptyRow = document.createElement('tr');
    const emptyCell = document.createElement('td');
    emptyCell.colSpan = state.columns.length + (showActionsColumn ? 1 : 0);
    emptyCell.className = 'empty-state';
    emptyCell.textContent = 'No records match your current filters.';
    emptyRow.appendChild(emptyCell);
    elements.tableBody.appendChild(emptyRow);

    elements.tableCountLabel.textContent = `Showing 0 of ${state.opportunities.length} records`;
    return;
  }

  rows.forEach((row) => {
    const tr = document.createElement('tr');

    state.columns.forEach((column) => {
      const td = document.createElement('td');
      const rawValue = row[column];
      const tooltipText = String(rawValue ?? '').trim();
      if (tooltipText) {
        td.title = tooltipText;
      }

      if (canInlineEdit) {
        if (column === priorityKey) {
          td.innerHTML = buildInlinePrioritySelectMarkup({
            rowId: row._id,
            column,
            selectedValue: row[column],
          });
        } else {
          const inlineValue = formatValueForInlineEditor(row[column], column);
          td.innerHTML = `<div class="cell-editor" contenteditable="true" spellcheck="false" data-row-id="${escapeAttribute(
            row._id,
          )}" data-column="${escapeAttribute(column)}">${escapeHtml(inlineValue)}</div>`;
        }
      } else {
        td.innerHTML = formatCellValue(row, column);
      }

      tr.appendChild(td);
    });

    if (!showActionsColumn) {
      elements.tableBody.appendChild(tr);
      return;
    }

    const actionButtons = [];
    if (canDirectManageOpportunities()) {
      actionButtons.push(
        `<button class="btn btn-danger" data-action="delete" data-id="${escapeAttribute(
          row._id,
        )}" type="button">Delete</button>`,
      );
    }

    if (canSubmitStatusRequest()) {
      actionButtons.push(
        `<button class="btn btn-ghost" data-action="request-status" data-id="${escapeAttribute(
          row._id,
        )}" type="button">Submit Status</button>`,
      );
    }

    const actionCell = document.createElement('td');
    actionCell.innerHTML = actionButtons.length
      ? `<div class="table-action-btns">${actionButtons.join('')}</div>`
      : '<span class="muted">Read Only</span>';

    tr.appendChild(actionCell);
    elements.tableBody.appendChild(tr);
  });

  elements.tableCountLabel.textContent = `Showing ${rows.length} of ${state.opportunities.length} records`;
}

function formatCellValue(row, column) {
  const value = row[column];
  const priorityKey = resolveFieldKey('priority');
  const valueKey = resolveFieldKey('value');
  const probabilityKey = resolveFieldKey('probability');

  if (column === priorityKey) {
    const raw = String(value || '').trim();
    if (!raw) {
      return '<span class="muted">—</span>';
    }

    const cssClass = raw.toLowerCase();
    return `<span class="badge ${escapeAttribute(cssClass)}">${escapeHtml(raw)}</span>`;
  }

  if (column === valueKey) {
    const amount = parseNumber(value);
    if (!Number.isFinite(amount) || String(value || '').trim() === '') {
      return '<span class="muted">—</span>';
    }

    return escapeHtml(formatCurrency(amount));
  }

  if (column === probabilityKey) {
    const probability = getOpportunityProbability(row);
    if (!Number.isFinite(probability)) {
      return '<span class="muted">—</span>';
    }

    return escapeHtml(`${probability.toFixed(1)}%`);
  }

  if (column.toLowerCase().includes('date')) {
    const date = parseDate(value);
    if (!date) {
      return '<span class="muted">—</span>';
    }

    return escapeHtml(formatDate(date));
  }

  const text = String(value ?? '').trim();
  return text ? escapeHtml(text) : '<span class="muted">—</span>';
}

function handleTableClick(event) {
  const headerCell = event.target.closest('th[data-column]');
  if (headerCell) {
    if (event.detail > 1) {
      return;
    }

    toggleSort(headerCell.dataset.column);
    renderAll();
    return;
  }

  const actionButton = event.target.closest('button[data-action]');
  if (!actionButton) {
    return;
  }

  const action = actionButton.dataset.action;
  const recordId = actionButton.dataset.id;

  if (action === 'edit') {
    openRecordModal(recordId);
  }

  if (action === 'delete') {
    deleteRecord(recordId);
  }

  if (action === 'request-status') {
    openStatusRequestModal(recordId);
  }
}

function sanitizeColumnName(value) {
  const sanitized = String(value || '')
    .replace(/\s+/g, ' ')
    .trim();

  if (!sanitized) {
    return '';
  }

  return sanitized.slice(0, 100);
}

function promptAddColumn() {
  if (guardPresentationLock('Add column')) {
    return;
  }

  if (!canDirectManageOpportunities()) {
    showToast('Only super admin and specialist/manager can add columns.', 'error');
    return;
  }

  if (isFocusModeEnabled()) {
    showToast('Disable Focus mode to modify table structure.', 'error');
    return;
  }

  const input = prompt('Enter the new column name:', '');
  if (input === null) {
    return;
  }

  const columnName = sanitizeColumnName(input);
  if (!columnName) {
    showToast('Column name cannot be empty.', 'error');
    return;
  }

  if (PLACEHOLDER_COLUMN_PATTERNS.some((pattern) => pattern.test(columnName))) {
    showToast('Please enter a meaningful column name.', 'error');
    return;
  }

  const normalizedNew = normalizeToken(columnName);
  const existing = state.columns.find((column) => normalizeToken(column) === normalizedNew);
  if (existing) {
    showToast(`Column "${existing}" already exists.`, 'error');
    return;
  }

  snapshotForUndo();

  state.columns.push(columnName);
  state.opportunities.forEach((row) => {
    if (!(columnName in row)) {
      row[columnName] = '';
    }
  });

  state.auth.reviewRequests.forEach((request) => {
    if (!request.opportunityDraft || typeof request.opportunityDraft !== 'object') {
      return;
    }

    if (!(columnName in request.opportunityDraft)) {
      request.opportunityDraft[columnName] = '';
    }
  });

  state.mappings = detectMappings(state.columns);
  state.lastUpdated = new Date().toISOString();
  syncWorkbookWithCurrentRows();
  saveStateToStorage();
  renderAll();
  showToast(`Added column "${columnName}".`, 'success');
}

function handleTableHeaderDoubleClick(event) {
  const headerCell = event.target.closest('th[data-column]');
  if (!headerCell) {
    return;
  }

  if (guardPresentationLock('Rename column')) {
    return;
  }

  if (!canDirectManageOpportunities()) {
    return;
  }

  if (isFocusModeEnabled()) {
    showToast('Disable Focus mode to rename columns.', 'error');
    return;
  }

  const currentColumn = String(headerCell.dataset.column || '').trim();
  if (!currentColumn) {
    return;
  }

  const input = prompt('Rename column:', currentColumn);
  if (input === null) {
    return;
  }

  const nextColumn = sanitizeColumnName(input);
  if (!nextColumn) {
    showToast('Column name cannot be empty.', 'error');
    return;
  }

  if (PLACEHOLDER_COLUMN_PATTERNS.some((pattern) => pattern.test(nextColumn))) {
    showToast('Please enter a meaningful column name.', 'error');
    return;
  }

  if (nextColumn === currentColumn) {
    return;
  }

  const normalizedNext = normalizeToken(nextColumn);
  const duplicate = state.columns.find(
    (column) => column !== currentColumn && normalizeToken(column) === normalizedNext,
  );

  if (duplicate) {
    showToast(`Column "${duplicate}" already exists.`, 'error');
    return;
  }

  const columnIndex = state.columns.findIndex((column) => column === currentColumn);
  if (columnIndex === -1) {
    return;
  }

  snapshotForUndo();

  state.columns[columnIndex] = nextColumn;

  state.opportunities.forEach((row) => {
    if (Object.prototype.hasOwnProperty.call(row, currentColumn)) {
      row[nextColumn] = row[currentColumn];
      delete row[currentColumn];
      return;
    }

    if (!Object.prototype.hasOwnProperty.call(row, nextColumn)) {
      row[nextColumn] = '';
    }
  });

  state.auth.reviewRequests.forEach((request) => {
    if (!request.opportunityDraft || typeof request.opportunityDraft !== 'object') {
      return;
    }

    const draft = request.opportunityDraft;
    if (Object.prototype.hasOwnProperty.call(draft, currentColumn)) {
      draft[nextColumn] = draft[currentColumn];
      delete draft[currentColumn];
      return;
    }

    if (!Object.prototype.hasOwnProperty.call(draft, nextColumn)) {
      draft[nextColumn] = '';
    }
  });

  if (state.sort.key === currentColumn) {
    state.sort.key = nextColumn;
  }

  state.mappings = detectMappings(state.columns);
  state.lastUpdated = new Date().toISOString();
  syncWorkbookWithCurrentRows();
  saveStateToStorage();
  renderAll();
  showToast(`Renamed column to "${nextColumn}".`, 'success');
}

function handleCellEditorKeydown(event) {
  const editor = event.target.closest('.cell-editor');
  if (!editor) {
    return;
  }

  if (event.key === 'Enter') {
    event.preventDefault();
    editor.blur();
  }
}

function handleCellSelectChange(event) {
  const select = event.target.closest('.cell-select-editor');
  if (!select) {
    return;
  }

  if (!canDirectManageOpportunities() || isFocusModeEnabled()) {
    return;
  }

  const recordId = String(select.dataset.rowId || '').trim();
  const column = String(select.dataset.column || '').trim();
  if (!recordId || !column) {
    return;
  }

  const row = state.opportunities.find((item) => item._id === recordId);
  if (!row) {
    return;
  }

  const previousComparable = normalizeInlineComparableValue(row[column], column);
  const nextValue = coerceFormValue(select.value, column);
  const nextComparable = normalizeInlineComparableValue(nextValue, column);

  if (previousComparable === nextComparable) {
    select.value = normalizePriorityValue(row[column], { allowEmpty: false, fallback: 'Medium' });
    return;
  }

  snapshotForUndo();
  row[column] = nextValue;
  applyDefaultsToRows([row]);
  state.lastUpdated = new Date().toISOString();
  syncWorkbookWithCurrentRows();
  saveStateToStorage();
  renderAll();
}

function handleCellEditorBlur(event) {
  const editor = event.target.closest('.cell-editor');
  if (!editor) {
    return;
  }

  if (!canDirectManageOpportunities() || isFocusModeEnabled()) {
    return;
  }

  const recordId = String(editor.dataset.rowId || '').trim();
  const column = String(editor.dataset.column || '').trim();
  if (!recordId || !column) {
    return;
  }

  const row = state.opportunities.find((item) => item._id === recordId);
  if (!row) {
    return;
  }

  const previousComparable = normalizeInlineComparableValue(row[column], column);
  const nextRaw = String(editor.textContent ?? '').trim();
  const nextValue = coerceFormValue(nextRaw, column);
  const nextComparable = normalizeInlineComparableValue(nextValue, column);

  if (previousComparable === nextComparable) {
    editor.textContent = formatValueForInlineEditor(row[column], column);
    return;
  }

  snapshotForUndo();
  row[column] = nextValue;
  applyDefaultsToRows([row]);
  state.lastUpdated = new Date().toISOString();
  syncWorkbookWithCurrentRows();
  saveStateToStorage();
  renderAll();
}

function formatValueForInlineEditor(value, column) {
  if (value === null || value === undefined) {
    return '';
  }

  if (normalizeToken(column).includes('date')) {
    const date = parseDate(value);
    if (!date) {
      return String(value ?? '');
    }

    return date.toISOString().slice(0, 10);
  }

  return String(value);
}

function buildInlinePrioritySelectMarkup({ rowId, column, selectedValue }) {
  const normalizedSelected = normalizePriorityValue(selectedValue, { allowEmpty: false, fallback: 'Medium' });
  const optionsMarkup = PRIORITY_ORDER.map((priorityOption) => {
    const isSelected = priorityOption === normalizedSelected ? ' selected' : '';
    return `<option value="${escapeAttribute(priorityOption)}"${isSelected}>${escapeHtml(priorityOption)}</option>`;
  }).join('');

  return `<select class="cell-select-editor" data-row-id="${escapeAttribute(rowId)}" data-column="${escapeAttribute(
    column,
  )}">${optionsMarkup}</select>`;
}

function normalizeInlineComparableValue(value, column) {
  if (normalizeToken(column).includes('date')) {
    const date = parseDate(value);
    return date ? date.toISOString().slice(0, 10) : String(value ?? '').trim();
  }

  return String(value ?? '').trim();
}

function toggleSort(column) {
  if (state.sort.key !== column) {
    state.sort.key = column;
    state.sort.dir = 'asc';
    return;
  }

  if (state.sort.dir === 'asc') {
    state.sort.dir = 'desc';
    return;
  }

  state.sort.key = null;
  state.sort.dir = 'asc';
}

function addOpportunityInlineRow() {
  if (guardPresentationLock('Add opportunity')) {
    return;
  }

  if (!canDirectManageOpportunities()) {
    showToast('Only super admin and specialist/manager can add directly.', 'error');
    return;
  }

  snapshotForUndo();

  const newRow = { _id: createId() };
  state.columns.forEach((column) => {
    newRow[column] = '';
  });

  const sourceSheetKey = 'Source Sheet';
  if (state.workbook.sheetNames.length && state.workbook.selectedSheet !== ALL_SHEETS_VALUE) {
    if (!state.columns.includes(sourceSheetKey)) {
      state.columns.push(sourceSheetKey);
    }
    newRow[sourceSheetKey] = state.workbook.selectedSheet;
  }

  applyDefaultsToRows([newRow]);
  state.opportunities.unshift(newRow);
  state.lastUpdated = new Date().toISOString();
  syncWorkbookWithCurrentRows();
  saveStateToStorage();
  renderAll();
  showToast('New opportunity row added. Click cells to edit inline.', 'success');
}

function openRecordModal(recordId = null) {
  if (guardPresentationLock('Opportunity editor')) {
    return;
  }

  const directManage = canDirectManageOpportunities();
  const requestCreate = isStandardUser() && !recordId;

  if (!directManage && !requestCreate) {
    showToast('You do not have permission to directly edit opportunities.', 'error');
    return;
  }

  state.recordFormMode = requestCreate ? 'request-create' : 'direct';

  state.editingId = recordId;

  const stageKey = resolveFieldKey('stage');
  const probabilityKey = resolveFieldKey('probability');
  const priorityKey = resolveFieldKey('priority');

  let baseRecord = state.opportunities.find((row) => row._id === recordId) || null;

  if (!baseRecord) {
    baseRecord = {
      _id: createId(),
    };

    state.columns.forEach((column) => {
      baseRecord[column] = '';
    });

    baseRecord[stageKey] = BASE_STAGE_ORDER[0];
    baseRecord[probabilityKey] = 50;
    baseRecord[priorityKey] = 'Medium';
  }

  elements.modalTitle.textContent = requestCreate
    ? 'Request New Opportunity'
    : recordId
      ? 'Edit Opportunity'
      : 'Add Opportunity';

  buildRecordFormFields(baseRecord);

  elements.recordModal.classList.remove('hidden');
  elements.recordModal.setAttribute('aria-hidden', 'false');

  const firstInput = elements.formFields.querySelector('input, select, textarea');
  if (firstInput) {
    firstInput.focus();
  }
}

function closeRecordModal() {
  state.editingId = null;
  state.recordFormMode = 'direct';
  elements.recordModal.classList.add('hidden');
  elements.recordModal.setAttribute('aria-hidden', 'true');
  elements.recordForm.reset();
  elements.formFields.innerHTML = '';
}

function buildRecordFormFields(record) {
  elements.formFields.innerHTML = '';

  const stageKey = resolveFieldKey('stage');
  const priorityKey = resolveFieldKey('priority');
  const valueKey = resolveFieldKey('value');
  const probabilityKey = resolveFieldKey('probability');
  const notesKey = resolveFieldKey('notes');

  const stageOptions = getStageOptions(state.opportunities);

  state.columns.forEach((column, index) => {
    const field = document.createElement('div');
    field.className = 'form-field';

    const label = document.createElement('label');
    const inputId = `field-${index}`;
    label.setAttribute('for', inputId);
    label.textContent = column;

    field.appendChild(label);

    if (column === stageKey) {
      const select = document.createElement('select');
      select.id = inputId;
      select.name = column;

      stageOptions.forEach((optionValue) => {
        const option = document.createElement('option');
        option.value = optionValue;
        option.textContent = optionValue;
        if (String(record[column] || '').trim() === optionValue) {
          option.selected = true;
        }

        select.appendChild(option);
      });

      field.appendChild(select);
      elements.formFields.appendChild(field);
      return;
    }

    if (column === priorityKey) {
      const select = document.createElement('select');
      select.id = inputId;
      select.name = column;

      const normalizedPriority = normalizePriorityValue(record[column], { allowEmpty: false, fallback: 'Medium' });

      PRIORITY_ORDER.forEach((optionValue) => {
        const option = document.createElement('option');
        option.value = optionValue;
        option.textContent = optionValue;
        if (normalizedPriority === optionValue) {
          option.selected = true;
        }

        select.appendChild(option);
      });

      field.appendChild(select);
      elements.formFields.appendChild(field);
      return;
    }

    if (column === notesKey || normalizeToken(column).includes('note') || normalizeToken(column).includes('comment')) {
      const textarea = document.createElement('textarea');
      textarea.id = inputId;
      textarea.name = column;
      textarea.value = String(record[column] ?? '');
      field.appendChild(textarea);
      elements.formFields.appendChild(field);
      return;
    }

    const input = document.createElement('input');
    input.id = inputId;
    input.name = column;

    if (column === valueKey || column === probabilityKey || normalizeToken(column).includes('amount')) {
      input.type = 'number';
      input.step = 'any';
    } else if (normalizeToken(column).includes('date')) {
      input.type = 'date';
    } else {
      input.type = 'text';
    }

    input.value = normalizeValueForInput(record[column], input.type);
    field.appendChild(input);
    elements.formFields.appendChild(field);
  });
}

function normalizeValueForInput(value, type) {
  if (value === null || value === undefined) {
    return '';
  }

  if (type === 'date') {
    const date = parseDate(value);
    if (!date) {
      return '';
    }

    return date.toISOString().slice(0, 10);
  }

  return String(value);
}

function saveRecordFromModal() {
  if (guardPresentationLock('Opportunity editing')) {
    return;
  }

  const requestCreateFlow = state.recordFormMode === 'request-create';

  if (!requestCreateFlow && !canDirectManageOpportunities()) {
    showToast('You do not have permission to directly save opportunity changes.', 'error');
    return;
  }

  if (requestCreateFlow && !isStandardUser()) {
    showToast('Only technologists can submit opportunity requests from this flow.', 'error');
    return;
  }

  const formData = new FormData(elements.recordForm);
  const sourceSheetKey = 'Source Sheet';

  const payload = {};
  state.columns.forEach((column) => {
    payload[column] = coerceFormValue(formData.get(column), column);
  });

  const stageKey = resolveFieldKey('stage');
  if (!String(payload[stageKey] || '').trim()) {
    payload[stageKey] = BASE_STAGE_ORDER[0];
  }

  if (state.workbook.sheetNames.length && state.workbook.selectedSheet !== ALL_SHEETS_VALUE) {
    payload[sourceSheetKey] = state.workbook.selectedSheet;
    if (!state.columns.includes(sourceSheetKey)) {
      state.columns.push(sourceSheetKey);
    }
  }

  if (requestCreateFlow) {
    const currentUser = getCurrentUser();
    if (!currentUser) {
      showToast('Please sign in again.', 'error');
      return;
    }

    const notesKey = resolveFieldKey('notes');
    const request = {
      id: createId(),
      requestType: 'create',
      opportunityDraft: { ...payload },
      opportunityId: '',
      currentStage: 'New Opportunity',
      proposedStage: 'Create Opportunity',
      note: String(payload[notesKey] || '').trim(),
      status: 'pending',
      submittedByUserId: currentUser.id,
      submittedAt: new Date().toISOString(),
      reviewedByUserId: null,
      reviewedAt: null,
      reviewNote: '',
    };

    state.auth.reviewRequests.unshift(request);

    const requesterName = currentUser.name || currentUser.email;
    const company = String(payload[resolveFieldKey('company')] || payload[FALLBACK_FIELD_KEYS.company] || '').trim();
    const opportunityName = String(payload[resolveFieldKey('opportunity')] || payload[FALLBACK_FIELD_KEYS.opportunity] || '').trim();
    const label = opportunityName || company || 'a new opportunity';

    const managers = state.auth.users.filter((user) =>
      [ROLES.SUPER_ADMIN, ROLES.SPECIALIST_MANAGER].includes(normalizeRoleValue(user.role)),
    );

    managers.forEach((managerUser) => {
      createNotification({
        userId: managerUser.id,
        title: 'New Opportunity Creation Request',
        message: `${requesterName} submitted ${label} for review.`,
        type: 'review',
      });
    });

    saveStateToStorage();
    closeRecordModal();
    renderAll();
    showToast('Opportunity submitted for admin/specialist approval.', 'success');
    return;
  }

  snapshotForUndo();

  if (state.editingId) {
    const index = state.opportunities.findIndex((row) => row._id === state.editingId);
    if (index !== -1) {
      state.opportunities[index] = {
        ...state.opportunities[index],
        ...payload,
      };
    }

    showToast('Opportunity updated.', 'success');
  } else {
    state.opportunities.unshift({
      _id: createId(),
      ...payload,
    });

    showToast('Opportunity added.', 'success');
  }

  state.lastUpdated = new Date().toISOString();
  applyDefaultsToRows(state.opportunities);
  syncWorkbookWithCurrentRows();
  saveStateToStorage();
  closeRecordModal();
  renderAll();
}

function coerceFormValue(value, column) {
  const raw = String(value ?? '').trim();
  const priorityKey = resolveFieldKey('priority');

  if (column === priorityKey) {
    return normalizePriorityValue(raw, { allowEmpty: false, fallback: 'Medium' });
  }

  if (!raw) {
    return '';
  }

  const valueKey = resolveFieldKey('value');
  const probabilityKey = resolveFieldKey('probability');

  if (column === valueKey || column === probabilityKey || normalizeToken(column).includes('amount')) {
    const parsed = Number(raw);
    return Number.isFinite(parsed) ? parsed : raw;
  }

  if (normalizeToken(column).includes('date')) {
    const date = new Date(raw);
    if (!Number.isNaN(date.getTime())) {
      return date.toISOString().slice(0, 10);
    }
  }

  return raw;
}

function deleteRecord(recordId) {
  if (guardPresentationLock('Opportunity deletion')) {
    return;
  }

  if (!canDirectManageOpportunities()) {
    showToast('You do not have permission to delete opportunities.', 'error');
    return;
  }

  const found = state.opportunities.find((row) => row._id === recordId);
  if (!found) {
    return;
  }

  const confirmation = confirm('Delete this opportunity? This can be undone with Ctrl/Cmd + Z.');
  if (!confirmation) {
    return;
  }

  snapshotForUndo();
  state.opportunities = state.opportunities.filter((row) => row._id !== recordId);
  state.lastUpdated = new Date().toISOString();
  syncWorkbookWithCurrentRows();
  saveStateToStorage();
  renderAll();
  showToast('Opportunity deleted.', 'success');
}

function renderKanban(rows) {
  const stageKey = resolveFieldKey('stage');
  const stageOptions = getStageOptions(state.opportunities);
  const focusModeEnabled = isFocusModeEnabled();
  const canDirectManage = canDirectManageOpportunities() && !focusModeEnabled;
  const canSubmitRequest = canSubmitStatusRequest() && !focusModeEnabled;

  const grouped = new Map();
  stageOptions.forEach((stage) => {
    grouped.set(stage, []);
  });

  rows.forEach((row) => {
    const stage = String(row[stageKey] || BASE_STAGE_ORDER[0]).trim() || BASE_STAGE_ORDER[0];
    if (!grouped.has(stage)) {
      grouped.set(stage, []);
    }

    grouped.get(stage).push(row);
  });

  elements.kanbanBoard.innerHTML = '';

  grouped.forEach((records, stageName) => {
    const column = document.createElement('div');
    column.className = 'kanban-column';

    const header = document.createElement('header');
    header.innerHTML = `<h3>${escapeHtml(stageName)}</h3><span class="badge">${records.length}</span>`;

    const dropzone = document.createElement('div');
    dropzone.className = 'kanban-dropzone';
    dropzone.dataset.stage = stageName;

    if (!records.length) {
      const empty = document.createElement('div');
      empty.className = 'empty-state';
      empty.textContent = 'No opportunities';
      dropzone.appendChild(empty);
    }

    records.forEach((record) => {
      const card = document.createElement('article');
      card.className = 'kanban-card';
      card.draggable = canDirectManage;
      card.dataset.id = record._id;

      const company = String(getFieldValue(record, 'company') || '').trim();
      const opportunity = String(getFieldValue(record, 'opportunity') || '').trim();
      const owner = String(getFieldValue(record, 'owner') || '').trim();
      const value = getOpportunityValue(record);
      const probability = getOpportunityProbability(record);

      const title = company || opportunity || 'Untitled Opportunity';
      const subtitle = company && opportunity ? opportunity : owner;

      card.innerHTML = `
        <h4>${escapeHtml(title)}</h4>
        <div class="kanban-meta">
          <span>${escapeHtml(subtitle || 'No subtitle')}</span>
          <span>Value: ${escapeHtml(formatCurrency(value))}</span>
          <span>Probability: ${escapeHtml(`${probability.toFixed(1)}%`)}</span>
          <span>Owner: ${escapeHtml(owner || 'Unassigned')}</span>
        </div>
      `;

      if (canDirectManage) {
        const stageSelect = document.createElement('select');
        stageSelect.className = 'card-stage-select';
        stageSelect.dataset.id = record._id;

        stageOptions.forEach((optionStage) => {
          const option = document.createElement('option');
          option.value = optionStage;
          option.textContent = `Move to: ${optionStage}`;

          if (optionStage === stageName) {
            option.selected = true;
          }

          stageSelect.appendChild(option);
        });

        card.appendChild(stageSelect);
      } else if (canSubmitRequest) {
        const requestButton = document.createElement('button');
        requestButton.className = 'btn btn-ghost';
        requestButton.type = 'button';
        requestButton.dataset.action = 'request-status';
        requestButton.dataset.id = record._id;
        requestButton.textContent = 'Submit Status Update';
        requestButton.style.marginTop = '8px';
        card.appendChild(requestButton);
      }

      dropzone.appendChild(card);
    });

    column.appendChild(header);
    column.appendChild(dropzone);
    elements.kanbanBoard.appendChild(column);
  });
}

function getStageOptions(rows) {
  const stageKey = resolveFieldKey('stage');
  const dynamicStages = uniqueValues(rows.map((row) => row[stageKey]));

  const combined = [...BASE_STAGE_ORDER];
  dynamicStages.forEach((stage) => {
    if (!combined.includes(stage)) {
      combined.push(stage);
    }
  });

  return combined;
}

function moveRecordToStage(recordId, nextStage) {
  if (guardPresentationLock('Stage updates')) {
    return;
  }

  if (!canDirectManageOpportunities()) {
    showToast('You do not have permission to directly change status.', 'error');
    return;
  }

  const stageKey = resolveFieldKey('stage');
  const record = state.opportunities.find((item) => item._id === recordId);

  if (!record) {
    return;
  }

  const currentStage = String(record[stageKey] || '').trim();
  if (currentStage === nextStage) {
    return;
  }

  snapshotForUndo();
  record[stageKey] = nextStage;
  state.lastUpdated = new Date().toISOString();
  syncWorkbookWithCurrentRows();
  saveStateToStorage();
  renderAll();
  showToast(`Moved to ${nextStage}.`, 'success');
}

function onKanbanDragStart(event) {
  const card = event.target.closest('.kanban-card');
  if (!card) {
    return;
  }

  event.dataTransfer.effectAllowed = 'move';
  event.dataTransfer.setData('text/plain', card.dataset.id || '');
  card.classList.add('dragging');
}

function onKanbanDragEnd(event) {
  const card = event.target.closest('.kanban-card');
  if (card) {
    card.classList.remove('dragging');
  }

  document.querySelectorAll('.kanban-dropzone.drag-over').forEach((zone) => zone.classList.remove('drag-over'));
}

function onKanbanDragOver(event) {
  const zone = event.target.closest('.kanban-dropzone');
  if (!zone) {
    return;
  }

  event.preventDefault();
  zone.classList.add('drag-over');
}

function onKanbanDragLeave(event) {
  const zone = event.target.closest('.kanban-dropzone');
  if (!zone) {
    return;
  }

  if (!zone.contains(event.relatedTarget)) {
    zone.classList.remove('drag-over');
  }
}

function onKanbanDrop(event) {
  const zone = event.target.closest('.kanban-dropzone');
  if (!zone) {
    return;
  }

  event.preventDefault();
  zone.classList.remove('drag-over');

  const recordId = event.dataTransfer.getData('text/plain');
  const nextStage = zone.dataset.stage;
  if (!recordId || !nextStage) {
    return;
  }

  moveRecordToStage(recordId, nextStage);
}

function renderColumnAnalytics(rows) {
  if (
    !elements.analyticsColumnSelect ||
    !elements.analyticsHelperText ||
    !elements.analyticsTotalRows ||
    !elements.analyticsFilledValues ||
    !elements.analyticsUniqueValues ||
    !elements.analyticsDetectedType ||
    !elements.analyticsBreakdownBody
  ) {
    return;
  }

  const availableColumns = state.columns.filter((column) => column !== '_id');
  const selectedColumn = syncAnalyticsColumnSelectOptions(availableColumns);
  const report = buildColumnAnalyticsReport(rows, availableColumns, selectedColumn);

  elements.analyticsTotalRows.textContent = formatInteger(report.totalRows);
  elements.analyticsFilledValues.textContent = `${formatInteger(report.filledValueCount)} (${formatPercent(
    report.fillRate,
  )})`;
  elements.analyticsUniqueValues.textContent = formatInteger(report.uniqueValueCount);
  elements.analyticsDetectedType.textContent = report.detectedType;
  elements.analyticsHelperText.textContent = report.helperText;

  if (elements.exportAnalyticsCsvBtn) {
    elements.exportAnalyticsCsvBtn.disabled = !report.totalRows && !report.breakdownRows.length;
  }

  if (elements.printAnalyticsReportBtn) {
    elements.printAnalyticsReportBtn.disabled = !report.totalRows && !report.breakdownRows.length;
  }

  if (elements.analyticsBreakdownLabelHeader) {
    elements.analyticsBreakdownLabelHeader.textContent = report.breakdownLabel;
  }

  renderAnalyticsBreakdownRows(report.breakdownRows);
  renderColumnAnalyticsChart(report.chart);
}

function syncAnalyticsColumnSelectOptions(availableColumns) {
  const select = elements.analyticsColumnSelect;
  if (!select) {
    return ALL_ANALYTICS_COLUMNS_VALUE;
  }

  const currentSelection = sanitizeAnalyticsColumnSelection(
    state.ui.analyticsColumn,
    availableColumns,
  );

  select.innerHTML = '';

  const allOption = document.createElement('option');
  allOption.value = ALL_ANALYTICS_COLUMNS_VALUE;
  allOption.textContent = 'All Columns Overview';
  select.appendChild(allOption);

  availableColumns.forEach((column) => {
    const option = document.createElement('option');
    option.value = column;
    option.textContent = column;
    select.appendChild(option);
  });

  select.disabled = availableColumns.length === 0;
  select.value = currentSelection;
  state.ui.analyticsColumn = currentSelection;

  return currentSelection;
}

function sanitizeAnalyticsColumnSelection(selection, availableColumns) {
  const normalized = String(selection || '').trim();

  if (!availableColumns.length) {
    return ALL_ANALYTICS_COLUMNS_VALUE;
  }

  if (normalized === ALL_ANALYTICS_COLUMNS_VALUE) {
    return normalized;
  }

  if (availableColumns.includes(normalized)) {
    return normalized;
  }

  return ALL_ANALYTICS_COLUMNS_VALUE;
}

function buildColumnAnalyticsReport(rows, availableColumns, selectedColumn) {
  const normalizedSelection = sanitizeAnalyticsColumnSelection(selectedColumn, availableColumns);

  if (normalizedSelection === ALL_ANALYTICS_COLUMNS_VALUE) {
    return buildAllColumnsAnalyticsReport(rows, availableColumns);
  }

  return buildSingleColumnAnalyticsReport(rows, normalizedSelection);
}

function buildAllColumnsAnalyticsReport(rows, availableColumns) {
  const totalRows = rows.length;

  const breakdownRows = availableColumns
    .map((column) => {
      const values = rows.map((row) => row[column]);
      const meaningfulValues = values.filter((value) => hasMeaningfulCellValue(value));
      const fillRate = totalRows ? (meaningfulValues.length / totalRows) * 100 : 0;
      const uniqueValueCount = new Set(meaningfulValues.map((value) => String(value ?? '').trim())).size;

      return {
        label: column,
        count: meaningfulValues.length,
        share: fillRate,
        details: `${formatInteger(uniqueValueCount)} unique · ${detectColumnAnalyticsType(meaningfulValues)}`,
      };
    })
    .sort((a, b) => b.share - a.share || a.label.localeCompare(b.label));

  const filledValueCount = breakdownRows.reduce((sum, row) => sum + row.count, 0);
  const totalCells = totalRows * Math.max(1, availableColumns.length);
  const fillRate = totalCells ? (filledValueCount / totalCells) * 100 : 0;

  const topRows = breakdownRows.slice(0, 12);

  return {
    totalRows,
    filledValueCount,
    fillRate,
    uniqueValueCount: availableColumns.length,
    detectedType: 'All Columns',
    helperText: totalRows
      ? `Coverage across ${formatInteger(availableColumns.length)} columns and ${formatInteger(totalRows)} filtered rows.`
      : 'No rows available for analytics. Import data or clear filters to see detailed column analytics.',
    breakdownLabel: 'Column',
    breakdownRows,
    chart: {
      labels: topRows.length ? topRows.map((row) => row.label) : ['No Data'],
      data: topRows.length ? topRows.map((row) => Number(row.share.toFixed(2))) : [0],
      datasetLabel: 'Column Fill Rate (%)',
    },
  };
}

function buildSingleColumnAnalyticsReport(rows, column) {
  const totalRows = rows.length;
  const values = rows.map((row) => row[column]);
  const meaningfulValues = values.filter((value) => hasMeaningfulCellValue(value));
  const filledValueCount = meaningfulValues.length;
  const fillRate = totalRows ? (filledValueCount / totalRows) * 100 : 0;
  const uniqueValueCount = new Set(meaningfulValues.map((value) => String(value ?? '').trim())).size;

  if (!meaningfulValues.length) {
    return {
      totalRows,
      filledValueCount,
      fillRate,
      uniqueValueCount,
      detectedType: 'Empty',
      helperText: `Column "${column}" has no filled values in the current filtered dataset.`,
      breakdownLabel: 'Value / Bucket',
      breakdownRows: [],
      chart: {
        labels: ['No Data'],
        data: [0],
        datasetLabel: 'Count',
      },
    };
  }

  const detectedType = detectColumnAnalyticsType(meaningfulValues);

  if (detectedType === 'Numeric') {
    const numericValues = meaningfulValues.map((value) => parseNumber(value)).filter((value) => Number.isFinite(value));
    const numericReport = buildNumericDistribution(numericValues);

    return {
      totalRows,
      filledValueCount,
      fillRate,
      uniqueValueCount,
      detectedType,
      helperText: `Avg ${formatMetricNumber(numericReport.avg)} · Median ${formatMetricNumber(
        numericReport.median,
      )} · Min ${formatMetricNumber(numericReport.min)} · Max ${formatMetricNumber(numericReport.max)}`,
      breakdownLabel: 'Numeric Range',
      breakdownRows: numericReport.buckets.map((bucket) => ({
        label: bucket.label,
        count: bucket.count,
        share: filledValueCount ? (bucket.count / filledValueCount) * 100 : 0,
        details: `Frequency band for ${column}`,
      })),
      chart: {
        labels: numericReport.buckets.map((bucket) => bucket.label),
        data: numericReport.buckets.map((bucket) => bucket.count),
        datasetLabel: `${column} distribution`,
      },
    };
  }

  if (detectedType === 'Date') {
    const dateReport = buildDateDistribution(meaningfulValues);
    const rangeText = dateReport.minDate && dateReport.maxDate
      ? `${formatDate(dateReport.minDate)} → ${formatDate(dateReport.maxDate)}`
      : 'No valid date range';

    return {
      totalRows,
      filledValueCount,
      fillRate,
      uniqueValueCount,
      detectedType,
      helperText: `Date range: ${rangeText}`,
      breakdownLabel: 'Month',
      breakdownRows: dateReport.buckets.map((bucket) => ({
        label: bucket.label,
        count: bucket.count,
        share: filledValueCount ? (bucket.count / filledValueCount) * 100 : 0,
        details: `Timeline spread for ${column}`,
      })),
      chart: {
        labels: dateReport.buckets.length ? dateReport.buckets.map((bucket) => bucket.label) : ['No Date Data'],
        data: dateReport.buckets.length ? dateReport.buckets.map((bucket) => bucket.count) : [0],
        datasetLabel: `${column} timeline`,
      },
    };
  }

  const textBuckets = buildTextDistribution(meaningfulValues);

  return {
    totalRows,
    filledValueCount,
    fillRate,
    uniqueValueCount,
    detectedType,
    helperText:
      detectedType === 'Mixed'
        ? `Mixed values detected. Showing top recurring entries in "${column}".`
        : `Showing top recurring entries in "${column}".`,
    breakdownLabel: 'Value',
    breakdownRows: textBuckets.map((bucket) => ({
      label: bucket.label,
      count: bucket.count,
      share: filledValueCount ? (bucket.count / filledValueCount) * 100 : 0,
      details: 'Top frequency',
    })),
    chart: {
      labels: textBuckets.length ? textBuckets.map((bucket) => bucket.label) : ['No Data'],
      data: textBuckets.length ? textBuckets.map((bucket) => bucket.count) : [0],
      datasetLabel: `${column} frequency`,
    },
  };
}

function detectColumnAnalyticsType(values) {
  if (!Array.isArray(values) || !values.length) {
    return 'Empty';
  }

  let numericCount = 0;
  let dateCount = 0;

  values.forEach((value) => {
    if (isLikelyDateValue(value) && parseDate(value)) {
      dateCount += 1;
      return;
    }

    if (Number.isFinite(parseNumber(value))) {
      numericCount += 1;
      return;
    }
  });

  const total = values.length;
  const numericRatio = numericCount / total;
  const dateRatio = dateCount / total;

  if (numericRatio >= 0.75) {
    return 'Numeric';
  }

  if (dateRatio >= 0.75) {
    return 'Date';
  }

  if (numericCount > 0 || dateCount > 0) {
    return 'Mixed';
  }

  return 'Text';
}

function buildNumericDistribution(values, bucketCount = 8) {
  if (!values.length) {
    return {
      min: 0,
      max: 0,
      avg: 0,
      median: 0,
      buckets: [{ label: 'No Data', count: 0 }],
    };
  }

  const sorted = [...values].sort((a, b) => a - b);
  const min = sorted[0];
  const max = sorted[sorted.length - 1];
  const avg = sorted.reduce((sum, value) => sum + value, 0) / sorted.length;
  const mid = Math.floor(sorted.length / 2);
  const median =
    sorted.length % 2 === 0
      ? (sorted[mid - 1] + sorted[mid]) / 2
      : sorted[mid];

  if (min === max) {
    return {
      min,
      max,
      avg,
      median,
      buckets: [{ label: formatMetricNumber(min), count: sorted.length }],
    };
  }

  const span = max - min;
  const size = span / bucketCount;

  const buckets = Array.from({ length: bucketCount }, (_, index) => {
    const start = min + size * index;
    const end = index === bucketCount - 1 ? max : min + size * (index + 1);
    return {
      start,
      end,
      count: 0,
    };
  });

  sorted.forEach((value) => {
    let index = Math.floor((value - min) / size);
    if (index >= bucketCount) {
      index = bucketCount - 1;
    }

    buckets[index].count += 1;
  });

  const compactBuckets = buckets
    .filter((bucket) => bucket.count > 0)
    .map((bucket) => ({
      label: `${formatMetricNumber(bucket.start)} – ${formatMetricNumber(bucket.end)}`,
      count: bucket.count,
    }));

  return {
    min,
    max,
    avg,
    median,
    buckets: compactBuckets.length ? compactBuckets : [{ label: 'No Data', count: 0 }],
  };
}

function buildDateDistribution(values) {
  const bucketsMap = new Map();
  let minDate = null;
  let maxDate = null;

  values.forEach((value) => {
    if (!isLikelyDateValue(value)) {
      return;
    }

    const date = parseDate(value);
    if (!date) {
      return;
    }

    const monthKey = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
    bucketsMap.set(monthKey, (bucketsMap.get(monthKey) || 0) + 1);

    if (!minDate || date < minDate) {
      minDate = date;
    }

    if (!maxDate || date > maxDate) {
      maxDate = date;
    }
  });

  const buckets = [...bucketsMap.entries()]
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([monthKey, count]) => ({
      label: formatMonthKey(monthKey),
      count,
    }));

  return {
    minDate,
    maxDate,
    buckets,
  };
}

function isLikelyDateValue(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return true;
  }

  const text = String(value ?? '').trim();
  if (!text) {
    return false;
  }

  return (
    /^\d{4}-\d{1,2}-\d{1,2}$/.test(text) ||
    /^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$/.test(text) ||
    /^[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{2,4}$/.test(text) ||
    /^\d{1,2}\s+[A-Za-z]{3,9}\s+\d{2,4}$/.test(text)
  );
}

function buildTextDistribution(values, limit = 12) {
  const frequency = new Map();

  values.forEach((value) => {
    const text = String(value ?? '').trim();
    if (!text) {
      return;
    }

    frequency.set(text, (frequency.get(text) || 0) + 1);
  });

  let entries = [...frequency.entries()].sort(
    (a, b) => b[1] - a[1] || a[0].localeCompare(b[0], undefined, { numeric: true, sensitivity: 'base' }),
  );

  if (entries.length > limit) {
    const preserved = entries.slice(0, limit - 1);
    const othersCount = entries.slice(limit - 1).reduce((sum, [, count]) => sum + count, 0);
    entries = [...preserved, ['Others', othersCount]];
  }

  return entries.map(([label, count]) => ({ label, count }));
}

function renderAnalyticsBreakdownRows(rows) {
  elements.analyticsBreakdownBody.innerHTML = '';

  if (!rows.length) {
    const emptyRow = document.createElement('tr');
    emptyRow.innerHTML = '<td colspan="4" class="empty-state">No breakdown data available for current selection.</td>';
    elements.analyticsBreakdownBody.appendChild(emptyRow);
    return;
  }

  rows.forEach((row) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${escapeHtml(row.label)}</td>
      <td>${escapeHtml(formatInteger(row.count))}</td>
      <td>${escapeHtml(formatPercent(row.share))}</td>
      <td>${escapeHtml(row.details || '—')}</td>
    `;

    elements.analyticsBreakdownBody.appendChild(tr);
  });
}

function renderColumnAnalyticsChart(chartConfig) {
  if (!window.Chart || !elements.analyticsDetailChart) {
    return;
  }

  const textColor = getCssVar('--text');
  const borderColor = getCssVar('--border');

  state.charts.analytics = new Chart(elements.analyticsDetailChart, {
    type: 'bar',
    data: {
      labels: chartConfig.labels,
      datasets: [
        {
          label: chartConfig.datasetLabel,
          data: chartConfig.data,
          backgroundColor: chartConfig.labels.map((_, index) => chartPalette[index % chartPalette.length]),
          borderColor,
          borderWidth: 1,
        },
      ],
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          labels: {
            color: textColor,
          },
        },
      },
      scales: {
        x: {
          ticks: {
            color: textColor,
            autoSkip: false,
            maxRotation: 32,
            minRotation: 0,
          },
          grid: {
            color: borderColor,
          },
        },
        y: {
          ticks: {
            color: textColor,
          },
          grid: {
            color: borderColor,
          },
        },
      },
    },
  });
}

function formatPercent(value) {
  if (!Number.isFinite(value)) {
    return '0.0%';
  }

  return `${value.toFixed(1)}%`;
}

function formatMetricNumber(value, maxFractionDigits = 2) {
  if (!Number.isFinite(value)) {
    return '0';
  }

  return new Intl.NumberFormat(getLocaleForCurrency(state.currency || 'INR'), {
    maximumFractionDigits: maxFractionDigits,
  }).format(value);
}

function formatMonthKey(monthKey) {
  const [yearRaw, monthRaw] = String(monthKey || '').split('-');
  const year = Number(yearRaw);
  const month = Number(monthRaw);

  if (!Number.isFinite(year) || !Number.isFinite(month) || month < 1 || month > 12) {
    return String(monthKey || 'Unknown');
  }

  const date = new Date(year, month - 1, 1);
  return new Intl.DateTimeFormat(undefined, {
    month: 'short',
    year: 'numeric',
  }).format(date);
}

function renderCharts(rows, forecastSummary) {
  destroyCharts();

  if (!window.Chart) {
    return;
  }

  const textColor = getCssVar('--text');
  const borderColor = getCssVar('--border');

  const commonOptions = {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: {
        labels: {
          color: textColor,
        },
      },
    },
    scales: {
      x: {
        ticks: {
          color: textColor,
        },
        grid: {
          color: borderColor,
        },
      },
      y: {
        ticks: {
          color: textColor,
        },
        grid: {
          color: borderColor,
        },
      },
    },
  };

  const stageSummary = summarizeByStage(rows);
  state.charts.stage = new Chart(elements.stageChart, {
    type: 'doughnut',
    data: {
      labels: stageSummary.labels,
      datasets: [
        {
          data: stageSummary.data,
          backgroundColor: stageSummary.labels.map((_, index) => chartPalette[index % chartPalette.length]),
          borderWidth: 1,
          borderColor,
        },
      ],
    },
    options: {
      ...commonOptions,
      scales: undefined,
    },
  });

  const ownerSummary = summarizeValueByOwner(rows);
  state.charts.owner = new Chart(elements.ownerChart, {
    type: 'bar',
    data: {
      labels: ownerSummary.labels,
      datasets: [
        {
          label: 'Pipeline Value',
          data: ownerSummary.data,
          backgroundColor: ownerSummary.labels.map((_, index) => chartPalette[index % chartPalette.length]),
          borderColor,
          borderWidth: 1,
        },
      ],
    },
    options: commonOptions,
  });

  const trendSummary = summarizeMonthlyTrend(rows);
  state.charts.trend = new Chart(elements.trendChart, {
    type: 'line',
    data: {
      labels: trendSummary.labels,
      datasets: [
        {
          label: 'Projected Value',
          data: trendSummary.data,
          borderColor: chartPalette[0],
          backgroundColor: 'rgba(36,89,255,0.2)',
          fill: true,
          tension: 0.35,
        },
      ],
    },
    options: commonOptions,
  });

  const probabilitySummary = summarizeProbabilityBuckets(rows);
  state.charts.probability = new Chart(elements.probabilityChart, {
    type: 'bar',
    data: {
      labels: probabilitySummary.labels,
      datasets: [
        {
          label: 'Opportunities',
          data: probabilitySummary.data,
          backgroundColor: chartPalette,
          borderWidth: 1,
          borderColor,
        },
      ],
    },
    options: commonOptions,
  });

  const boostLabel = `${state.forecast.probabilityBoost > 0 ? '+' : ''}${state.forecast.probabilityBoost}%`;
  state.charts.forecast = new Chart(elements.forecastChart, {
    type: 'line',
    data: {
      labels: forecastSummary.labels,
      datasets: [
        {
          label: 'Base Forecast',
          data: forecastSummary.baseSeries,
          borderColor: '#8b5cf6',
          backgroundColor: 'rgba(139,92,246,0.18)',
          fill: true,
          tension: 0.35,
        },
        {
          label: `Adjusted Forecast (${boostLabel})`,
          data: forecastSummary.adjustedSeries,
          borderColor: '#14b8a6',
          backgroundColor: 'rgba(20,184,166,0.2)',
          fill: true,
          tension: 0.35,
        },
      ],
    },
    options: commonOptions,
  });
}

function destroyCharts() {
  Object.values(state.charts).forEach((chart) => {
    if (chart && typeof chart.destroy === 'function') {
      chart.destroy();
    }
  });

  state.charts = {
    stage: null,
    owner: null,
    trend: null,
    probability: null,
    forecast: null,
    compare: null,
    analytics: null,
  };
}

function summarizeByStage(rows) {
  if (!rows.length) {
    return { labels: ['No Data'], data: [1] };
  }

  const stageKey = resolveFieldKey('stage');
  const summary = new Map();

  rows.forEach((row) => {
    const stage = String(row[stageKey] || 'Unknown').trim() || 'Unknown';
    summary.set(stage, (summary.get(stage) || 0) + 1);
  });

  return {
    labels: [...summary.keys()],
    data: [...summary.values()],
  };
}

function summarizeValueByOwner(rows) {
  if (!rows.length) {
    return { labels: ['No Data'], data: [0] };
  }

  const ownerKey = resolveFieldKey('owner');
  const summary = new Map();

  rows.forEach((row) => {
    const owner = String(row[ownerKey] || 'Unassigned').trim() || 'Unassigned';
    summary.set(owner, (summary.get(owner) || 0) + getOpportunityValue(row));
  });

  return {
    labels: [...summary.keys()],
    data: [...summary.values()],
  };
}

function summarizeMonthlyTrend(rows) {
  if (!rows.length) {
    return { labels: ['No Data'], data: [0] };
  }

  const closeDateKey = resolveFieldKey('closeDate');
  const summary = new Map();

  rows.forEach((row) => {
    const date = parseDate(row[closeDateKey]);
    if (!date) {
      return;
    }

    const bucket = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
    summary.set(bucket, (summary.get(bucket) || 0) + getOpportunityValue(row));
  });

  if (!summary.size) {
    return { labels: ['No Date Data'], data: [0] };
  }

  const sorted = [...summary.entries()].sort((a, b) => a[0].localeCompare(b[0]));

  return {
    labels: sorted.map(([month]) => month),
    data: sorted.map(([, value]) => value),
  };
}

function summarizeProbabilityBuckets(rows) {
  const buckets = {
    '0-20%': 0,
    '21-40%': 0,
    '41-60%': 0,
    '61-80%': 0,
    '81-100%': 0,
  };

  rows.forEach((row) => {
    const probability = getOpportunityProbability(row);

    if (probability <= 20) {
      buckets['0-20%'] += 1;
    } else if (probability <= 40) {
      buckets['21-40%'] += 1;
    } else if (probability <= 60) {
      buckets['41-60%'] += 1;
    } else if (probability <= 80) {
      buckets['61-80%'] += 1;
    } else {
      buckets['81-100%'] += 1;
    }
  });

  if (!rows.length) {
    return {
      labels: ['No Data'],
      data: [0],
    };
  }

  return {
    labels: Object.keys(buckets),
    data: Object.values(buckets),
  };
}

function getOpportunityValue(row) {
  const value = getFieldValue(row, 'value');
  return numberOrZero(value);
}

function getOpportunityProbability(row) {
  const probabilityRaw = getFieldValue(row, 'probability');
  let probability = parseNumber(probabilityRaw);

  if (probability > 0 && probability <= 1) {
    probability *= 100;
  }

  if (!Number.isFinite(probability)) {
    return 0;
  }

  return Math.max(0, Math.min(100, probability));
}

function exportToXlsx() {
  if (!window.XLSX) {
    showToast('Excel export is not available right now.', 'error');
    return;
  }

  if (!state.opportunities.length) {
    showToast('No records to export.', 'error');
    return;
  }

  const rowsForExport = state.opportunities.map(stripInternalFields);
  const worksheet = XLSX.utils.json_to_sheet(rowsForExport);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Opportunities');
  XLSX.writeFile(workbook, 'Business-Opportunities-Updated.xlsx');
  showToast('Exported XLSX file.', 'success');
}

function exportToCsv() {
  if (!window.XLSX) {
    showToast('CSV export is not available right now.', 'error');
    return;
  }

  if (!state.opportunities.length) {
    showToast('No records to export.', 'error');
    return;
  }

  const rowsForExport = state.opportunities.map(stripInternalFields);
  const worksheet = XLSX.utils.json_to_sheet(rowsForExport);
  const csv = XLSX.utils.sheet_to_csv(worksheet);
  downloadFile('Business-Opportunities-Updated.csv', csv, 'text/csv;charset=utf-8;');
  showToast('Exported CSV file.', 'success');
}

function stripInternalFields(row) {
  const result = {};
  state.columns.forEach((column) => {
    result[column] = row[column] ?? '';
  });
  return result;
}

function downloadFile(filename, content, mimeType) {
  const blob = new Blob([content], { type: mimeType });
  const blobUrl = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = blobUrl;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();

  setTimeout(() => {
    URL.revokeObjectURL(blobUrl);
  }, 0);
}

function snapshotForUndo() {
  state.history.push(serializeState());
  if (state.history.length > 60) {
    state.history.shift();
  }

  state.future = [];
  updateUndoRedoButtons();
}

function undo() {
  if (guardPresentationLock('Undo changes')) {
    return;
  }

  if (!state.history.length) {
    return;
  }

  const current = serializeState();
  const previous = state.history.pop();
  state.future.push(current);
  restoreSerializedState(previous);
  showToast('Undo complete.', 'success');
}

function redo() {
  if (guardPresentationLock('Redo changes')) {
    return;
  }

  if (!state.future.length) {
    return;
  }

  const current = serializeState();
  const next = state.future.pop();
  state.history.push(current);
  restoreSerializedState(next);
  showToast('Redo complete.', 'success');
}

function updateUndoRedoButtons() {
  const isLocked = isPresentationLockEnabled();
  elements.undoBtn.disabled = isLocked || state.history.length === 0;
  elements.redoBtn.disabled = isLocked || state.future.length === 0;
}

function serializeState() {
  return JSON.stringify({
    opportunities: state.opportunities,
    columns: state.columns,
    mappings: state.mappings,
    compare: state.compare,
    currency: state.currency,
    forecast: state.forecast,
    filters: state.filters,
    sort: state.sort,
    lastUpdated: state.lastUpdated,
  });
}

function restoreSerializedState(serialized) {
  const parsed = JSON.parse(serialized);
  state.opportunities = Array.isArray(parsed.opportunities) ? parsed.opportunities : [];
  state.columns = mergeWithDefaultColumns(Array.isArray(parsed.columns) ? parsed.columns : DEFAULT_COLUMNS, {
    includeDefaultColumns: false,
  });
  state.mappings = parsed.mappings || detectMappings(state.columns);
  state.compare = normalizeCompareState(parsed.compare);
  state.currency = parsed.currency || state.currency || 'INR';
  state.forecast = normalizeForecastState(parsed.forecast);
  state.filters = parsed.filters || { search: '', stage: '', owner: '', priority: '' };
  state.sort = parsed.sort || { key: null, dir: 'asc' };
  state.lastUpdated = parsed.lastUpdated || new Date().toISOString();
  state.auth = sanitizeAuthState(state.auth);

  applyDefaultsToRows(state.opportunities);
  rebuildWorkbookContextFromRowsIfPossible();
  ensureDefaultSuperAdminUser();
  saveStateToStorage();

  elements.searchInput.value = state.filters.search || '';
  renderAll();
}

function saveStateToStorage() {
  const payload = {
    opportunities: state.opportunities,
    columns: state.columns,
    mappings: state.mappings,
    compare: state.compare,
    currency: state.currency,
    forecast: state.forecast,
    auth: {
      users: state.auth.users,
      currentUserId: state.auth.currentUserId,
      reviewRequests: state.auth.reviewRequests,
      notifications: state.auth.notifications,
      lastActivityAt: state.auth.lastActivityAt,
      security: state.auth.security,
    },
    lastUpdated: state.lastUpdated,
  };

  localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
}

function loadStateFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) {
      return false;
    }

    const parsed = JSON.parse(raw);
    state.opportunities = Array.isArray(parsed.opportunities) ? parsed.opportunities : [];
    state.columns = mergeWithDefaultColumns(Array.isArray(parsed.columns) ? parsed.columns : DEFAULT_COLUMNS, {
      includeDefaultColumns: false,
    });
    state.mappings = parsed.mappings || detectMappings(state.columns);
    state.compare = normalizeCompareState(parsed.compare);
    state.currency = parsed.currency || state.currency || 'INR';
    state.forecast = normalizeForecastState(parsed.forecast);
    state.auth = sanitizeAuthState(parsed.auth);
    state.lastUpdated = parsed.lastUpdated || new Date().toISOString();

    applyDefaultsToRows(state.opportunities);
    rebuildWorkbookContextFromRowsIfPossible();
    ensureDefaultSuperAdminUser();
    return true;
  } catch (error) {
    console.error(error);
    return false;
  }
}

function resetData() {
  if (guardPresentationLock('Workspace reset')) {
    return;
  }

  if (!isSuperAdmin()) {
    showToast('Only super admin can reset workspace data.', 'error');
    return;
  }

  const okay = confirm('Reset all records and clear local storage?');
  if (!okay) {
    return;
  }

  snapshotForUndo();
  state.opportunities = [];
  state.columns = [...DEFAULT_COLUMNS];
  state.mappings = detectMappings(state.columns);
  state.compare = {
    leftSheet: '',
    rightSheet: '',
  };
  state.forecast = {
    scenario: 'base',
    horizonMonths: FORECAST_PRESETS.base.horizonMonths,
    probabilityBoost: FORECAST_PRESETS.base.probabilityBoost,
  };
  state.filters = { search: '', stage: '', owner: '', priority: '' };
  state.sort = { key: null, dir: 'asc' };
  state.lastUpdated = new Date().toISOString();
  state.auth.reviewRequests = [];
  state.auth.notifications = [];
  state.auth.statusRequestTargetId = null;
  state.auth.lastActivityAt = Date.now();

  clearWorkbookContext();

  localStorage.removeItem(STORAGE_KEY);
  saveStateToStorage();
  elements.searchInput.value = '';

  renderAll();
  showToast('Workspace reset complete.', 'success');
}

function applyTheme(theme) {
  const normalized = sanitizeTheme(theme);
  document.documentElement.setAttribute('data-theme', normalized);
  localStorage.setItem(THEME_KEY, normalized);

  if (elements.themeSelect && elements.themeSelect.value !== normalized) {
    elements.themeSelect.value = normalized;
  }

  const iconByTheme = {
    light: '🌤️',
    dark: '🌙',
    midnight: '🌌',
    emerald: '🌿',
  };

  const label = `Theme: ${normalized}`;
  elements.themeToggleBtn.textContent = iconByTheme[normalized] || '🎨';
  elements.themeToggleBtn.title = `${label} (click to cycle)`;
  elements.themeToggleBtn.setAttribute('aria-label', `${label} (click to cycle)`);
}

function sanitizeDensityMode(mode) {
  const normalized = String(mode || '')
    .trim()
    .toLowerCase();

  return DENSITY_MODES.includes(normalized) ? normalized : DEFAULT_DENSITY;
}

function sanitizeTheme(theme) {
  const normalized = String(theme || '')
    .trim()
    .toLowerCase();

  return THEME_OPTIONS.includes(normalized) ? normalized : 'light';
}

function cycleTheme() {
  const current = sanitizeTheme(document.documentElement.getAttribute('data-theme'));
  const currentIndex = THEME_OPTIONS.indexOf(current);
  const nextTheme = THEME_OPTIONS[(currentIndex + 1) % THEME_OPTIONS.length];
  applyTheme(nextTheme);
  showToast(`Theme switched to ${nextTheme}.`, 'success');
}

function applyDensity(mode) {
  const normalized = sanitizeDensityMode(mode);
  document.documentElement.setAttribute('data-density', normalized);
  localStorage.setItem(DENSITY_KEY, normalized);

  if (!elements.densityToggleBtn) {
    return;
  }

  const compactEnabled = normalized === 'compact';
  elements.densityToggleBtn.textContent = compactEnabled ? '▤' : '▦';

  const nextLabel = compactEnabled ? 'Switch to comfortable density' : 'Switch to compact density';
  elements.densityToggleBtn.title = nextLabel;
  elements.densityToggleBtn.setAttribute('aria-label', nextLabel);
}

function isFocusModeEnabled() {
  return document.documentElement.getAttribute('data-focus-mode') === 'on';
}

function applyFocusMode(enabled) {
  const isEnabled = Boolean(enabled);
  document.documentElement.setAttribute('data-focus-mode', isEnabled ? 'on' : 'off');
  localStorage.setItem(FOCUS_MODE_KEY, isEnabled ? '1' : '0');

  if (!elements.focusModeBtn) {
    return;
  }

  elements.focusModeBtn.textContent = isEnabled ? '🧭' : '🎯';
  const nextLabel = isEnabled ? 'Disable focus mode' : 'Enable focus mode';
  elements.focusModeBtn.title = nextLabel;
  elements.focusModeBtn.setAttribute('aria-label', nextLabel);
  elements.focusModeBtn.setAttribute('aria-pressed', isEnabled ? 'true' : 'false');
}

function isPresentationLockEnabled() {
  return document.documentElement.getAttribute('data-presentation-lock') === 'on';
}

function applyPresentationLock(enabled, options = {}) {
  const { showToastMessage = false } = options;
  const isEnabled = Boolean(enabled);

  document.documentElement.setAttribute('data-presentation-lock', isEnabled ? 'on' : 'off');
  localStorage.setItem(PRESENTATION_LOCK_KEY, isEnabled ? '1' : '0');

  if (elements.presentationLockBtn) {
    elements.presentationLockBtn.textContent = isEnabled ? '🔒' : '🔓';

    const nextLabel = isEnabled ? 'Disable presentation lock' : 'Enable presentation lock';
    elements.presentationLockBtn.title = nextLabel;
    elements.presentationLockBtn.setAttribute('aria-label', nextLabel);
    elements.presentationLockBtn.setAttribute('aria-pressed', isEnabled ? 'true' : 'false');
  }

  syncPresentationLockUiState();

  if (showToastMessage) {
    showToast(
      isEnabled
        ? 'Presentation lock enabled. All editing actions are now read-only.'
        : 'Presentation lock disabled. Editing actions are available again.',
      'success',
    );
  }
}

function syncPresentationLockUiState() {
  const isLocked = isPresentationLockEnabled();

  if (elements.fileInput) {
    elements.fileInput.disabled = isLocked;
  }

  if (elements.importDataOnlyToggle) {
    elements.importDataOnlyToggle.disabled = isLocked;
  }

  document.querySelectorAll('label[for="fileInput"]').forEach((label) => {
    label.setAttribute('aria-disabled', isLocked ? 'true' : 'false');
  });

  document.querySelectorAll('label[for="importDataOnlyToggle"]').forEach((label) => {
    label.setAttribute('aria-disabled', isLocked ? 'true' : 'false');
  });

  [
    elements.autoLoadBtn,
    elements.loadDemoBtn,
    elements.addRecordBtn,
    elements.addColumnBtn,
    elements.resetDataBtn,
    elements.markAllReadBtn,
  ].forEach((button) => {
    if (button) {
      if (isLocked) {
        button.disabled = true;
      }
    }
  });

  if (elements.presentationLockBadge) {
    elements.presentationLockBadge.classList.toggle('hidden', !isLocked);
    elements.presentationLockBadge.textContent = isLocked ? '🔒 Locked' : '';
  }

  [elements.changePasswordForm, elements.createUserForm, elements.sessionTimeoutForm].forEach((form) => {
    if (!form) {
      return;
    }

    Array.from(form.querySelectorAll('input, select, textarea, button')).forEach((control) => {
      control.disabled = isLocked;
    });
  });

  updateAppTitleEditAccess();
}

function guardPresentationLock(actionLabel = 'This action') {
  if (!isPresentationLockEnabled()) {
    return false;
  }

  showToast(`${actionLabel} is disabled while Presentation Lock is enabled.`, 'error');
  return true;
}

function initializeAuthHint() {
  if (!elements.defaultPasswordValue) {
    return;
  }

  elements.defaultPasswordValue.textContent = DEFAULT_SUPER_ADMIN_PASSWORD;

  if (elements.defaultPasswordHint) {
    elements.defaultPasswordHint.classList.add('hidden');
  }

  if (elements.revealDefaultPasswordBtn) {
    elements.revealDefaultPasswordBtn.textContent = 'Show password';
    elements.revealDefaultPasswordBtn.setAttribute('aria-expanded', 'false');
  }
}

function toggleDefaultPasswordHint() {
  if (!elements.defaultPasswordHint || !elements.revealDefaultPasswordBtn) {
    return;
  }

  const shouldReveal = elements.defaultPasswordHint.classList.contains('hidden');
  elements.defaultPasswordHint.classList.toggle('hidden', !shouldReveal);
  elements.revealDefaultPasswordBtn.textContent = shouldReveal ? 'Hide password' : 'Show password';
  elements.revealDefaultPasswordBtn.setAttribute('aria-expanded', shouldReveal ? 'true' : 'false');
}

function setBusyState(isBusy, message = 'Working...') {
  if (!elements.busyOverlay) {
    return;
  }

  if (isBusy && elements.busyMessage) {
    elements.busyMessage.textContent = message;
  }

  elements.busyOverlay.classList.toggle('hidden', !isBusy);
  elements.busyOverlay.setAttribute('aria-hidden', isBusy ? 'false' : 'true');
}

function inferPreferredTheme() {
  if (window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches) {
    return 'dark';
  }

  return 'light';
}

function showToast(message, type = 'info') {
  const toast = document.createElement('div');
  toast.className = `toast ${type}`;
  toast.textContent = message;

  elements.toastContainer.appendChild(toast);

  setTimeout(() => {
    toast.remove();
  }, 3200);
}

function parseNumber(value) {
  if (typeof value === 'number' && Number.isFinite(value)) {
    return value;
  }

  const rawText = String(value ?? '').trim();
  if (!rawText) {
    return Number.NaN;
  }

  const isNegativeByParens = rawText.startsWith('(') && rawText.endsWith(')');

  const text = rawText
    .replace(/[()]/g, '')
    .replace(/[,%\s]/g, '')
    .replace(/[^\d.-]/g, '');

  if (!text) {
    return Number.NaN;
  }

  const parsed = Number(text);
  if (!Number.isFinite(parsed)) {
    return Number.NaN;
  }

  return isNegativeByParens ? -Math.abs(parsed) : parsed;
}

function numberOrZero(value) {
  const parsed = parseNumber(value);
  return Number.isFinite(parsed) ? parsed : 0;
}

function parseDate(value) {
  if (!value) {
    return null;
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value;
  }

  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? null : date;
}

function formatCurrency(value) {
  const currency = state.currency || 'INR';
  const locale = getLocaleForCurrency(currency);
  const safeValue = Number.isFinite(value) ? value : 0;

  return new Intl.NumberFormat(locale, {
    style: 'currency',
    currency,
    maximumFractionDigits: 0,
  }).format(safeValue);
}

function formatInteger(value) {
  return new Intl.NumberFormat(getLocaleForCurrency(state.currency || 'INR')).format(value);
}

function formatSignedInteger(value) {
  if (!Number.isFinite(value) || value === 0) {
    return formatInteger(0);
  }

  const absolute = formatInteger(Math.abs(value));
  return value > 0 ? `+${absolute}` : `-${absolute}`;
}

function formatSignedCurrency(value) {
  if (!Number.isFinite(value) || value === 0) {
    return formatCurrency(0);
  }

  const absolute = formatCurrency(Math.abs(value));
  return value > 0 ? `+${absolute}` : `-${absolute}`;
}

function formatSignedPercent(value) {
  if (!Number.isFinite(value) || value === 0) {
    return '0.0%';
  }

  const absolute = `${Math.abs(value).toFixed(1)}%`;
  return value > 0 ? `+${absolute}` : `-${absolute}`;
}

function getLocaleForCurrency(currency) {
  return CURRENCY_LOCALE_MAP[currency] || 'en-US';
}

function formatDate(dateInput) {
  const date = dateInput instanceof Date ? dateInput : parseDate(dateInput);
  if (!date) {
    return '—';
  }

  return new Intl.DateTimeFormat(undefined, {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  }).format(date);
}

function formatDateTime(dateInput) {
  const date = dateInput instanceof Date ? dateInput : parseDate(dateInput);
  if (!date) {
    return '—';
  }

  return new Intl.DateTimeFormat(undefined, {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  }).format(date);
}

function escapeHtml(value) {
  return String(value ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#039;');
}

function escapeAttribute(value) {
  return escapeHtml(value).replaceAll('`', '&#096;');
}

function getCssVar(variable) {
  return getComputedStyle(document.documentElement).getPropertyValue(variable).trim();
}

function createId() {
  if (window.crypto && typeof window.crypto.randomUUID === 'function') {
    return window.crypto.randomUUID();
  }

  return `opp-${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function isoDateFromOffset(daysOffset) {
  const date = new Date();
  date.setDate(date.getDate() + daysOffset);
  return date.toISOString().slice(0, 10);
}
