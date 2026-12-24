const loginPanel = document.getElementById("loginPanel");
const appPanel = document.getElementById("appPanel");
const loginForm = document.getElementById("loginForm");
const loginMessage = document.getElementById("loginMessage");
const loginCopy = document.getElementById("loginCopy");
const loginButton = document.getElementById("loginButton");
const logoutButton = document.getElementById("logoutButton");
const menuToggleButton = document.getElementById("menuToggleButton");
const workspaceMenu = document.getElementById("workspaceMenu");
const brandSubtitle = document.querySelector(".brand-subtitle");
const heroTopline = document.querySelector(".hero-topline");
const heroTitle = document.querySelector(".brand-title");
const heroThesis = document.querySelector(".hero-thesis");
const statusRow = document.querySelector(".status-row");
const brandLockupEyebrow = document.querySelector(".brand-lockup .eyebrow");
const dashboardSection = document.getElementById("dashboardSection");
const entityPerformanceSection = document.getElementById("entityPerformanceSection");
const form = document.getElementById("investmentForm");
const loadCompanyDetailsButton = document.getElementById("loadCompanyDetailsButton");
const formMessage = document.getElementById("formMessage");
const updatesList = document.getElementById("updatesList");
const authStatus = document.getElementById("authStatus");
const emailStatus = document.getElementById("emailStatus");
const recipientStatus = document.getElementById("recipientStatus");
const heroCopy = document.querySelector(".hero-copy");
const roleNotice = document.getElementById("roleNotice");
const refreshButton = document.getElementById("refreshButton");
const submitButton = document.getElementById("submitButton");
const downloadCsvButton = document.getElementById("downloadCsvButton");
const downloadExcelButton = document.getElementById("downloadExcelButton");
const downloadBackupButton = document.getElementById("downloadBackupButton");
const downloadFamilyOfficeWorkbookButton = document.getElementById(
  "downloadFamilyOfficeWorkbookButton"
);
const downloadReconciliationButton = document.getElementById("downloadReconciliationButton");
const saveAllReconciliationButton = document.getElementById("saveAllReconciliationButton");
const previewDigestButton = document.getElementById("previewDigestButton");
const sendDigestButton = document.getElementById("sendDigestButton");
const digestMessage = document.getElementById("digestMessage");
const digestPreview = document.getElementById("digestPreview");
const reconciliationMessage = document.getElementById("reconciliationMessage");
const importWorkbookFile = document.getElementById("importWorkbookFile");
const restoreBackupFile = document.getElementById("restoreBackupFile");
const importWorkbookLabel = document.querySelector("label[for='importWorkbookFile']");
const restoreBackupLabel = document.querySelector("label[for='restoreBackupFile']");
const importWorkbookMessage = document.getElementById("importWorkbookMessage");
const cancelEditButton = document.getElementById("cancelEditButton");
const editingInvestmentId = document.getElementById("editingInvestmentId");
const notesField = document.getElementById("notesField");
const deckSummaryField = document.getElementById("deckSummaryField");
const deckFile = document.getElementById("deckFile");
const deckMessage = document.getElementById("deckMessage");
const summarizeDeckButton = document.getElementById("summarizeDeckButton");
const deckDropZone = document.getElementById("deckDropZone");
const deckFileName = document.getElementById("deckFileName");
const capitalActivityList = document.getElementById("capitalActivityList");
const addCapitalActivityButton = document.getElementById("addCapitalActivityButton");
const documentFile = document.getElementById("documentFile");
const documentDropZone = document.getElementById("documentDropZone");
const documentMessage = document.getElementById("documentMessage");
const uploadedDocumentsList = document.getElementById("uploadedDocumentsList");
const companyDocumentFile = document.getElementById("companyDocumentFile");
const companyDocumentDropZone = document.getElementById("companyDocumentDropZone");
const companyDocumentMessage = document.getElementById("companyDocumentMessage");
const emailSummaryInput = document.getElementById("emailSummaryInput");
const summarizeEmailButton = document.getElementById("summarizeEmailButton");
const emailMessage = document.getElementById("emailMessage");
const dashboardCards = document.getElementById("dashboardCards");
const entityPerformanceCards = document.getElementById("entityPerformanceCards");
const dataQualitySummary = document.getElementById("dataQualitySummary");
const dataQualityList = document.getElementById("dataQualityList");
const publicStockSummary = document.getElementById("publicStockSummary");
const publicStockList = document.getElementById("publicStockList");
const publicStockEntityFilter = document.getElementById("publicStockEntityFilter");
const publicStockSearchFilter = document.getElementById("publicStockSearchFilter");
const refreshPublicStockPricesButton = document.getElementById("refreshPublicStockPricesButton");
const publicStockPriceMessage = document.getElementById("publicStockPriceMessage");
const cashSummary = document.getElementById("cashSummary");
const cashList = document.getElementById("cashList");
const cashEntityFilter = document.getElementById("cashEntityFilter");
const cashInstitutionFilter = document.getElementById("cashInstitutionFilter");
const fixedIncomeSummary = document.getElementById("fixedIncomeSummary");
const fixedIncomeLadder = document.getElementById("fixedIncomeLadder");
const fixedIncomeList = document.getElementById("fixedIncomeList");
const fixedIncomeEntityFilter = document.getElementById("fixedIncomeEntityFilter");
const fixedIncomeTypeFilter = document.getElementById("fixedIncomeTypeFilter");
const fixedIncomeSearchFilter = document.getElementById("fixedIncomeSearchFilter");
const fixedIncomeMaturityFilter = document.getElementById("fixedIncomeMaturityFilter");
const realEstateSummary = document.getElementById("realEstateSummary");
const realEstateList = document.getElementById("realEstateList");
const realEstateEntityFilter = document.getElementById("realEstateEntityFilter");
const realEstateTypeFilter = document.getElementById("realEstateTypeFilter");
const realEstateSearchFilter = document.getElementById("realEstateSearchFilter");
const addPublicSquareStockButton = document.getElementById("addPublicSquareStockButton");
const addSpaceXStockButton = document.getElementById("addSpaceXStockButton");
const realEstateDetailsPanel = document.getElementById("realEstateDetailsPanel");
const realEstatePropertyNameField = document.getElementById("realEstatePropertyNameField");
const realEstateAddressField = document.getElementById("realEstateAddressField");
const realEstateCityField = document.getElementById("realEstateCityField");
const realEstateStateField = document.getElementById("realEstateStateField");
const realEstateZipField = document.getElementById("realEstateZipField");
const realEstateEntityOwnerField = document.getElementById("realEstateEntityOwnerField");
const realEstatePropertyTypeField = document.getElementById("realEstatePropertyTypeField");
const realEstateOwnershipPercentField = document.getElementById("realEstateOwnershipPercentField");
const realEstateOwnershipNotesField = document.getElementById("realEstateOwnershipNotesField");
const realEstateAcquisitionDateField = document.getElementById("realEstateAcquisitionDateField");
const realEstatePurchasePriceField = document.getElementById("realEstatePurchasePriceField");
const realEstateCostBasisField = document.getElementById("realEstateCostBasisField");
const realEstateAppraisedValueField = document.getElementById("realEstateAppraisedValueField");
const realEstateAppraisalDateField = document.getElementById("realEstateAppraisalDateField");
const realEstateAppraiserField = document.getElementById("realEstateAppraiserField");
const realEstateAppraisalDocumentField = document.getElementById("realEstateAppraisalDocumentField");
const realEstateInternalValueOverrideField = document.getElementById("realEstateInternalValueOverrideField");
const realEstateInternalValueDateField = document.getElementById("realEstateInternalValueDateField");
const realEstateDebtField = document.getElementById("realEstateDebtField");
const realEstateLoanLenderField = document.getElementById("realEstateLoanLenderField");
const realEstateDebtInterestRateField = document.getElementById("realEstateDebtInterestRateField");
const realEstateDebtMaturityDateField = document.getElementById("realEstateDebtMaturityDateField");
const realEstateDebtServiceField = document.getElementById("realEstateDebtServiceField");
const realEstateLoanNotesField = document.getElementById("realEstateLoanNotesField");
const realEstateNoiField = document.getElementById("realEstateNoiField");
const realEstateRevenueField = document.getElementById("realEstateRevenueField");
const realEstateCapRateField = document.getElementById("realEstateCapRateField");
const realEstateOccupancyField = document.getElementById("realEstateOccupancyField");
const realEstateSquareFootageField = document.getElementById("realEstateSquareFootageField");
const realEstateAcreageField = document.getElementById("realEstateAcreageField");
const realEstateUnitsField = document.getElementById("realEstateUnitsField");
const realEstatePropertyTaxesField = document.getElementById("realEstatePropertyTaxesField");
const realEstateInsuranceField = document.getElementById("realEstateInsuranceField");
const realEstateOtherExpensesField = document.getElementById("realEstateOtherExpensesField");
const realEstateOperatingNotesField = document.getElementById("realEstateOperatingNotesField");
const realEstateValuePreview = document.getElementById("realEstateValuePreview");
const bondDetailsPanel = document.getElementById("bondDetailsPanel");
const bondIssuerField = document.getElementById("bondIssuerField");
const bondDescriptionField = document.getElementById("bondDescriptionField");
const bondTypeField = document.getElementById("bondTypeField");
const bondCusipField = document.getElementById("bondCusipField");
const bondEntityOwnerField = document.getElementById("bondEntityOwnerField");
const bondParValueField = document.getElementById("bondParValueField");
const bondPurchasePriceField = document.getElementById("bondPurchasePriceField");
const bondPurchaseDateField = document.getElementById("bondPurchaseDateField");
const bondCostBasisField = document.getElementById("bondCostBasisField");
const bondCouponRateField = document.getElementById("bondCouponRateField");
const bondCouponFrequencyField = document.getElementById("bondCouponFrequencyField");
const bondMaturityDateField = document.getElementById("bondMaturityDateField");
const bondCallDateField = document.getElementById("bondCallDateField");
const bondCallPriceField = document.getElementById("bondCallPriceField");
const bondCurrentPriceField = document.getElementById("bondCurrentPriceField");
const bondMarketPriceDateField = document.getElementById("bondMarketPriceDateField");
const bondMarketValueField = document.getElementById("bondMarketValueField");
const bondYieldToMaturityField = document.getElementById("bondYieldToMaturityField");
const bondYieldToCallField = document.getElementById("bondYieldToCallField");
const bondCurrentYieldField = document.getElementById("bondCurrentYieldField");
const bondCreditRatingField = document.getElementById("bondCreditRatingField");
const bondInsurerField = document.getElementById("bondInsurerField");
const bondTaxStatusField = document.getElementById("bondTaxStatusField");
const bondAccruedInterestField = document.getElementById("bondAccruedInterestField");
const bondValuePreview = document.getElementById("bondValuePreview");
const cashDetailsPanel = document.getElementById("cashDetailsPanel");
const cashAccountNameField = document.getElementById("cashAccountNameField");
const cashInstitutionField = document.getElementById("cashInstitutionField");
const cashAccountTypeField = document.getElementById("cashAccountTypeField");
const cashBalanceField = document.getElementById("cashBalanceField");
const cashBalanceDateField = document.getElementById("cashBalanceDateField");
const stockDetailsPanel = document.getElementById("stockDetailsPanel");
const stockValuePreview = document.getElementById("stockValuePreview");
const fetchStockQuoteButton = document.getElementById("fetchStockQuoteButton");
const stockQuoteMessage = document.getElementById("stockQuoteMessage");
const valuationHelperText = document.getElementById("valuationHelperText");
const entityDetailSection = document.getElementById("entityDetailSection");
const entityDetailTitle = document.getElementById("entityDetailTitle");
const entityDetailCopy = document.getElementById("entityDetailCopy");
const entityDetailSummary = document.getElementById("entityDetailSummary");
const entityDetailInvestments = document.getElementById("entityDetailInvestments");
const closeEntityDetailButton = document.getElementById("closeEntityDetailButton");
const xirrAuditEntitySelect = document.getElementById("xirrAuditEntitySelect");
const xirrAuditSummary = document.getElementById("xirrAuditSummary");
const xirrAuditTable = document.getElementById("xirrAuditTable");
const entityFilter = document.getElementById("entityFilter");
const searchFilter = document.getElementById("searchFilter");
const statusFilter = document.getElementById("statusFilter");
const stageFilter = document.getElementById("stageFilter");
const ownerFilter = document.getElementById("ownerFilter");
const aiAnalystSection = document.getElementById("aiAnalystSection");
const aiAnalystWidgetToggleButton = document.getElementById("aiAnalystWidgetToggleButton");
const aiAnalystWidgetMinimizeButton = document.getElementById("aiAnalystWidgetMinimizeButton");
const aiAnalystWidgetCloseButton = document.getElementById("aiAnalystWidgetCloseButton");
const aiAnalystCompanyField = document.getElementById("aiAnalystCompanyField");
const aiAnalystEntityField = document.getElementById("aiAnalystEntityField");
const aiAnalystPromptField = document.getElementById("aiAnalystPromptField");
const askAiAnalystButton = document.getElementById("askAiAnalystButton");
const clearAiAnalystButton = document.getElementById("clearAiAnalystButton");
const useAiAnalystInSummaryButton = document.getElementById("useAiAnalystInSummaryButton");
const aiAnalystMessage = document.getElementById("aiAnalystMessage");
const aiAnalystResponseCard = document.getElementById("aiAnalystResponseCard");
const aiAnalystContextLabel = document.getElementById("aiAnalystContextLabel");
const aiAnalystResponseBody = document.getElementById("aiAnalystResponseBody");
const companySuggestions = document.getElementById("companySuggestions");
const companyPanel = document.getElementById("companyPanel");
const companyPanelTitle = document.getElementById("companyPanelTitle");
const companyPanelCopy = document.getElementById("companyPanelCopy");
const openAiAnalystButton = document.getElementById("openAiAnalystButton");
const generateInvestmentSummaryButton = document.getElementById("generateInvestmentSummaryButton");
const requestLatestUpdateButton = document.getElementById("requestLatestUpdateButton");
const updateRequestModal = document.getElementById("updateRequestModal");
const updateRequestForm = document.getElementById("updateRequestForm");
const updateRequestRecipientField = document.getElementById("updateRequestRecipientField");
const updateRequestSubjectField = document.getElementById("updateRequestSubjectField");
const updateRequestBodyField = document.getElementById("updateRequestBodyField");
const updateRequestMaterialsList = document.getElementById("updateRequestMaterialsList");
const updateRequestMessage = document.getElementById("updateRequestMessage");
const sendUpdateRequestButton = document.getElementById("sendUpdateRequestButton");
const closeUpdateRequestModalButton = document.getElementById("closeUpdateRequestModalButton");
const cancelUpdateRequestButton = document.getElementById("cancelUpdateRequestButton");
const investmentSummaryPanel = document.getElementById("investmentSummaryPanel");
const investmentSummaryDocument = document.getElementById("investmentSummaryDocument");
const printInvestmentSummaryButton = document.getElementById("printInvestmentSummaryButton");
const closeInvestmentSummaryButton = document.getElementById("closeInvestmentSummaryButton");
const companySummary = document.getElementById("companySummary");
const companyHighlights = document.getElementById("companyHighlights");
const companyContactInfo = document.getElementById("companyContactInfo");
const companyPerformanceSummary = document.getElementById("companyPerformanceSummary");
const companyEntityPerformance = document.getElementById("companyEntityPerformance");
const companyOwnershipSummary = document.getElementById("companyOwnershipSummary");
const companyDeckSummaries = document.getElementById("companyDeckSummaries");
const companyDecisionLog = document.getElementById("companyDecisionLog");
const companyNextSteps = document.getElementById("companyNextSteps");
const companyFollowOnCapital = document.getElementById("companyFollowOnCapital");
const companyValuationHistory = document.getElementById("companyValuationHistory");
const investmentTimeline = document.getElementById("investmentTimeline");
const companyTimeline = document.getElementById("companyTimeline");
const reportUpdateTypeFilter = document.getElementById("reportUpdateTypeFilter");
const reportUpdatePeriodFilter = document.getElementById("reportUpdatePeriodFilter");
const addReportUpdateButton = document.getElementById("addReportUpdateButton");
const compareLatestReportUpdatesButton = document.getElementById(
  "compareLatestReportUpdatesButton"
);
const generateInvestmentHistorySummaryButton = document.getElementById(
  "generateInvestmentHistorySummaryButton"
);
const generateAllReportSummaryButton = document.getElementById(
  "generateAllReportSummaryButton"
);
const reportUpdateComposer = document.getElementById("reportUpdateComposer");
const reportUpdateDateField = document.getElementById("reportUpdateDateField");
const reportUpdatePeriodField = document.getElementById("reportUpdatePeriodField");
const reportUpdateTypeField = document.getElementById("reportUpdateTypeField");
const reportUpdateSourceTypeField = document.getElementById("reportUpdateSourceTypeField");
const reportUpdateTitleField = document.getElementById("reportUpdateTitleField");
const reportUpdateFileDropZone = document.getElementById("reportUpdateFileDropZone");
const reportUpdateFileInput = document.getElementById("reportUpdateFileInput");
const reportUpdateFileName = document.getElementById("reportUpdateFileName");
const reportUpdateOriginalNotesField = document.getElementById("reportUpdateOriginalNotesField");
const reportUpdateAiSummaryField = document.getElementById("reportUpdateAiSummaryField");
const reportUpdateKeyMetricsField = document.getElementById("reportUpdateKeyMetricsField");
const reportUpdateKeyWinsField = document.getElementById("reportUpdateKeyWinsField");
const reportUpdateKeyRisksField = document.getElementById("reportUpdateKeyRisksField");
const reportUpdateActionItemsField = document.getElementById("reportUpdateActionItemsField");
const reportUpdateAttachmentField = document.getElementById("reportUpdateAttachmentField");
const summarizeReportUpdateDraftButton = document.getElementById(
  "summarizeReportUpdateDraftButton"
);
const saveReportUpdateButton = document.getElementById("saveReportUpdateButton");
const cancelReportUpdateButton = document.getElementById("cancelReportUpdateButton");
const reportUpdateMessage = document.getElementById("reportUpdateMessage");
const reportUpdateInsightPanel = document.getElementById("reportUpdateInsightPanel");
const reportUpdateInsightTitle = document.getElementById("reportUpdateInsightTitle");
const reportUpdateInsightBody = document.getElementById("reportUpdateInsightBody");
const useReportInsightInSummaryButton = document.getElementById("useReportInsightInSummaryButton");
const closeReportUpdateInsightButton = document.getElementById("closeReportUpdateInsightButton");
const reportUpdatesList = document.getElementById("reportUpdatesList");
const closeCompanyPanelButton = document.getElementById("closeCompanyPanelButton");
const taskForm = document.getElementById("taskForm");
const taskMessage = document.getElementById("taskMessage");
const saveTaskButton = document.getElementById("saveTaskButton");
const cancelTaskEditButton = document.getElementById("cancelTaskEditButton");
const editingTaskId = document.getElementById("editingTaskId");
const tasksList = document.getElementById("tasksList");
const companyTasks = document.getElementById("companyTasks");
const aiUpdateInboxSummary = document.getElementById("aiUpdateInboxSummary");
const bvIntelligenceStatus = document.getElementById("bvIntelligenceStatus");
const bvDailyBriefContent = document.getElementById("bvDailyBriefContent");
const bvDailyBriefPanel = document.getElementById("bvDailyBriefPanel");
const bvServerBriefPanel = document.getElementById("bvServerBriefPanel");
const bvServerBriefButton = document.getElementById("bvServerBriefButton");
const bvServerBriefMessage = document.getElementById("bvServerBriefMessage");
const bvServerBriefContent = document.getElementById("bvServerBriefContent");
let bvServerBriefGeneration = 0;
const bvDeliveryPanel = document.getElementById("bvDeliveryPanel");
const bvDeliveryPreviewButton = document.getElementById("bvDeliveryPreviewButton");
const bvDeliverySendButton = document.getElementById("bvDeliverySendButton");
const bvDeliveryMessage = document.getElementById("bvDeliveryMessage");
const bvDeliveryContent = document.getElementById("bvDeliveryContent");
let bvDeliveryGeneration = 0;
let bvDeliveryPreview = null;
let bvDeliveryBusy = false;
let bvBriefLoadedFor = "";
let bvCoverageLoadedFor = "";
const bvCoveragePanel = document.getElementById("bvCoveragePanel");
const bvCoverageContent = document.getElementById("bvCoverageContent");
const bvPublicStockReportingPanel = document.getElementById("bvPublicStockReportingPanel");
const bvPublicStockReportingContent = document.getElementById("bvPublicStockReportingContent");
let bvTasksLoadedFor = "";
let bvTaskDraftScope = "";
const bvFollowUpPanel = document.getElementById("bvFollowUpPanel");
const bvFollowUpContent = document.getElementById("bvFollowUpContent");
let latestBvManualRun;
const aiUpdateInboxMessage = document.getElementById("aiUpdateInboxMessage");
const checkAiEmailIntakeButton = document.getElementById("checkAiEmailIntakeButton");
const previewAiEmailIntakeButton = document.getElementById("previewAiEmailIntakeButton");
const bvHistoricalPreviewPanel=document.getElementById("bvHistoricalPreviewPanel");
const bvHistoricalFrom=document.getElementById("bvHistoricalFrom");
const bvHistoricalThrough=document.getElementById("bvHistoricalThrough");
const bvHistoricalPreviewButton=document.getElementById("bvHistoricalPreviewButton");
const bvHistoricalPreviewOutput=document.getElementById("bvHistoricalPreviewOutput");
const bvHistoricalAttentionButton=document.getElementById("bvHistoricalAttentionButton");
const bvHistoricalAttentionOutput=document.getElementById("bvHistoricalAttentionOutput");
let bvHistoricalPreviewGeneration=0, bvHistoricalPreviewPending=false;
let bvHistoricalAttentionGeneration=0, bvHistoricalAttentionPending=false;
const aiEmailIntakeResult = document.getElementById("aiEmailIntakeResult");
const aiEmailIntakePreviewResult = document.getElementById("aiEmailIntakePreviewResult");
const aiUpdateInboxList = document.getElementById("aiUpdateInboxList");
const aiUpdateProposalDetail = document.getElementById("aiUpdateProposalDetail");
const openAiUpdateAnalyzerButton = document.getElementById("openAiUpdateAnalyzerButton");
const aiUpdateAnalyzerPanel = document.getElementById("aiUpdateAnalyzerPanel");
const aiUpdateAnalysisForm = document.getElementById("aiUpdateAnalysisForm");
const cancelAiUpdateAnalysisButton = document.getElementById("cancelAiUpdateAnalysisButton");
const runAiUpdateAnalysisButton = document.getElementById("runAiUpdateAnalysisButton");
const aiAnalysisSourceTypeField = document.getElementById("aiAnalysisSourceTypeField");
const aiAnalysisSourceTextField = document.getElementById("aiAnalysisSourceTextField");
const aiAnalysisInvestmentField = document.getElementById("aiAnalysisInvestmentField");
const aiAnalysisEntityField = document.getElementById("aiAnalysisEntityField");
const aiAnalysisPdfFileField = document.getElementById("aiAnalysisPdfFileField");
const aiAnalysisPdfFileName = document.getElementById("aiAnalysisPdfFileName");
const aiAnalysisPdfFileStatus = document.getElementById("aiAnalysisPdfFileStatus");
const aiUpdateAnalysisReview = document.getElementById("aiUpdateAnalysisReview");
const researchDeckFeed = document.getElementById("researchDeckFeed");
const researchNotesFeed = document.getElementById("researchNotesFeed");
const researchDocumentsFeed = document.getElementById("researchDocumentsFeed");
const researchDecisionFeed = document.getElementById("researchDecisionFeed");
const reconciliationList = document.getElementById("reconciliationList");
const workspaceViews = Array.from(document.querySelectorAll(".workspace-view"));
const workspaceMenuLinks = Array.from(document.querySelectorAll(".menu-link[data-view]"));

let currentUser = null;
let manualIntakePolling = false;
let manualIntakeRunning = false;
let allInvestments = [];
let allCompanies = [];
let selectedCompany = "";
let selectedCompanyEntity = "";
let configuredEntities = [];
let companyPerformanceMap = new Map();
let entityPerformanceMap = new Map();
let uploadedDocuments = [];
let allTasks = [];
let allAiUpdateProposals = [];
let aiUpdateProposalCounts = {
  pending: 0,
  approved: 0,
  rejected: 0
};
let aiEmailIntakeConfig = {
  enabled: false,
  configured: false,
  mailboxUser: "",
  folderName: "",
  maxMessagesPerRun: 0,
  houseDomains: []
};
let selectedAiUpdateProposalId = "";
let aiUpdateInboxShowHistory = false;
const dismissingAiUpdateProposalIds = new Set();
let latestAiUpdateAnalysis = null;
let activeWorkspaceView = "home";
let selectedEntity = "";
let selectedXirrAuditEntity = "";
let digestStatus = {
  lastDigestSentAt: "",
  nextDigestDueAt: "",
  openReminderCount: 0
};
let dismissedDataAlerts = {};
let dirtyReconciliationRows = new Set();
let savingAllReconciliation = false;
let latestCompanySummaryContext = null;
let latestAiAnalystResult = null;
let investmentSummaryAiNotes = null;
let latestReportInsight = null;
let aiAnalystWidgetMinimized = false;
let activePortfolioPreset = "";
let activeUpdateRequestInvestment = null;
let investmentsLoaded = false;
let investmentsLoadError = "";
let reportUpdateFilters = {
  type: "",
  period: ""
};
let publicStockFilters = {
  entity: "",
  search: ""
};
let cashFilters = {
  entity: "",
  institution: ""
};
let fixedIncomeFilters = {
  entity: "",
  type: "",
  search: "",
  maturityYear: ""
};
let realEstateFilters = {
  entity: "",
  type: "",
  search: ""
};
let assetViewEntityFilterSource = {
  "public-stocks": "",
  "fixed-income": "",
  cash: "",
  "real-estate": ""
};
let publicStockQuoteRequestKeys = new Set();
let automaticPublicStockRefreshInFlight = false;

const REPORT_UPDATE_TYPES = [
  "Monthly",
  "Quarterly",
  "Annual",
  "Update Request",
  "Capital Call",
  "Legal",
  "Call Notes",
  "Other"
];

const REPORT_SOURCE_TYPES = ["PDF", "Email", "Call", "Manual Note", "Other"];
// Class A common stock only. The issuer reported the NYSE suspension and OTC
// trading in its Nov. 13, 2026 Form 8-K (CIK 1847064). Keep the venue at OTC
// rather than hard-coding a market tier that may change.
const PUBLIC_SQUARE_STOCK_PRESET = Object.freeze({
  company: "PublicSquare",
  entity: "Beaman Ventures",
  assetType: "Public Stock",
  ticker: "PSQH",
  exchange: "OTC",
  currency: "USD",
  stage: "Public Equity",
  status: "Active",
  notes: "PSQ Holdings Class A common stock (PSQH). Confirm the instrument and owning entity before saving; this preset does not cover warrants."
});
const PUBLIC_STOCK_PRESETS = [
  {
    company: "SpaceX",
    entity: "Beaman Ventures",
    assetType: "Public Stock",
    ticker: "SPCX",
    exchange: "NASDAQ",
    currency: "USD",
    stage: "Public Equity",
    status: "Active",
    notes: "SpaceX public stock position."
  },
  PUBLIC_SQUARE_STOCK_PRESET
];
const UPDATE_REQUEST_MATERIALS = [
  "Latest investor update",
  "Updated financials",
  "Current cash balance / runway",
  "Revenue / EBITDA metrics",
  "Pipeline updates",
  "Capital needs",
  "Major risks or changes",
  "Updated cap table"
];
const DEFAULT_BRAND_SUBTITLE = "Family office investment workspace";
const DEFAULT_BRAND_EYEBROW = "BVB";
const DEFAULT_HERO_TITLE = "BVB";
const DASHBOARD_VIEWER_BRAND_SUBTITLE = "Private family office reporting dashboard";
const DEFAULT_HERO_COPY =
  "A cleaner family office dashboard for tracking investments, entity exposure, research, documents, decisions, and follow-on capital from one disciplined source of truth.";
const DASHBOARD_VIEWER_HERO_COPY =
  "Portfolio dashboard for internal family office review.";
const DEFAULT_HERO_THESIS = "Stewarding assets, growing wealth, and pursuing bold ideas.";
const DEFAULT_DASHBOARD_COPY =
  "Track pipeline size, marks, and company activity from the BVB home dashboard.";
const DASHBOARD_VIEWER_DASHBOARD_COPY =
  "Review top-line portfolio activity, capital exposure, and current marks across the family office.";
const DEFAULT_ENTITY_PERFORMANCE_COPY =
  "See committed capital, called capital, marks, and performance by family office entity.";
const DASHBOARD_VIEWER_ENTITY_PERFORMANCE_COPY =
  "Review committed capital, called capital, current marks, and performance by family office entity.";

function normalizeDismissedAlertMap(value) {
  if (!value || typeof value !== "object") {
    return {};
  }

  return Object.entries(value).reduce((entries, [alertKey, dismissedUntil]) => {
    const key = String(alertKey || "").trim();
    const parsed = parseDateValue(dismissedUntil, null);
    if (!key || !parsed) {
      return entries;
    }

    entries[key] = parsed.toISOString();
    return entries;
  }, {});
}

function isAlertDismissed(alertKey) {
  const key = String(alertKey || "").trim();
  if (!key) {
    return false;
  }

  const dismissedUntil = dismissedDataAlerts[key];
  const parsed = parseDateValue(dismissedUntil, null);
  if (!parsed) {
    delete dismissedDataAlerts[key];
    return false;
  }

  if (parsed.getTime() <= Date.now()) {
    delete dismissedDataAlerts[key];
    return false;
  }

  return true;
}

function getDashboardViewerGreeting(user) {
  const email = String((user && user.email) || "").trim().toLowerCase();
  if (!email) {
    return "Welcome";
  }
  if (email === "lee@leebeaman.com") {
    return "Welcome: Lee Beaman";
  }
  const namePart = email.split("@")[0].replace(/[._-]+/g, " ").trim();
  if (!namePart) {
    return "Welcome";
  }
  const titleCaseName = namePart
    .split(/\s+/)
    .map((part) => part.charAt(0).toUpperCase() + part.slice(1))
    .join(" ");
  return `Welcome: ${titleCaseName}`;
}

function getDashboardViewerBrandSubtitle(user) {
  const email = String((user && user.email) || "").trim().toLowerCase();
  if (email === "lee@leebeaman.com") {
    return "Beaman Family Office";
  }
  return DASHBOARD_VIEWER_BRAND_SUBTITLE;
}

function getDashboardViewerHeroThesis(user) {
  const email = String((user && user.email) || "").trim().toLowerCase();
  if (email === "lee@leebeaman.com") {
    return "Welcome: Lee Beaman";
  }
  return getDashboardViewerGreeting(user);
}

function getDashboardViewerHeroCopy(user) {
  const email = String((user && user.email) || "").trim().toLowerCase();
  if (email === "lee@leebeaman.com") {
    return "Private portfolio summary for internal review.";
  }
  return "Private portfolio summary for internal review.";
}

const moneyFieldNames = [
  "amount",
  "officialValue",
  "internalValue",
  "exitValue",
  "followOnCapitalAmount",
  "costBasisPerShare",
  "marketPrice",
  "bondParValue",
  "bondPurchasePrice",
  "bondCostBasis",
  "bondCallPrice",
  "bondCurrentPrice",
  "bondMarketValue",
  "bondAccruedInterest",
  "realEstatePurchasePrice",
  "realEstateCostBasis",
  "realEstateAppraisedValue",
  "realEstateInternalValueOverride",
  "realEstateDebt",
  "realEstateDebtService",
  "realEstateNoi",
  "realEstateRevenue",
  "realEstateSquareFootage",
  "realEstateAcreage",
  "realEstatePropertyTaxes",
  "realEstateInsurance",
  "realEstateOtherExpenses"
];
const moneyFieldDecimalPlaces = {
  shareCount: 6,
  costBasisPerShare: 6,
  marketPrice: 6,
  bondPurchasePrice: 6,
  bondCallPrice: 6,
  bondCurrentPrice: 6
};

const CANONICAL_STATUSES = [
  "New Lead",
  "Under Review",
  "Approved",
  "Funded",
  "Active",
  "Partially Realized",
  "Realized",
  "Written Off",
  "Passed",
  "Closed / Archived"
];

const STATUS_ALIASES = {
  "new lead": "New Lead",
  newlead: "New Lead",
  pipeline: "New Lead",
  "under review": "Under Review",
  underreview: "Under Review",
  approved: "Approved",
  funded: "Funded",
  active: "Active",
  "partially realized": "Partially Realized",
  partiallyrealized: "Partially Realized",
  "partial realized": "Partially Realized",
  realized: "Realized",
  "written off": "Written Off",
  writtenoff: "Written Off",
  passed: "Passed",
  closed: "Closed / Archived",
  archived: "Closed / Archived",
  "closed archived": "Closed / Archived",
  "closed/archived": "Closed / Archived",
  "closed / archived": "Closed / Archived"
};

const ENTITY_ALIASES = {
  "Beaman Ventures": "Beaman Ventures",
  "Lee Beaman": "Lee Beaman",
  "Lee Beaman IRA": "Lee Beaman IRA",
  "Lee Beaman Ira": "Lee Beaman IRA",
  "Lee's IRA": "Lee Beaman IRA",
  "Lees IRA": "Lee Beaman IRA",
  "Lee IRA": "Lee Beaman IRA",
  "Lee Beaman Individual Retirement Account": "Lee Beaman IRA",
  "Kat Trust": "Katherine Trust",
  "Nat Trust": "Natalie Trust",
  "Katherine Trust": "Katherine Trust",
  "Natalie Trust": "Natalie Trust"
};

function companyKey(value) {
  return String(value || "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

function normalizeStatusName(value) {
  const rawStatus = String(value || "").trim();
  if (!rawStatus) {
    return "";
  }

  const normalizedKey = rawStatus
    .toLowerCase()
    .replace(/[-_]+/g, " ")
    .replace(/\s*\/\s*/g, "/")
    .replace(/\s+/g, " ")
    .trim();

  return STATUS_ALIASES[normalizedKey] || STATUS_ALIASES[normalizedKey.replace(/\s+/g, "")] || rawStatus;
}

function statusEquals(left, right) {
  return normalizeStatusName(left) === normalizeStatusName(right);
}

function normalizeEntityName(value) {
  const raw = String(value || "").trim();
  const aliasKey = Object.keys(ENTITY_ALIASES).find(
    (key) => key.toLowerCase() === raw.toLowerCase()
  );
  return ENTITY_ALIASES[raw] || (aliasKey ? ENTITY_ALIASES[aliasKey] : raw);
}

function entityKey(value) {
  return companyKey(normalizeEntityName(value));
}

function companyEntityKey(company, entity) {
  const normalizedCompany = companyKey(company);
  if (!normalizedCompany) {
    return "";
  }

  const normalizedEntity = entityKey(entity);
  return normalizedEntity ? `${normalizedCompany}::${normalizedEntity}` : normalizedCompany;
}

function getInvestmentPositionKey(investment) {
  return companyEntityKey(investment && investment.company, investment && investment.entity);
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function normalizeMoneyString(value, decimalPlaces = 2) {
  const text = String(value || "").trim();
  if (!text) {
    return "";
  }

  const cleaned = text.replace(/[^0-9.]/g, "");
  const [integerPartRaw, decimalPartRaw = ""] = cleaned.split(".");
  const integerPart = integerPartRaw.replace(/^0+(?=\d)/, "") || integerPartRaw || "0";
  const decimalPart = decimalPartRaw.replace(/\./g, "").slice(0, decimalPlaces);
  const withCommas = integerPart.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  return decimalPart ? `${withCommas}.${decimalPart}` : withCommas;
}

function formatPhoneNumber(value) {
  const digits = String(value || "").replace(/\D/g, "").slice(0, 10);
  if (!digits) {
    return "";
  }

  if (digits.length <= 3) {
    return `(${digits}`;
  }

  if (digits.length <= 6) {
    return `(${digits.slice(0, 3)}) ${digits.slice(3)}`;
  }

  return `(${digits.slice(0, 3)}) ${digits.slice(3, 6)}-${digits.slice(6)}`;
}

function formatMoneyField(field) {
  if (!field) {
    return;
  }

  field.value = normalizeMoneyString(field.value, moneyFieldDecimalPlaces[field.name] || 2);
}

function applyFormInputFormatting() {
  moneyFieldNames.forEach((name) => {
    const field = form.elements[name];
    if (field) {
      formatMoneyField(field);
    }
  });

  if (form.elements.contactPhone) {
    form.elements.contactPhone.value = formatPhoneNumber(form.elements.contactPhone.value);
  }
}

async function fetchJson(url, options = {}) {
  const response = await fetch(url, {
    credentials: "include",
    ...options
  });
  let data;
  try { data = await response.json(); }
  catch (cause) {
    const error = new Error("The server returned an unexpected response. Check the operation status before retrying.");
    error.status = response.status;
    throw error;
  }

  if (!response.ok) {
    const error = new Error(data.error || "Request failed");
    error.status = response.status;
    throw error;
  }

  return data;
}

function addListener(element, eventName, handler, options) {
  if (!element) {
    return;
  }

  element.addEventListener(eventName, handler, options);
}

function setSignedInState(user) {
  if (!user || currentUser?.email !== user.email || currentUser?.role !== user.role) {
    if (bvPublicStockReportingPanel) bvPublicStockReportingPanel.open = false;
    if (bvPublicStockReportingContent) bvPublicStockReportingContent.textContent = "";
  }
  if (!user || currentUser?.email !== user.email || currentUser?.role !== user.role) { resetBvServerBrief(); resetBvDelivery(); resetBvHistoricalPreview(); if (bvIntelligenceStatus) bvIntelligenceStatus.textContent = ""; }
  if (!user || currentUser?.email !== user.email) {
    aiUpdateInboxShowHistory = false;
    selectedAiUpdateProposalId = "";
    latestBvManualRun = undefined;
    bvBriefLoadedFor = "";
    bvCoverageLoadedFor = "";
    bvTasksLoadedFor = "";
    if (bvTaskDraftScope) resetTaskForm();
    if (bvFollowUpPanel) bvFollowUpPanel.open = false;
    if (bvFollowUpContent) bvFollowUpContent.textContent = "";
    clearSkippedSourceInspection();
    if (bvCoveragePanel) bvCoveragePanel.open = false;
    if (bvCoverageContent) bvCoverageContent.textContent = "";
    if (bvDailyBriefPanel) bvDailyBriefPanel.open = false;
    if (bvDailyBriefContent) bvDailyBriefContent.textContent = "";
  }
  if (currentUser?.role !== user?.role) {
    bvBriefLoadedFor = "";
    bvCoverageLoadedFor = "";
    latestBvManualRun = undefined;
    if (bvDailyBriefContent) bvDailyBriefContent.textContent = "";
    if (bvCoverageContent) bvCoverageContent.textContent = "";
    bvTasksLoadedFor = "";
    if (bvTaskDraftScope) resetTaskForm();
    if (bvFollowUpContent) bvFollowUpContent.textContent = "";
  }
  if (user?.role !== "master-editor") clearSkippedSourceInspection();
  currentUser = user;
  syncBvHistoricalPreviewControls();
  const isSignedIn = Boolean(user);
  const dashboardViewer = Boolean(user && user.role === "dashboard-viewer");
  const roleLabel = user && (user.roleLabel || getRoleLabel(user.role));

  loginPanel.classList.toggle("hidden", isSignedIn);
  appPanel.classList.toggle("hidden", !isSignedIn);
  logoutButton.classList.toggle("hidden", !isSignedIn);
  authStatus.textContent = isSignedIn
    ? dashboardViewer
      ? getDashboardViewerGreeting(user)
      : `Signed in as ${user.email}${roleLabel ? ` • Role: ${roleLabel}` : ""}`
    : "Please sign in to view updates";
  brandSubtitle.textContent = dashboardViewer
    ? getDashboardViewerBrandSubtitle(user)
    : DEFAULT_BRAND_SUBTITLE;
  if (brandLockupEyebrow) {
    brandLockupEyebrow.textContent = dashboardViewer ? "" : DEFAULT_BRAND_EYEBROW;
  }
  const heroToplineEyebrow = heroTopline ? heroTopline.querySelector(".eyebrow") : null;
  if (heroToplineEyebrow) {
    heroToplineEyebrow.textContent = dashboardViewer ? "" : DEFAULT_BRAND_EYEBROW;
  }
  if (heroTitle) {
    heroTitle.textContent = dashboardViewer ? "" : DEFAULT_HERO_TITLE;
  }
  heroThesis.textContent = dashboardViewer
    ? getDashboardViewerHeroThesis(user)
    : DEFAULT_HERO_THESIS;
  heroCopy.textContent = dashboardViewer ? getDashboardViewerHeroCopy(user) : DEFAULT_HERO_COPY;

  workspaceMenuLinks.forEach((link) => {
    const viewName = link.dataset.view || "";
    link.classList.toggle("hidden", isSignedIn && !canAccessWorkspaceView(viewName));
  });

  if (isSignedIn) {
    if (!canAccessWorkspaceView(activeWorkspaceView)) {
      activeWorkspaceView = "home";
    }
    showWorkspaceView(activeWorkspaceView);
    syncAiAnalystWidgetAvailability();
  } else {
    setAiAnalystWidgetOpen(false);
  }
}

function showWorkspaceView(viewName) {
  const requestedView = viewName || "home";
  activeWorkspaceView = canAccessWorkspaceView(requestedView) ? requestedView : "home";

  workspaceViews.forEach((section) => {
    const matchesView = section.dataset.view === activeWorkspaceView;
    if (section.id === "companyPanel" && activeWorkspaceView === "portfolio") {
      if (!selectedCompany) {
        section.classList.add("hidden");
        return;
      }
    }
    if (section.id === "entityDetailSection" && activeWorkspaceView === "entity") {
      if (!selectedEntity) {
        section.classList.add("hidden");
        return;
      }
    }
    section.classList.toggle("hidden", !matchesView);
  });

  workspaceMenuLinks.forEach((link) => {
    link.classList.toggle("is-active", link.dataset.view === activeWorkspaceView);
  });

  maybeAutoRefreshPublicStockPrices();
}

function setAssetViewEntityFilter(viewName, entity, source = "manual") {
  const normalizedEntity = normalizeEntityName(entity);
  if (viewName === "public-stocks") {
    publicStockFilters.entity = normalizedEntity;
    assetViewEntityFilterSource["public-stocks"] = normalizedEntity ? source : "";
    renderPublicStocks();
    return;
  }
  if (viewName === "fixed-income") {
    fixedIncomeFilters.entity = normalizedEntity;
    assetViewEntityFilterSource["fixed-income"] = normalizedEntity ? source : "";
    renderFixedIncome();
    return;
  }
  if (viewName === "cash") {
    cashFilters.entity = normalizedEntity;
    assetViewEntityFilterSource.cash = normalizedEntity ? source : "";
    renderCash();
    return;
  }
  if (viewName === "real-estate") {
    realEstateFilters.entity = normalizedEntity;
    assetViewEntityFilterSource["real-estate"] = normalizedEntity ? source : "";
    renderRealEstate();
  }
}

function openAssetViewForEntity(viewName, entity) {
  setAssetViewEntityFilter(viewName, entity, "entity-card");
  showWorkspaceView(viewName);
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function resetEntityCardFilterForMenuView(viewName) {
  if (!assetViewEntityFilterSource[viewName] || assetViewEntityFilterSource[viewName] !== "entity-card") {
    return;
  }
  setAssetViewEntityFilter(viewName, "", "");
}

function maybeAutoRefreshPublicStockPrices() {
  if (activeWorkspaceView !== "public-stocks" || !investmentsLoaded || !canEditWorkspace()) {
    return;
  }
  refreshPublicStockPrices({ automatic: true });
}

function canEditWorkspace() {
  return !currentUser || !["viewer", "dashboard-viewer"].includes(currentUser.role);
}

function isMasterEditor() {
  return Boolean(currentUser && currentUser.role === "master-editor");
}

function isDashboardViewer() {
  return Boolean(currentUser && currentUser.role === "dashboard-viewer");
}

function getRoleLabel(role) {
  if (role === "master-editor") {
    return "Master Editor";
  }
  if (role === "dashboard-viewer") {
    return "Lee Dashboard";
  }
  return "Editor";
}

function canAccessWorkspaceView(viewName) {
  if (!isDashboardViewer()) {
    return true;
  }

  return viewName === "home";
}

function canOpenCompanyDetails() {
  return !isDashboardViewer();
}

function canUseAiAnalyst() {
  return Boolean(currentUser) && !isDashboardViewer();
}

function setAiAnalystWidgetMinimized(minimized) {
  aiAnalystWidgetMinimized = Boolean(minimized);
  if (!aiAnalystSection) {
    return;
  }

  aiAnalystSection.classList.toggle("ai-analyst-widget-panel-minimized", aiAnalystWidgetMinimized);
  if (aiAnalystWidgetMinimizeButton) {
    aiAnalystWidgetMinimizeButton.textContent = aiAnalystWidgetMinimized ? "Expand" : "Minimize";
    aiAnalystWidgetMinimizeButton.setAttribute(
      "aria-label",
      aiAnalystWidgetMinimized ? "Expand AI Analyst" : "Minimize AI Analyst"
    );
  }
}

function setAiAnalystWidgetOpen(isOpen, options = {}) {
  const shouldOpen = Boolean(isOpen) && canUseAiAnalyst();

  if (aiAnalystWidgetToggleButton) {
    aiAnalystWidgetToggleButton.classList.toggle("hidden", !canUseAiAnalyst());
    aiAnalystWidgetToggleButton.classList.toggle("is-open", shouldOpen);
    aiAnalystWidgetToggleButton.setAttribute("aria-expanded", shouldOpen ? "true" : "false");
  }

  if (!aiAnalystSection) {
    return;
  }

  aiAnalystSection.classList.toggle("hidden", !shouldOpen);
  aiAnalystSection.setAttribute("aria-hidden", shouldOpen ? "false" : "true");

  if (shouldOpen) {
    setAiAnalystWidgetMinimized(false);
    if (options.focusInput && aiAnalystPromptField) {
      aiAnalystPromptField.focus();
    }
  }
}

function syncAiAnalystWidgetAvailability() {
  if (!canUseAiAnalyst()) {
    setAiAnalystWidgetOpen(false);
    return;
  }

  if (aiAnalystWidgetToggleButton) {
    aiAnalystWidgetToggleButton.classList.remove("hidden");
  }
}

function clearAiAnalystState(resetFields = false) {
  latestAiAnalystResult = null;
  if (aiAnalystResponseCard) {
    aiAnalystResponseCard.classList.add("hidden");
  }
  if (aiAnalystContextLabel) {
    aiAnalystContextLabel.textContent = "Portfolio-wide analysis";
  }
  if (aiAnalystResponseBody) {
    aiAnalystResponseBody.textContent = "";
  }
  if (aiAnalystMessage) {
    aiAnalystMessage.textContent = "";
  }
  if (useAiAnalystInSummaryButton) {
    useAiAnalystInSummaryButton.classList.add("hidden");
  }
  if (resetFields) {
    if (aiAnalystCompanyField) {
      aiAnalystCompanyField.value = "";
    }
    if (aiAnalystEntityField) {
      aiAnalystEntityField.value = "";
    }
    if (aiAnalystPromptField) {
      aiAnalystPromptField.value = "";
    }
  }
}

function renderAiAnalystResponse(result) {
  latestAiAnalystResult = result || null;
  if (!result) {
    clearAiAnalystState();
    return;
  }

  if (aiAnalystContextLabel) {
    aiAnalystContextLabel.textContent = result.contextLabel || "Portfolio-wide analysis";
  }
  if (aiAnalystResponseBody) {
    aiAnalystResponseBody.textContent = result.answer || "";
  }
  if (aiAnalystResponseCard) {
    aiAnalystResponseCard.classList.remove("hidden");
  }
  if (useAiAnalystInSummaryButton) {
    useAiAnalystInSummaryButton.classList.toggle("hidden", !(result.company || selectedCompany));
  }
}

function applyAiAnalystTemplate(template) {
  if (!aiAnalystPromptField) {
    return;
  }

  const company = String(
    (aiAnalystCompanyField && aiAnalystCompanyField.value) || selectedCompany || "this investment"
  ).trim();
  const prompt = String(template || "")
    .replace(/\{\{company\}\}/g, company || "this investment")
    .trim();
  aiAnalystPromptField.value = prompt;
  aiAnalystPromptField.focus();
}

function openAiAnalystForSelectedCompany() {
  if (!aiAnalystSection || !canUseAiAnalyst()) {
    return;
  }

  if (selectedCompany && aiAnalystCompanyField) {
    aiAnalystCompanyField.value = selectedCompany;
  }
  if (selectedCompanyEntity && aiAnalystEntityField) {
    aiAnalystEntityField.value = normalizeEntityName(selectedCompanyEntity);
  }
  if (selectedCompany && aiAnalystPromptField && !aiAnalystPromptField.value.trim()) {
    aiAnalystPromptField.value = `Summarize ${selectedCompany} for Lee. Include the main risks, what is missing, and recommended next steps.`;
  }

  setAiAnalystWidgetOpen(true, { focusInput: !selectedCompany });
}

function closeReportInsightPanel() {
  latestReportInsight = null;
  if (reportUpdateInsightPanel) {
    reportUpdateInsightPanel.classList.add("hidden");
  }
  if (reportUpdateInsightBody) {
    reportUpdateInsightBody.innerHTML = "";
  }
}

function renderReportInsight(title, body, company = selectedCompany, entity = selectedCompanyEntity) {
  latestReportInsight = {
    title: String(title || "").trim(),
    body: String(body || "").trim(),
    company: String(company || "").trim(),
    entity: String(entity || "").trim()
  };

  if (reportUpdateInsightTitle) {
    reportUpdateInsightTitle.textContent = latestReportInsight.title || "Lee-ready output";
  }
  if (reportUpdateInsightBody) {
    reportUpdateInsightBody.innerHTML = `
      <article class="timeline-card timeline-card-compact">
        <pre class="report-insight-text">${escapeHtml(latestReportInsight.body || "Not Available")}</pre>
      </article>
    `;
  }
  if (reportUpdateInsightPanel) {
    reportUpdateInsightPanel.classList.remove("hidden");
    reportUpdateInsightPanel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }
}

function buildInvestmentPatchPayload(investment, overrides = {}) {
  if (!investment) {
    return null;
  }

  return {
    company: investment.company,
    investmentAliases: investment.investmentAliases,
    entity: investment.entity,
    assetType: investment.assetType,
    ticker: investment.ticker,
    exchange: investment.exchange,
    shareCount: investment.shareCount,
    costBasisPerShare: investment.costBasisPerShare,
    marketPrice: investment.marketPrice,
    marketPriceDate: investment.marketPriceDate,
    marketValue: investment.marketValue,
    amount: investment.amount,
    currency: investment.currency,
    stage: investment.stage,
    status: normalizeStatusName(investment.status) || investment.status,
    owner: investment.owner,
    nextStep: investment.nextStep,
    nextStepDueDate: investment.nextStepDueDate,
    notes: investment.notes,
    deckSummary: investment.deckSummary,
    capitalActivity: normalizeCapitalActivityRows(investment.capitalActivity),
    valuationDate: investment.valuationDate,
    officialValue: investment.officialValue,
    internalValue: investment.internalValue,
    exitValue: investment.exitValue,
    ownershipPercent: investment.ownershipPercent,
    entityOwnershipPercent: investment.entityOwnershipPercent,
    ownershipNotes: investment.ownershipNotes,
    followOnCapitalAmount: investment.followOnCapitalAmount,
    followOnCapitalStatus: investment.followOnCapitalStatus,
    followOnCapitalNotes: investment.followOnCapitalNotes,
    contactName: investment.contactName,
    contactPosition: investment.contactPosition,
    contactEmail: investment.contactEmail,
    contactPhone: investment.contactPhone,
    reportingCadence: investment.reportingCadence,
    updateRequestStatus: investment.updateRequestStatus,
    lastUpdateRequestSentAt: investment.lastUpdateRequestSentAt,
    lastUpdateRequestSubject: investment.lastUpdateRequestSubject,
    lastUpdateRequestContact: investment.lastUpdateRequestContact,
    documentLinks: investment.documentLinks,
    documents: Array.isArray(investment.documents) ? investment.documents : [],
    decisionDate: investment.decisionDate,
    decisionType: investment.decisionType,
    decisionSummary: investment.decisionSummary,
    recipients: Array.isArray(investment.recipients) ? investment.recipients : [],
    reportUpdates: normalizeReportUpdateRows(investment.reportUpdates),
    ...overrides
  };
}

function getLatestCompanyInvestment() {
  const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
  if (companyRecord && companyRecord.latest) {
    return companyRecord.latest;
  }

  return allInvestments.find(
    (investment) =>
      companyKey(investment.company) === companyKey(selectedCompany) &&
      normalizeEntityName(investment.entity) === normalizeEntityName(selectedCompanyEntity)
  );
}

function buildUpdateRequestDraft(investment, materials = []) {
  const companyName = investment && investment.company ? investment.company : "the company";
  const contactName = investment && investment.contactName ? investment.contactName : "there";
  const subject = `Request for Latest Update – ${companyName}`;
  const materialsLine = materials.length
    ? `\n\nSpecifically, it would be helpful to include: ${materials.join(", ")}.`
    : "";
  const body = [
    `Hi ${contactName},`,
    "",
    `I hope you’re doing well. I’m working through our investment updates and wanted to see if you could send over the latest update for ${companyName} when you have a chance.`,
    "",
    `If available, it would be helpful to include any recent investor materials, updated financials, current cash/runway, revenue or operating metrics, major developments, and any expected capital needs or key risks we should be aware of.${materialsLine}`,
    "",
    "Thanks,",
    "Tyler"
  ].join("\n");

  return { subject, body };
}

function getSelectedUpdateRequestMaterials() {
  return Array.from(
    updateRequestMaterialsList
      ? updateRequestMaterialsList.querySelectorAll("input[type='checkbox']:checked")
      : []
  ).map((input) => input.value);
}

function refreshUpdateRequestBody() {
  if (!activeUpdateRequestInvestment || !updateRequestBodyField) {
    return;
  }

  const draft = buildUpdateRequestDraft(
    activeUpdateRequestInvestment,
    getSelectedUpdateRequestMaterials()
  );
  updateRequestBodyField.value = draft.body;
}

function openUpdateRequestModal() {
  const investment = getLatestCompanyInvestment();
  activeUpdateRequestInvestment = investment || null;
  if (!investment) {
    if (reportUpdateMessage) {
      reportUpdateMessage.textContent = "Open an investment detail page first.";
    }
    return;
  }

  if (!investment.contactEmail) {
    if (reportUpdateMessage) {
      reportUpdateMessage.textContent = "Add a primary contact email before requesting an update.";
    }
    return;
  }

  const defaultMaterials = [
    "Latest investor update",
    "Updated financials",
    "Current cash balance / runway",
    "Revenue / EBITDA metrics",
    "Capital needs",
    "Major risks or changes"
  ];
  const draft = buildUpdateRequestDraft(investment, defaultMaterials);

  if (updateRequestRecipientField) {
    updateRequestRecipientField.value = investment.contactEmail || "";
  }
  if (updateRequestSubjectField) {
    updateRequestSubjectField.value = draft.subject;
  }
  if (updateRequestBodyField) {
    updateRequestBodyField.value = draft.body;
  }
  if (updateRequestMaterialsList) {
    updateRequestMaterialsList.innerHTML = UPDATE_REQUEST_MATERIALS.map(
      (material) => `
        <label class="checkbox-row">
          <input type="checkbox" value="${escapeHtml(material)}"${defaultMaterials.includes(material) ? " checked" : ""} />
          <span>${escapeHtml(material)}</span>
        </label>
      `
    ).join("");
  }
  if (updateRequestMessage) {
    updateRequestMessage.textContent = "";
  }
  if (updateRequestModal) {
    updateRequestModal.classList.remove("hidden");
  }
}

function closeUpdateRequestModal() {
  activeUpdateRequestInvestment = null;
  if (updateRequestModal) {
    updateRequestModal.classList.add("hidden");
  }
  if (updateRequestForm) {
    updateRequestForm.reset();
  }
  if (updateRequestMaterialsList) {
    updateRequestMaterialsList.innerHTML = "";
  }
}

async function saveCompanyReportUpdates(reportUpdates, successMessage = "Report update saved.") {
  const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
  const latest = companyRecord && companyRecord.latest ? companyRecord.latest : null;
  if (!latest) {
    throw new Error("Open an investment record first.");
  }

  const payload = buildInvestmentPatchPayload(latest, {
    reportUpdates: normalizeReportUpdateRows(reportUpdates)
  });

  await fetchJson(`/api/investments/${latest.id}`, {
    method: "PATCH",
    headers: {
      "Content-Type": "application/json"
    },
    body: JSON.stringify(payload)
  });

  if (reportUpdateMessage) {
    reportUpdateMessage.textContent = successMessage;
  }
  await loadUpdates();
}

function buildReportAnalystPrompt(mode, rows, companyRecord) {
  const companyName = (companyRecord && companyRecord.latest && companyRecord.latest.company) || selectedCompany || "this investment";
  const baseInstruction =
    mode === "compare"
      ? `Compare the two most recent updates for ${companyName}.`
      : mode === "lee-single"
        ? `Create a Lee-ready internal summary for one update on ${companyName}.`
        : mode === "history-summary"
          ? `Create an investment history summary for ${companyName} using all provided updates over time.`
        : mode === "lee-all"
          ? `Create a Lee-ready internal summary using all provided updates for ${companyName}.`
          : `Summarize the provided update for ${companyName}.`;

  const rowsText = normalizeReportUpdateRows(rows)
    .map(
      (row, index) => [
        `Update ${index + 1}:`,
        `Date received: ${row.date || "Not Available"}`,
        `Report period: ${row.reportPeriod || "Not Available"}`,
        `Update type: ${row.type || "Not Available"}`,
        `Source type: ${row.sourceType || "Not Available"}`,
        `Title: ${row.title || "Not Available"}`,
        `Original notes: ${row.originalNotes || "Not Available"}`,
        `AI summary: ${row.aiSummary || "Not Available"}`,
        `Key wins: ${row.keyWins || "Not Available"}`,
        `Key risks: ${row.keyRisks || "Not Available"}`,
        `Key metrics: ${row.keyMetrics || "Not Available"}`,
        ...row.aiMetrics.map((metric) =>
          `${metric.label}: ${formatReportMetricValue(metric.value, metric.unit)}; ${metric.period || "period unspecified"}; ${metric.role}; evidence: ${metric.sourceEvidence}`
        ),
        `Action items: ${row.actionItems || "Not Available"}`,
        `Attachment: ${row.attachmentLink || "Not Available"}`
      ].join("\n")
    )
    .join("\n\n");

  const endingInstruction =
    mode === "compare"
      ? "Focus on what changed, new risks, what improved, what worsened, and what needs follow-up."
      : mode === "history-summary"
        ? "Use these exact sections: Original Thesis, Key Developments Over Time, Current Status, Major Risks, Changes Since Investment, Recommended Next Step. Be concise, internal-ready, and do not make up facts. If information is missing, say what is missing."
      : mode.startsWith("lee")
        ? "Use short internal-ready sections: Executive Summary, What Changed, Risks, Key Metrics, Next Steps, Verification Note."
        : "Summarize the key wins, risks, metrics, and follow-ups.";

  return [baseInstruction, "", rowsText, "", endingInstruction].join("\n");
}

async function runReportAnalystPrompt(mode, rows, companyRecord, options = {}) {
  const prompt = buildReportAnalystPrompt(mode, rows, companyRecord);
  const company =
    (companyRecord && companyRecord.latest && companyRecord.latest.company) || selectedCompany || "";
  const entity =
    normalizeEntityName(
      (companyRecord && companyRecord.latest && companyRecord.latest.entity) || selectedCompanyEntity || ""
    ) || "";

  if (reportUpdateMessage) {
    reportUpdateMessage.textContent = options.loadingMessage || "AI Analyst is reviewing the update...";
  }

  const result = await fetchJson("/api/ai-agent", {
    method: "POST",
    headers: {
      "Content-Type": "application/json"
    },
    body: JSON.stringify({
      question: prompt,
      company,
      entity
    })
  });

  return {
    answer: String((result && result.answer) || "").trim(),
    company: company || String((result && result.company) || "").trim(),
    entity: entity || normalizeEntityName(String((result && result.entity) || "").trim())
  };
}

function selectedDeckFile() {
  return deckFile.files && deckFile.files[0] ? deckFile.files[0] : null;
}

function updateDeckFileLabel(file) {
  deckFileName.textContent = file
    ? `Selected: ${file.name}`
    : "No file selected yet";
}

function updateReportUpdateFileLabel(file) {
  if (!reportUpdateFileName) {
    return;
  }

  reportUpdateFileName.textContent = file
    ? `Selected: ${file.name}`
    : "PDF or text files can fill the summary fields below.";
}

function normalizeCapitalActivityRows(rows) {
  return (Array.isArray(rows) ? rows : [])
    .map((row) => ({
      date: String((row && row.date) || "").trim(),
      type: String((row && row.type) || "").trim(),
      amount: String((row && row.amount) || "").trim(),
      notes: String((row && row.notes) || "").trim(),
      legacyFallback: Boolean(row && row.legacyFallback)
    }))
    .filter(
      (row) => row.date || row.type || row.amount || row.notes || row.legacyFallback
    );
}

function normalizeReportUpdateRows(rows) {
  return (Array.isArray(rows) ? rows : [])
    .map((row) => ({
      date: String((row && row.date) || "").trim(),
      reportPeriod: String((row && row.reportPeriod) || "").trim(),
      type: String((row && row.type) || "").trim(),
      sourceType: String((row && row.sourceType) || "").trim(),
      title: String((row && row.title) || "").trim(),
      summary: String(row?.summary || "").trim(),
      originalNotes: String((row && row.originalNotes) || "").trim(),
      aiSummary: String((row && row.aiSummary) || "").trim(),
      keyWins: String((row && row.keyWins) || "").trim(),
      keyRisks: String((row && row.keyRisks) || "").trim(),
      keyMetrics: String((row && row.keyMetrics) || "").trim(),
      actionItems: String((row && row.actionItems) || "").trim(),
      attachmentLink: String((row && row.attachmentLink) || "").trim(),
      contactEmailed: String((row && row.contactEmailed) || "").trim(),
      subjectLine: String((row && row.subjectLine) || "").trim(),
      responseStatus: String((row && row.responseStatus) || "").trim(),
      materialsRequested: Array.isArray(row && row.materialsRequested)
        ? row.materialsRequested.map((item) => String(item).trim()).filter(Boolean)
        : [],
      sourceUpdateId: String((row && row.sourceUpdateId) || "").trim(),
      aiProposalId: String((row && row.aiProposalId) || "").trim(),
      aiApprovedBy: String((row && row.aiApprovedBy) || "").trim(),
      aiApprovedAt: String((row && row.aiApprovedAt) || "").trim(),
      aiSourceFilename: String((row && row.aiSourceFilename) || "").trim(),
      aiSourceIdentifier: String((row && row.aiSourceIdentifier) || "").trim(),
      aiSourceDate: String(row?.aiSourceDate || "").trim(),
      aiSourceSentAt: String(row?.aiSourceSentAt || "").trim(),
      aiSourceText: String(row?.aiSourceText || ""),
      aiSourceTextIsExcerpt: Boolean(row?.aiSourceTextIsExcerpt),
      aiSourceUrl: getAiUpdateSafety().reportSourceUrl(row?.aiSourceUrl),
      aiSourceMaterials: Array.isArray(row?.aiSourceMaterials) ? row.aiSourceMaterials : [],
      aiMetrics: Array.isArray(row?.aiMetrics) ? row.aiMetrics : [],
      expectedMoic: Number.isFinite(row?.expectedMoic) ? row.expectedMoic : null,
      expectedMoicBasis: String(row?.expectedMoicBasis || "").trim(),
      aiMaterialDevelopments: Array.isArray(row && row.aiMaterialDevelopments)
        ? row.aiMaterialDevelopments.map((item) => ({
            category: String((item && item.category) || "").trim(),
            summary: String((item && item.summary) || "").trim(),
            sourceEvidence: String((item && item.sourceEvidence) || "").trim(),
            sourcePage: String((item && item.sourcePage) || "").trim(),
            confidence: Number((item && item.confidence) || 0) || 0,
            riskLevel: String((item && item.riskLevel) || "").trim(),
            importance: String((item && item.importance) || "").trim(),
            evidenceStatus: String((item && item.evidenceStatus) || "").trim(),
            verification: item && item.verification && typeof item.verification === "object"
              ? item.verification
              : {}
          })).filter((item) => item.summary || item.sourceEvidence)
        : []
    }))
    .filter((row) =>
      Object.values(row).some((value) =>
        Array.isArray(value) ? value.length > 0 : Boolean(value)
      )
    );
}

function formatDisplayDateOrText(value) {
  const text = String(value || "").trim();
  if (!text) {
    return "Not Available";
  }

  return formatDisplayDate(text);
}

function getReportUpdateFilters() {
  return {
    type: String((reportUpdateTypeFilter && reportUpdateTypeFilter.value) || "").trim(),
    period: String((reportUpdatePeriodFilter && reportUpdatePeriodFilter.value) || "").trim()
  };
}

function resetReportUpdateComposer() {
  if (!reportUpdateComposer) {
    return;
  }

  reportUpdateDateField.value = "";
  reportUpdatePeriodField.value = "";
  reportUpdateTypeField.value = "Monthly";
  reportUpdateSourceTypeField.value = "PDF";
  reportUpdateTitleField.value = "";
  reportUpdateOriginalNotesField.value = "";
  reportUpdateAiSummaryField.value = "";
  reportUpdateKeyMetricsField.value = "";
  reportUpdateKeyWinsField.value = "";
  reportUpdateKeyRisksField.value = "";
  reportUpdateActionItemsField.value = "";
  reportUpdateAttachmentField.value = "";
  updateReportUpdateFileLabel(null);
  if (reportUpdateFileInput) {
    reportUpdateFileInput.value = "";
  }
  reportUpdateMessage.textContent = "";
  reportUpdateComposer.classList.add("hidden");
}

function openReportUpdateComposer() {
  if (!reportUpdateComposer) {
    return;
  }

  reportUpdateComposer.classList.remove("hidden");
  reportUpdateDateField.value = new Date().toISOString().slice(0, 10);
  reportUpdateTitleField.focus();
}

function getReportUpdateFileSourceType(file) {
  const name = String((file && file.name) || "").toLowerCase();
  if (name.endsWith(".pdf")) {
    return "PDF";
  }
  if (name.endsWith(".txt") || name.endsWith(".md")) {
    return "Manual Note";
  }
  return "Other";
}

function stripFileExtension(filename) {
  return String(filename || "").replace(/\.[^.]+$/, "");
}

function formatReportSummaryError(error) {
  const message = String((error && error.message) || "Report file summarization failed.");
  try {
    const parsed = JSON.parse(message.replace(/^AI Analyst failed:\s*/i, ""));
    return parsed.error && parsed.error.message
      ? `AI Analyst failed: ${parsed.error.message}`
      : message;
  } catch (_) {
    return message;
  }
}

function applyReportUpdateSummary(summary, file) {
  const clean = summary && typeof summary === "object" ? summary : {};
  if (reportUpdateAiSummaryField) {
    reportUpdateAiSummaryField.value = String(clean.aiSummary || "").trim();
  }
  if (reportUpdateKeyMetricsField) {
    reportUpdateKeyMetricsField.value = String(clean.keyMetrics || "").trim();
  }
  if (reportUpdateKeyWinsField) {
    reportUpdateKeyWinsField.value = String(clean.keyWins || "").trim();
  }
  if (reportUpdateKeyRisksField) {
    reportUpdateKeyRisksField.value = String(clean.keyRisks || "").trim();
  }
  if (reportUpdateActionItemsField) {
    reportUpdateActionItemsField.value = String(clean.actionItems || "").trim();
  }
  if (reportUpdateOriginalNotesField && clean.originalNotes) {
    reportUpdateOriginalNotesField.value = String(clean.originalNotes || "").trim();
  }
  if (reportUpdateTitleField && !String(reportUpdateTitleField.value || "").trim()) {
    reportUpdateTitleField.value = String(clean.title || stripFileExtension(file && file.name)).trim();
  }
  if (reportUpdateAttachmentField && file) {
    reportUpdateAttachmentField.value = file.name;
  }
  if (reportUpdateSourceTypeField && file) {
    reportUpdateSourceTypeField.value = getReportUpdateFileSourceType(file);
  }
}

async function summarizeReportUpdateFile(file) {
  if (!file) {
    return;
  }

  const lowerName = String(file.name || "").toLowerCase();
  if (!lowerName.match(/\.(pdf|txt|md)$/)) {
    if (reportUpdateMessage) {
      reportUpdateMessage.textContent = "Upload a PDF or text file for report summarization.";
    }
    return;
  }

  updateReportUpdateFileLabel(file);
  if (reportUpdateMessage) {
    reportUpdateMessage.textContent = `Summarizing ${file.name} into update fields...`;
  }

  if (summarizeReportUpdateDraftButton) {
    summarizeReportUpdateDraftButton.disabled = true;
  }

  try {
    const fileData = await readFileAsBase64(file);
    const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
    const latest = companyRecord && companyRecord.latest ? companyRecord.latest : {};
    const result = await fetchJson("/api/summarize-report-file", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        filename: file.name,
        fileData,
        company: latest.company || selectedCompany || "",
        entity: normalizeEntityName(latest.entity || selectedCompanyEntity || ""),
        reportPeriod: String(reportUpdatePeriodField.value || "").trim(),
        updateType: String(reportUpdateTypeField.value || "").trim()
      })
    });

    applyReportUpdateSummary(result.summary, file);
    if (reportUpdateMessage) {
      reportUpdateMessage.textContent = "File summarized into the update fields.";
    }
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Your session expired. Please sign in again.";
      }
      return;
    }

    if (reportUpdateMessage) {
      reportUpdateMessage.textContent = formatReportSummaryError(error);
    }
  } finally {
    if (summarizeReportUpdateDraftButton) {
      summarizeReportUpdateDraftButton.disabled = false;
    }
  }
}

function collectReportUpdateFormData() {
  return {
    date: String(reportUpdateDateField.value || "").trim(),
    reportPeriod: String(reportUpdatePeriodField.value || "").trim(),
    type: String(reportUpdateTypeField.value || "").trim(),
    sourceType: String(reportUpdateSourceTypeField.value || "").trim(),
    title: String(reportUpdateTitleField.value || "").trim(),
    originalNotes: String(reportUpdateOriginalNotesField.value || "").trim(),
    aiSummary: String(reportUpdateAiSummaryField.value || "").trim(),
    keyMetrics: String(reportUpdateKeyMetricsField.value || "").trim(),
    keyWins: String(reportUpdateKeyWinsField.value || "").trim(),
    keyRisks: String(reportUpdateKeyRisksField.value || "").trim(),
    actionItems: String(reportUpdateActionItemsField.value || "").trim(),
    attachmentLink: String(reportUpdateAttachmentField.value || "").trim()
  };
}

function buildReportUpdateField(label, value) {
  const text = String(value || "").trim();
  if (!text) {
    return "";
  }

  return `
    <div class="report-update-detail">
      <p class="dashboard-label">${escapeHtml(label)}</p>
      <p class="highlight-value">${escapeHtml(text)}</p>
    </div>
  `;
}

function renderReportUpdateFilters(rows) {
  const normalizedRows = normalizeReportUpdateRows(rows);
  const periods = Array.from(
    new Set(normalizedRows.map((row) => row.reportPeriod).filter(Boolean))
  ).sort((left, right) => right.localeCompare(left));
  const types = Array.from(new Set(normalizedRows.map((row) => row.type).filter(Boolean)));

  if (reportUpdateTypeFilter) {
    reportUpdateTypeFilter.innerHTML = [
      '<option value="">All update types</option>',
      ...REPORT_UPDATE_TYPES.filter((type) => types.includes(type)).map(
        (type) =>
          `<option value="${escapeHtml(type)}"${reportUpdateFilters.type === type ? " selected" : ""}>${escapeHtml(type)}</option>`
      ),
      ...types
        .filter((type) => !REPORT_UPDATE_TYPES.includes(type))
        .map(
          (type) =>
            `<option value="${escapeHtml(type)}"${reportUpdateFilters.type === type ? " selected" : ""}>${escapeHtml(type)}</option>`
        )
    ].join("");
  }

  if (reportUpdatePeriodFilter) {
    reportUpdatePeriodFilter.innerHTML = [
      '<option value="">All periods</option>',
      ...periods.map(
        (period) =>
          `<option value="${escapeHtml(period)}"${reportUpdateFilters.period === period ? " selected" : ""}>${escapeHtml(period)}</option>`
      )
    ].join("");
  }
}

function formatReportMetricValue(value, unit) {
  return getAiUpdateSafety().formatReportedMetricValue(value, unit);
}

function renderApprovedReportMetrics(row) {
  if (!row.aiMetrics.length) return "";
  return `
    <div class="update-subsection">
      <h4>Reported metrics and comparisons</h4>
      <div class="report-metrics-scroll">
        <table class="report-metrics-table">
          <thead><tr><th scope="col">Metric</th><th scope="col">Previous</th><th scope="col">Reported</th><th scope="col">Change</th><th scope="col">Source evidence</th></tr></thead>
          <tbody>${row.aiMetrics.map((metric) => `
            <tr>
              <th scope="row">${escapeHtml(metric.label)}
                <small>${escapeHtml([metric.period, metric.role === "prior" ? "Prior observation" : metric.factType].filter(Boolean).join(" · "))}</small>
              </th>
              <td>${escapeHtml(formatReportMetricValue(metric.previousValue, metric.previousUnit))}
                ${metric.previousReportDate ? `<small>${escapeHtml(formatDisplayDate(metric.previousReportDate))}</small>` : ""}
              </td>
              <td>${escapeHtml(formatReportMetricValue(metric.value, metric.unit))}</td>
              <td>${Number.isFinite(metric.changePercent) ? escapeHtml(`${metric.changePercent > 0 ? "+" : ""}${metric.changePercent}%`) : "—"}</td>
              <td>${escapeHtml(metric.sourceEvidence || "")}${metric.sourcePage ? `<small>Page ${escapeHtml(metric.sourcePage)}</small>` : ""}
                ${metric.previousEvidence && metric.previousEvidence !== metric.sourceEvidence
                  ? `<small>Previous evidence · ${escapeHtml(metric.previousEvidence)}</small>` : ""}</td>
            </tr>
          `).join("")}</tbody>
        </table>
      </div>
      ${Number.isFinite(row.expectedMoic)
        ? buildReportUpdateField("Expected MOIC", [formatTurns(row.expectedMoic), row.expectedMoicBasis].filter(Boolean).join(" · ")) : ""}
    </div>`;
}

function renderApprovedReportSources(row) {
  const safeSourceUrl = getAiUpdateSafety().reportSourceUrl;
  const sources = row.aiSourceMaterials.length
    ? row.aiSourceMaterials : row.attachmentLink ? [{ name: "Original attachment", url: row.attachmentLink }] : [];
  const links = sources.filter(Boolean).map((source) => {
    const url = safeSourceUrl(source.url);
    return url
      ? `<li><a href="${escapeHtml(url)}" target="_blank" rel="noopener noreferrer">${escapeHtml(source.name || "Original attachment")}</a></li>`
      : `<li>${escapeHtml(source.name || "Attachment")} · ${escapeHtml(source.reason || "File unavailable")}</li>`;
  });
  if (row.aiSourceUrl) links.unshift(`<li><a href="${escapeHtml(row.aiSourceUrl)}" target="_blank" rel="noopener noreferrer">Open original email in Outlook</a></li>`);
  if (!row.aiProposalId || (!links.length && !row.aiSourceText)) return "";
  return `
    <div class="update-subsection">
      <h4>Source material</h4>
      ${links.length ? `<ul>${links.join("")}</ul>` : ""}
      ${row.aiSourceText ? `<details><summary>${row.aiSourceTextIsExcerpt ? "Read scoped source excerpts" : "Read source text"}</summary>
        <pre class="report-source-text">${escapeHtml(row.aiSourceText)}</pre></details>` : ""}
    </div>`;
}

function formatInvestorSourceDate(value) {
  const date = getAiUpdateSafety().reportCalendarDate(value);
  return date ? formatDisplayDate(date) : "Source date unavailable";
}

function renderReportUpdatesSection(companyRecord) {
  const reportRows = companyRecord
    ? normalizeReportUpdateRows(companyRecord.reportUpdates).sort(
        (left, right) => new Date(right.date || 0).getTime() - new Date(left.date || 0).getTime()
      )
    : [];
  renderReportUpdateFilters(reportRows);

  const filteredRows = reportRows
    .map((row, index) => ({ row, index }))
    .filter(({ row }) => {
    if (reportUpdateFilters.type && row.type !== reportUpdateFilters.type) {
      return false;
    }
    if (reportUpdateFilters.period && row.reportPeriod !== reportUpdateFilters.period) {
      return false;
    }
    return true;
  });

  if (reportUpdatesList) {
    const emptyMessage = getAiUpdateSafety().getReportUpdatesEmptyMessage
      ? getAiUpdateSafety().getReportUpdatesEmptyMessage(reportRows.length, filteredRows.length)
      : "No saved updates or reports yet. Add your first monthly report, quarterly letter, capital call, or call note above.";
    reportUpdatesList.innerHTML = filteredRows.length
      ? filteredRows
          .map(
            ({ row, index }) => `
              <article class="timeline-card report-update-card">
                <div class="update-head">
                  <div>
                    <h3>${escapeHtml(row.title || row.type || "Update")}</h3>
                    <p class="update-meta">
                      ${escapeHtml(row.aiProposalId ? formatInvestorSourceDate(row.aiSourceDate || row.date) : formatDisplayDate(row.date))} • ${escapeHtml(row.reportPeriod || "Period not set")} • ${escapeHtml(row.type || "Type not set")} • ${escapeHtml(row.sourceType || "Source not set")}
                      ${row.aiSourceSentAt ? ` • Sent ${escapeHtml(formatInvestorSourceDate(row.aiSourceSentAt))}` : ""}
                    </p>
                  </div>
                  <span class="status-chip">${escapeHtml(row.type || "Update")}</span>
                </div>
                <div class="report-update-grid">
                  ${buildReportUpdateField(row.aiProposalId ? "Source contact" : "Contact emailed", row.contactEmailed || "Not Available")}
                  ${buildReportUpdateField("Subject line", row.subjectLine || "Not Available")}
                  ${row.aiApprovedAt ? buildReportUpdateField("Approved", formatDiagnosticDateTime(row.aiApprovedAt)) : ""}
                  ${buildReportUpdateField("Response status", row.responseStatus || "Not Available")}
                  ${buildReportUpdateField(
                    "Requested materials",
                    Array.isArray(row.materialsRequested) && row.materialsRequested.length
                      ? row.materialsRequested.join(", ")
                      : "Not Available"
                  )}
                  ${buildReportUpdateField(row.aiProposalId ? "Executive summary" : "AI summary", (row.aiProposalId ? getAiUpdateSafety().savedInvestorReportHighlights(row) : row.aiSummary) || "Not Available")}
                  ${buildReportUpdateField("Key wins", row.keyWins || "Not Available")}
                  ${buildReportUpdateField("Key risks", row.keyRisks || "Not Available")}
                  ${row.aiMetrics.length ? "" : buildReportUpdateField("Key metrics", row.keyMetrics || "Not Available")}
                  ${buildReportUpdateField("Action items / follow-ups", row.actionItems || "Not Available")}
                  ${row.aiProposalId ? "" : buildReportUpdateField("Attachment link or file reference", row.attachmentLink || "Not Available")}
                </div>
                ${renderApprovedReportMetrics(row)}
                ${renderApprovedReportSources(row)}
                ${
                  row.originalNotes
                    ? `<div class="update-subsection"><p class="dashboard-label">Original notes or pasted text</p><p class="update-notes">${escapeHtml(row.originalNotes.replace(/^Approved at: (.+)$/m, (line) => getAiUpdateSafety().formatReportMetadata(line)))}</p></div>`
                    : ""
                }
                <div class="card-actions">
                  <button type="button" class="secondary-button card-action-button" data-action="summarize-report-update" data-index="${index}">
                    Summarize with AI
                  </button>
                  <button type="button" class="secondary-button card-action-button" data-action="generate-report-update-summary" data-index="${index}">
                    Generate Lee-ready summary
                  </button>
                </div>
              </article>
            `
          )
          .join("")
      : `<p class="update-meta">${escapeHtml(emptyMessage)}</p>`;
  }

  if (compareLatestReportUpdatesButton) {
    compareLatestReportUpdatesButton.disabled = reportRows.length < 2;
  }
  if (generateInvestmentHistorySummaryButton) {
    generateInvestmentHistorySummaryButton.disabled = reportRows.length === 0;
  }
  if (generateAllReportSummaryButton) {
    generateAllReportSummaryButton.disabled = reportRows.length === 0;
  }
}

function buildLegacyCapitalActivityRows(investment) {
  const rows = [];
  const legacyInvestmentAmount = investment.capitalCallAmount || investment.amount || "";
  const legacyInvestmentDate = investment.capitalCallDate || investment.createdAt || "";
  const pipelineInvestment =
    isPipelineStatus(investment.status) || isPipelineStatus(investment.stage);

  if (!pipelineInvestment && (legacyInvestmentDate || legacyInvestmentAmount)) {
    rows.push({
      date: legacyInvestmentDate,
      type: "Investment Amount",
      amount: legacyInvestmentAmount,
      notes: "",
      legacyFallback: true
    });
  }

  if (investment.distributionDate || investment.distributionAmount) {
    rows.push({
      date: investment.distributionDate || "",
      type: "Distribution",
      amount: investment.distributionAmount || "",
      notes: ""
    });
  }

  return rows;
}

function isCommittedCapitalType(type) {
  return String(type || "").toLowerCase().includes("committed capital");
}

function isContributionCapitalType(type) {
  const normalizedType = String(type || "").toLowerCase();
  return (
    normalizedType.includes("capital call") ||
    normalizedType.includes("investment amount") ||
    normalizedType.includes("fee")
  );
}

function renderCapitalActivityRows(rows = []) {
  const normalizedRows = normalizeCapitalActivityRows(rows);
  const rowsToRender = normalizedRows.length
    ? normalizedRows
    : [{ date: "", type: "Investment Amount", amount: "", notes: "" }];

  capitalActivityList.innerHTML = rowsToRender
    .map(
      (row, index) => `
        <article class="capital-activity-row" data-index="${index}">
          <div class="capital-activity-grid">
            <label>
              Date
              <input type="date" data-capital-field="date" value="${escapeHtml(row.date)}" />
            </label>
            <label>
              Type
              <select data-capital-field="type">
                <option value="Committed Capital" ${row.type === "Committed Capital" ? "selected" : ""}>Committed Capital</option>
                <option value="Investment Amount" ${row.type === "Investment Amount" ? "selected" : ""}>Investment Amount</option>
                <option value="Capital Call" ${row.type === "Capital Call" ? "selected" : ""}>Capital Call</option>
                <option value="Distribution" ${row.type === "Distribution" ? "selected" : ""}>Distribution</option>
                <option value="Dividend" ${row.type === "Dividend" ? "selected" : ""}>Dividend</option>
                <option value="Return of Capital" ${row.type === "Return of Capital" ? "selected" : ""}>Return of Capital</option>
                <option value="Partial Exit" ${row.type === "Partial Exit" ? "selected" : ""}>Partial Exit</option>
                <option value="Fee" ${row.type === "Fee" ? "selected" : ""}>Fee</option>
              </select>
            </label>
            <label>
              Amount
              <input type="text" inputmode="decimal" data-capital-field="amount" value="${escapeHtml(normalizeMoneyString(row.amount))}" placeholder="250,000" />
            </label>
          </div>
          <div class="capital-activity-row-footer">
            <label>
              Notes
              <input type="text" data-capital-field="notes" value="${escapeHtml(row.notes)}" placeholder="Optional note about this cash flow" />
            </label>
            <button type="button" class="secondary-button inline-action-button danger-button" data-action="remove-capital-activity" data-index="${index}">
              Remove
            </button>
          </div>
        </article>
      `
    )
    .join("");
}

function collectCapitalActivityRows() {
  return Array.from(capitalActivityList.querySelectorAll(".capital-activity-row"))
    .map((row) => ({
      date: row.querySelector('[data-capital-field="date"]')?.value || "",
      type: row.querySelector('[data-capital-field="type"]')?.value || "",
      amount: row.querySelector('[data-capital-field="amount"]')?.value || "",
      notes: row.querySelector('[data-capital-field="notes"]')?.value || ""
    }))
    .filter((row) => row.date || row.type || row.amount || row.notes);
}

function attachFormattedInputHandlers() {
  moneyFieldNames.forEach((name) => {
    const field = form.elements[name];
    if (!field || field.dataset.formattedBound === "true") {
      return;
    }

    field.dataset.formattedBound = "true";
    field.addEventListener("blur", () => {
      formatMoneyField(field);
    });
    field.addEventListener("change", () => {
      formatMoneyField(field);
    });
  });

  const phoneField = form.elements.contactPhone;
  if (phoneField && phoneField.dataset.formattedBound !== "true") {
    phoneField.dataset.formattedBound = "true";
    phoneField.addEventListener("input", () => {
      phoneField.value = formatPhoneNumber(phoneField.value);
    });
    phoneField.addEventListener("blur", () => {
      phoneField.value = formatPhoneNumber(phoneField.value);
    });
  }
}

function summarizeCapitalActivity(investment) {
  const rows = normalizeCapitalActivityRows(
    investment.capitalActivity && investment.capitalActivity.length
      ? investment.capitalActivity
      : buildLegacyCapitalActivityRows(investment)
  );

  if (!rows.length) {
    return "";
  }

  return rows
    .slice(0, 3)
    .map((row) => {
      const amount = row.amount ? `${investment.currency || "USD"} ${row.amount}` : "Amount not set";
      return `${row.type || "Activity"} ${amount}${row.date ? ` on ${row.date}` : ""}`;
    })
    .join(" • ");
}

function formatDisplayDate(value) {
  const centralDate = getAiUpdateSafety().reportCalendarDate(value);
  const parsed = parseDateValue(centralDate || value, null);
  if (!parsed) {
    return "Date not set";
  }

  return parsed.toLocaleDateString(undefined, {
    year: "numeric",
    month: "short",
    day: "numeric",
    ...(centralDate ? { timeZone: "UTC" } : {})
  });
}

function renderUploadedDocuments() {
  if (!uploadedDocuments.length) {
    uploadedDocumentsList.innerHTML =
      '<p class="update-meta">No uploaded documents on this update yet.</p>';
    return;
  }

  uploadedDocumentsList.innerHTML = uploadedDocuments
    .map(
      (document) => `
        <article class="uploaded-document-card">
          <div>
            <p class="highlight-value">${escapeHtml(document.name)}</p>
            <p class="update-meta">${escapeHtml(formatDisplayDate(document.uploadedAt))}</p>
          </div>
          <div class="uploaded-document-actions">
            <a class="secondary-button inline-action-button" href="${escapeHtml(document.url)}" target="_blank" rel="noreferrer">Open</a>
            <button type="button" class="secondary-button inline-action-button danger-button" data-action="remove-document" data-document-id="${escapeHtml(document.id)}">Remove</button>
          </div>
        </article>
      `
    )
    .join("");
}

function renderRoleState() {
  const editable = canEditWorkspace();
  const dashboardViewer = isDashboardViewer();
  const masterEditor = isMasterEditor();
  const dashboardCopy = dashboardSection.querySelector(".section-copy");
  const entityPerformanceCopy = entityPerformanceSection.querySelector(".section-copy");
  form.classList.toggle("hidden", !editable);
  taskForm.classList.toggle("hidden", !editable);
  sendDigestButton.classList.toggle("hidden", !editable);
  downloadBackupButton.classList.toggle("hidden", !masterEditor);
  if (importWorkbookLabel) {
    importWorkbookLabel.classList.toggle("hidden", !masterEditor);
  }
  if (restoreBackupLabel) {
    restoreBackupLabel.classList.toggle("hidden", !masterEditor);
  }
  menuToggleButton.classList.toggle("hidden", dashboardViewer);
  if (dashboardViewer) {
    workspaceMenu.classList.add("hidden");
  }
  heroTopline.classList.toggle("hidden", dashboardViewer);
  heroTitle.classList.toggle("hidden", dashboardViewer);
  brandLockupEyebrow.classList.toggle("hidden", dashboardViewer);
  authStatus.classList.toggle("hidden", dashboardViewer);
  emailStatus.classList.toggle("hidden", dashboardViewer);
  recipientStatus.classList.toggle("hidden", dashboardViewer);
  if (statusRow) {
    statusRow.classList.toggle("hidden", dashboardViewer);
  }
  roleNotice.classList.toggle("hidden", dashboardViewer);
  dashboardCopy.textContent = dashboardViewer
    ? DASHBOARD_VIEWER_DASHBOARD_COPY
    : DEFAULT_DASHBOARD_COPY;
  entityPerformanceCopy.textContent = dashboardViewer
    ? DASHBOARD_VIEWER_ENTITY_PERFORMANCE_COPY
    : DEFAULT_ENTITY_PERFORMANCE_COPY;
  syncAiAnalystWidgetAvailability();
  roleNotice.textContent = masterEditor
    ? "Role: Master Editor. Full portfolio administration is enabled."
    : editable
      ? "Role: Editor. Lee Beaman IRA plus Lee Beaman public stock and fixed income holdings are restricted."
      : dashboardViewer
      ? "This account is configured for a clean read-only family dashboard."
      : "Your account is view-only. You can review investments, research, and tasks, but editing is disabled.";
}

function currentFilters() {
  return {
    entity: entityFilter.value,
    search: searchFilter.value.trim().toLowerCase(),
    status: statusFilter.value,
    stage: stageFilter.value,
    owner: ownerFilter.value,
    portfolioPreset: activePortfolioPreset
  };
}

function findCompanyRecord(company, entity = "") {
  const key = companyEntityKey(company, entity);
  if (!key) {
    return null;
  }

  return getCompanyCollections(allInvestments).find((record) => record.key === key) || null;
}

function hydrateFormFromCompanyRecord(company) {
  const companyRecord = findCompanyRecord(company, form.elements.entity ? form.elements.entity.value : "");
  if (!companyRecord || !companyRecord.updates || !companyRecord.updates.length) {
    return false;
  }

  const latest = companyRecord.updates[0];
  const assignIfBlank = (fieldName, value) => {
    const field = form.elements[fieldName];
    if (!field || field.value || !value) {
      return;
    }
    field.value = value;
  };

  assignIfBlank("entity", latest.entity || "");
  assignIfBlank("assetType", latest.assetType || "Private Investment");
  assignIfBlank("ticker", latest.ticker || "");
  assignIfBlank("exchange", latest.exchange || "");
  assignIfBlank("shareCount", latest.shareCount || "");
  assignIfBlank("costBasisPerShare", latest.costBasisPerShare || "");
  assignIfBlank("marketPrice", latest.marketPrice || "");
  assignIfBlank("marketPriceDate", latest.marketPriceDate || "");
  assignIfBlank("currency", latest.currency || "USD");
  assignIfBlank("stage", latest.stage || "");
  assignIfBlank("status", normalizeStatusName(latest.status) || "");
  assignIfBlank("owner", latest.owner || "");
  assignIfBlank("nextStep", latest.nextStep || "");
  assignIfBlank("nextStepDueDate", latest.nextStepDueDate || "");
  assignIfBlank("contactName", latest.contactName || "");
  assignIfBlank("contactPosition", latest.contactPosition || "");
  assignIfBlank("contactEmail", latest.contactEmail || "");
  assignIfBlank("contactPhone", latest.contactPhone || "");
  assignIfBlank("reportingCadence", latest.reportingCadence || "");
  assignIfBlank("updateRequestStatus", latest.updateRequestStatus || "");
  assignIfBlank("ownershipPercent", latest.ownershipPercent || "");
  assignIfBlank("entityOwnershipPercent", latest.entityOwnershipPercent || "");
  assignIfBlank("ownershipNotes", latest.ownershipNotes || "");
  assignIfBlank("followOnCapitalAmount", latest.followOnCapitalAmount || "");
  assignIfBlank("followOnCapitalStatus", latest.followOnCapitalStatus || "");
  assignIfBlank("followOnCapitalNotes", latest.followOnCapitalNotes || "");

  if (!notesField.value && latest.notes) {
    notesField.value = latest.notes;
  }

  if (!deckSummaryField.value && latest.deckSummary) {
    deckSummaryField.value = latest.deckSummary;
  }

  if (!editingInvestmentId.value && !collectCapitalActivityRows().length) {
    const activityRows = normalizeCapitalActivityRows(
      latest.capitalActivity && latest.capitalActivity.length
        ? latest.capitalActivity
        : buildLegacyCapitalActivityRows(latest)
    );
    if (activityRows.length) {
      renderCapitalActivityRows(activityRows);
    }
  }

  applyFormInputFormatting();
  updateStockDetailsVisibility();
  return true;
}

function filterInvestments(investments) {
  const filters = currentFilters();
  return investments.filter((investment) => {
    const searchHaystack = [
      investment.entity,
      investment.company,
      investment.assetType,
      investment.ticker,
      investment.exchange,
      investment.notes,
      investment.deckSummary,
      investment.owner,
      investment.nextStep,
      investment.capitalCallAmount,
      investment.distributionAmount,
      investment.officialValue,
      investment.internalValue,
      investment.exitValue,
      investment.shareCount,
      investment.costBasisPerShare,
      investment.marketPrice,
      investment.marketPriceDate,
      investment.ownershipPercent,
      investment.entityOwnershipPercent,
      investment.ownershipNotes,
      investment.followOnCapitalStatus,
      investment.followOnCapitalNotes,
      investment.contactName,
      investment.contactPosition,
      investment.contactEmail,
      investment.contactPhone,
      investment.documentLinks,
      Array.isArray(investment.documents)
        ? investment.documents.map((document) => document.name).join(" ")
        : "",
      investment.decisionType,
      investment.decisionSummary,
      investment.submittedBy
    ]
      .join(" ")
      .toLowerCase();

    const matchesSearch = !filters.search || searchHaystack.includes(filters.search);
    const matchesEntity =
      !filters.entity || normalizeEntityName(investment.entity) === normalizeEntityName(filters.entity);
    const matchesStatus = !filters.status || statusEquals(investment.status, filters.status);
    const matchesStage = !filters.stage || investment.stage === filters.stage;
    const matchesOwner = !filters.owner || investment.owner === filters.owner;
    const matchesPipelinePreset =
      filters.portfolioPreset !== "pipeline" ||
      isPipelineStatus(investment.status) ||
      isPipelineStatus(investment.stage);

    return (
      matchesEntity &&
      matchesSearch &&
      matchesStatus &&
      matchesStage &&
      matchesOwner &&
      matchesPipelinePreset
    );
  });
}

function toNumber(value) {
  const cleaned = String(value ?? "")
    .trim()
    .replace(/[$,\s]/g, "")
    .replace(/[^\d.-]/g, "");
  const amount = Number(cleaned);
  return Number.isFinite(amount) ? amount : 0;
}

function formatMoney(value) {
  return `$${toNumber(value).toLocaleString()}`;
}

function isStockInvestment(investment) {
  const assetType = String((investment && investment.assetType) || "").trim().toLowerCase();
  return assetType.includes("stock") || Boolean(String((investment && investment.ticker) || "").trim());
}

function isPublicStockInvestment(investment) {
  return String((investment && investment.assetType) || "").trim() === "Public Stock";
}

function isCashInvestment(investment) {
  return String((investment && investment.assetType) || "").trim() === "Cash";
}

function isBondInvestment(investment) {
  return String((investment && investment.assetType) || "").trim() === "Bond / Fixed Income";
}

function isRealEstateInvestment(investment) {
  return String((investment && investment.assetType) || "").trim() === "Real Estate";
}

function isStockAssetType(value) {
  return String(value || "").toLowerCase().includes("stock");
}

function isPublicStockAssetType(value) {
  return String(value || "").trim() === "Public Stock";
}

function isCashAssetType(value) {
  return String(value || "").trim() === "Cash";
}

function isBondAssetType(value) {
  return String(value || "").trim() === "Bond / Fixed Income";
}

function isRealEstateAssetType(value) {
  return String(value || "").trim() === "Real Estate";
}

function stockKey(investment) {
  const ticker = String((investment && investment.ticker) || "").trim().toUpperCase();
  return ticker || companyKey(investment && investment.company);
}

function getPublicStockRows(investments) {
  const savedStocks = sortInvestmentsAlphabetically(investments.filter(isStockInvestment));
  const savedKeys = new Set(savedStocks.map(stockKey).filter(Boolean));
  const watchlistRows = PUBLIC_STOCK_PRESETS.filter(
    (preset) => !savedKeys.has(stockKey(preset))
  ).map((preset) => ({
    ...preset,
    id: "",
    shareCount: "",
    costBasisPerShare: "",
    marketPrice: "",
    marketPriceDate: "",
    marketValue: "",
    amount: "",
    isWatchlistOnly: true
  }));

  return sortInvestmentsAlphabetically(savedStocks.concat(watchlistRows));
}

function getStockMarketValue(investment) {
  const shares = toNumber(investment && investment.shareCount);
  const price = toNumber(investment && investment.marketPrice);
  const manualValue = toNumber(investment && investment.marketValue);
  return shares && price ? shares * price : manualValue;
}

function getStockCostBasis(investment) {
  const shares = toNumber(investment && investment.shareCount);
  const costPerShare = toNumber(investment && investment.costBasisPerShare);
  return shares && costPerShare ? shares * costPerShare : toNumber(investment && investment.amount);
}

function getStockGainLoss(investment) {
  return getStockMetrics(investment).gainLoss;
}

function getStockMetrics(investment) {
  const shares = toNumber(investment && investment.shareCount);
  const costPerShare = toNumber(investment && investment.costBasisPerShare);
  const currentPrice = toNumber(investment && investment.marketPrice);
  const totalCostBasis = getStockCostBasis(investment);
  const marketValue = getStockMarketValue(investment);
  const gainLoss = marketValue - totalCostBasis;
  const gainLossPercent = totalCostBasis > 0 ? gainLoss / totalCostBasis : null;

  return {
    shares,
    costPerShare,
    currentPrice,
    totalCostBasis,
    marketValue,
    gainLoss,
    gainLossPercent,
    hasCostBasis: totalCostBasis > 0,
    hasMarketValue: marketValue > 0
  };
}

function getPublicStockMarketValue(investment) {
  const metrics = getStockMetrics(investment);
  return metrics.shares && metrics.currentPrice ? metrics.shares * metrics.currentPrice : 0;
}

function getPublicStockSyncedValuation(investment) {
  if (!isPublicStockInvestment(investment)) {
    return null;
  }

  const marketValue = getPublicStockMarketValue(investment);
  if (!marketValue) {
    return null;
  }

  const normalizedMarketValue = normalizeMoneyString(String(marketValue), 6);
  return {
    marketValue: normalizedMarketValue,
    valuationDate: String(investment.marketPriceDate || "").trim(),
    officialValue: normalizedMarketValue,
    internalValue: normalizedMarketValue
  };
}

function applyPublicStockValuationSync(payload) {
  if (!isPublicStockInvestment(payload)) {
    return payload;
  }

  const syncedValuation = getPublicStockSyncedValuation(payload);
  if (!syncedValuation) {
    return payload;
  }

  return {
    ...payload,
    marketValue: syncedValuation.marketValue,
    valuationDate: syncedValuation.valuationDate,
    officialValue: syncedValuation.officialValue,
    internalValue: syncedValuation.internalValue
  };
}

function applyCashValuationSync(payload) {
  if (!isCashInvestment(payload)) {
    return payload;
  }

  const balance = toNumber(payload.amount);
  const normalizedBalance = normalizeMoneyString(String(payload.amount || ""), 6);
  return {
    ...payload,
    ticker: "",
    exchange: "",
    shareCount: "",
    costBasisPerShare: "",
    marketPrice: "",
    marketPriceDate: "",
    marketValue: balance ? normalizedBalance : "",
    status: "Active",
    nextStep: "",
    nextStepDueDate: "",
    capitalActivity: [],
    capitalCallDate: "",
    capitalCallAmount: "",
    distributionDate: "",
    distributionAmount: "",
    valuationDate: payload.valuationDate || "",
    officialValue: balance ? normalizedBalance : "",
    internalValue: balance ? normalizedBalance : "",
    exitValue: "",
    ownershipPercent: "",
    entityOwnershipPercent: "",
    ownershipNotes: "",
    followOnCapitalAmount: "",
    followOnCapitalStatus: "",
    followOnCapitalNotes: "",
    deckSummary: "",
    decisionDate: "",
    decisionType: "",
    decisionSummary: ""
  };
}

function getBondMetrics(investment) {
  const parValue = toNumber(investment && investment.bondParValue);
  const purchasePrice = toNumber(investment && investment.bondPurchasePrice);
  const enteredCostBasis = toNumber(investment && investment.bondCostBasis);
  const currentPrice = toNumber(investment && investment.bondCurrentPrice);
  const couponRate = toNumber(investment && investment.bondCouponRate) / 100;
  const ytm = toNumber(investment && investment.bondYieldToMaturity) / 100;
  const ytc = toNumber(investment && investment.bondYieldToCall) / 100;
  const marketValue = parValue > 0 && currentPrice > 0 ? (parValue * currentPrice) / 100 : 0;
  const annualCouponIncome = parValue > 0 && couponRate > 0 ? parValue * couponRate : 0;
  const calculatedCostBasis = parValue > 0 && purchasePrice > 0 ? (parValue * purchasePrice) / 100 : 0;
  const costBasis = enteredCostBasis > 0 ? enteredCostBasis : calculatedCostBasis;
  const currentYield = marketValue > 0 && annualCouponIncome > 0 ? annualCouponIncome / marketValue : null;

  return {
    parValue,
    purchasePrice,
    currentPrice,
    marketValue,
    annualCouponIncome,
    couponRate: Number.isFinite(couponRate) && couponRate > 0 ? couponRate : null,
    costBasis,
    currentYield,
    ytm: Number.isFinite(ytm) && ytm !== 0 ? ytm : null,
    ytc: Number.isFinite(ytc) && ytc !== 0 ? ytc : null
  };
}

function applyBondValuationSync(payload) {
  if (!isBondInvestment(payload)) {
    return payload;
  }

  const metrics = getBondMetrics(payload);
  const normalizedMarketValue = metrics.marketValue > 0 ? normalizeMoneyString(String(metrics.marketValue), 6) : "";
  const normalizedCostBasis = metrics.costBasis > 0 ? normalizeMoneyString(String(metrics.costBasis), 6) : "";
  const currentYieldPercent =
    metrics.currentYield !== null ? String(Number((metrics.currentYield * 100).toFixed(6))) : "";

  return {
    ...payload,
    ticker: "",
    exchange: "",
    shareCount: "",
    costBasisPerShare: "",
    marketPrice: "",
    marketPriceDate: "",
    marketValue: normalizedMarketValue,
    amount: normalizedCostBasis || payload.amount || "",
    status: payload.status || "Active",
    capitalCallDate: "",
    capitalCallAmount: "",
    distributionDate: "",
    distributionAmount: "",
    valuationDate:
      payload.bondCurrentPrice && payload.bondMarketPriceDate
        ? payload.bondMarketPriceDate
        : payload.valuationDate || "",
    officialValue: normalizedMarketValue || payload.officialValue || "",
    internalValue: normalizedMarketValue || payload.internalValue || "",
    ownershipPercent: "",
    entityOwnershipPercent: "",
    ownershipNotes: "",
    followOnCapitalAmount: "",
    followOnCapitalStatus: "",
    followOnCapitalNotes: "",
    bondMarketValue: normalizedMarketValue,
    bondCostBasis: normalizedCostBasis || payload.bondCostBasis || "",
    bondCurrentYield: currentYieldPercent
  };
}

function applyAssetValuationSync(payload) {
  return applyRealEstateValuationSync(
    applyBondValuationSync(applyCashValuationSync(applyPublicStockValuationSync(payload)))
  );
}

function getBondRows(investments) {
  return sortInvestmentsAlphabetically(investments.filter(isBondInvestment));
}

function getBondIssuer(investment) {
  return String((investment && (investment.bondIssuer || investment.company)) || "").trim();
}

function getBondDescription(investment) {
  return String((investment && (investment.bondDescription || investment.notes)) || "").trim();
}

function getBondType(investment) {
  return String((investment && (investment.bondType || investment.stage)) || "Other").trim() || "Other";
}

function getBondMaturityYear(investment) {
  const maturity = String((investment && investment.bondMaturityDate) || "").trim();
  return /^\d{4}/.test(maturity) ? maturity.slice(0, 4) : "";
}

function buildFixedIncomeSummary(rows) {
  const positions = getBondRows(rows);
  const totals = positions.reduce(
    (summary, investment) => {
      const metrics = getBondMetrics(investment);
      summary.marketValue += metrics.marketValue;
      summary.parValue += metrics.parValue;
      summary.annualCouponIncome += metrics.annualCouponIncome;
      if (metrics.couponRate !== null && metrics.parValue > 0) {
        summary.weightedCouponNumerator += metrics.couponRate * metrics.parValue;
        summary.weightedCouponDenominator += metrics.parValue;
      }
      if (metrics.ytm !== null && metrics.marketValue > 0) {
        summary.weightedYtmNumerator += metrics.ytm * metrics.marketValue;
        summary.weightedYtmDenominator += metrics.marketValue;
      }
      return summary;
    },
    {
      positions,
      marketValue: 0,
      parValue: 0,
      annualCouponIncome: 0,
      weightedCouponNumerator: 0,
      weightedCouponDenominator: 0,
      weightedYtmNumerator: 0,
      weightedYtmDenominator: 0
    }
  );

  const nextMaturity = positions
    .map((investment) => investment.bondMaturityDate)
    .filter(Boolean)
    .sort((left, right) => parseDateValue(left, new Date(8640000000000000)) - parseDateValue(right, new Date(8640000000000000)))[0] || "";

  return {
    ...totals,
    weightedCoupon:
      totals.weightedCouponDenominator > 0
        ? totals.weightedCouponNumerator / totals.weightedCouponDenominator
        : null,
    weightedYtm:
      totals.weightedYtmDenominator > 0
        ? totals.weightedYtmNumerator / totals.weightedYtmDenominator
        : null,
    nextMaturity
  };
}

function buildFixedIncomeHoldingsSummary(entity = "") {
  return buildFixedIncomeSummary(
    getBondRows(allInvestments).filter(
      (investment) => !entity || normalizeEntityName(investment.entity) === normalizeEntityName(entity)
    )
  );
}

function buildMaturityLadder(rows) {
  const ladder = new Map();
  getBondRows(rows).forEach((investment) => {
    const year = getBondMaturityYear(investment);
    if (!year) {
      return;
    }
    ladder.set(year, (ladder.get(year) || 0) + getBondMetrics(investment).parValue);
  });
  return Array.from(ladder.entries()).sort(([left], [right]) => left.localeCompare(right));
}

function getRealEstateRows(investments) {
  return sortInvestmentsAlphabetically(investments.filter(isRealEstateInvestment));
}

function getRealEstatePropertyName(investment) {
  return String((investment && (investment.realEstatePropertyName || investment.company)) || "").trim();
}

function getRealEstatePropertyType(investment) {
  return String((investment && (investment.realEstatePropertyType || investment.stage)) || "Other").trim() || "Other";
}

function getRealEstateAddress(investment) {
  const parts = [
    investment && investment.realEstateAddress,
    investment && investment.realEstateCity,
    investment && investment.realEstateState,
    investment && investment.realEstateZip
  ]
    .map((part) => String(part || "").trim())
    .filter(Boolean);
  return parts.length ? parts.join(", ") : "";
}

function getRealEstateOwnershipRate(investment) {
  const entered = toNumber(investment && investment.realEstateOwnershipPercent);
  if (!entered) {
    return 1;
  }
  return Math.max(0, Math.min(entered, 100)) / 100;
}

function getRealEstateMetrics(investment) {
  const appraisedValue = toNumber(investment && investment.realEstateAppraisedValue);
  const ownershipRate = getRealEstateOwnershipRate(investment);
  const debt = toNumber(investment && investment.realEstateDebt);
  const noi = toNumber(investment && investment.realEstateNoi);
  const revenue = toNumber(investment && investment.realEstateRevenue);
  const purchasePrice = toNumber(investment && investment.realEstatePurchasePrice);
  const costBasis = toNumber(investment && investment.realEstateCostBasis);
  const internalValueOverride = toNumber(investment && investment.realEstateInternalValueOverride);
  const entityValue = appraisedValue * ownershipRate;
  const entityDebt = debt * ownershipRate;
  const netEquity = entityValue - entityDebt;
  const capRate = appraisedValue > 0 && noi > 0 ? noi / appraisedValue : null;
  const ltv = appraisedValue > 0 && debt > 0 ? debt / appraisedValue : null;
  const noiMargin = revenue > 0 && noi > 0 ? noi / revenue : null;
  const hasInternalValueOverride = String((investment && investment.realEstateInternalValueOverride) || "").trim() !== "";

  return {
    appraisedValue,
    ownershipRate,
    ownershipPercent: ownershipRate * 100,
    debt,
    entityValue,
    entityDebt,
    netEquity,
    noi,
    revenue,
    purchasePrice,
    costBasis,
    internalValueOverride,
    hasInternalValueOverride,
    capRate,
    ltv,
    noiMargin
  };
}

function applyRealEstateValuationSync(payload) {
  if (!isRealEstateInvestment(payload)) {
    return payload;
  }

  const metrics = getRealEstateMetrics(payload);
  const hasValuationInputs = metrics.appraisedValue > 0 || metrics.debt > 0;
  const normalizedNetEquity = hasValuationInputs ? normalizeMoneyString(String(metrics.netEquity), 6) : "";
  const normalizedInternalOverride = metrics.hasInternalValueOverride
    ? normalizeMoneyString(String(metrics.internalValueOverride), 6)
    : "";
  const capRatePercent =
    metrics.capRate !== null ? String(Number((metrics.capRate * 100).toFixed(6))) : "";
  const noiMarginPercent =
    metrics.noiMargin !== null ? String(Number((metrics.noiMargin * 100).toFixed(6))) : "";

  return {
    ...payload,
    ticker: "",
    exchange: "",
    shareCount: "",
    costBasisPerShare: "",
    marketPrice: "",
    marketPriceDate: "",
    marketValue: normalizedNetEquity,
    amount: payload.realEstateCostBasis || payload.realEstatePurchasePrice || payload.amount || "",
    stage: payload.realEstatePropertyType || payload.stage || "",
    owner: payload.realEstateEntityOwner || payload.owner || "",
    status: payload.status || "Active",
    capitalCallDate: "",
    capitalCallAmount: "",
    distributionDate: "",
    distributionAmount: "",
    capitalActivity: [],
    valuationDate: payload.realEstateAppraisalDate || payload.valuationDate || "",
    officialValue: normalizedNetEquity || payload.officialValue || "",
    internalValue: normalizedInternalOverride || normalizedNetEquity || payload.internalValue || "",
    ownershipPercent: payload.realEstateOwnershipPercent || payload.ownershipPercent || "",
    realEstateCapRate: capRatePercent,
    realEstateNoiMargin: noiMarginPercent
  };
}

function buildRealEstateSummary(rows) {
  const positions = getRealEstateRows(rows);
  const totals = positions.reduce(
    (summary, investment) => {
      const metrics = getRealEstateMetrics(investment);
      summary.appraisedValue += metrics.appraisedValue;
      summary.netEquity += metrics.netEquity;
      summary.debt += metrics.debt;
      summary.noi += metrics.noi;
      if (metrics.capRate !== null && metrics.appraisedValue > 0) {
        summary.weightedCapRateNumerator += metrics.capRate * metrics.appraisedValue;
        summary.weightedCapRateDenominator += metrics.appraisedValue;
      }
      if (metrics.ltv !== null && metrics.appraisedValue > 0) {
        summary.weightedLtvNumerator += metrics.ltv * metrics.appraisedValue;
        summary.weightedLtvDenominator += metrics.appraisedValue;
      }
      return summary;
    },
    {
      positions,
      appraisedValue: 0,
      netEquity: 0,
      debt: 0,
      noi: 0,
      weightedCapRateNumerator: 0,
      weightedCapRateDenominator: 0,
      weightedLtvNumerator: 0,
      weightedLtvDenominator: 0
    }
  );
  const latestAppraisalDate = positions
    .map((investment) => investment.realEstateAppraisalDate || investment.valuationDate)
    .filter(Boolean)
    .sort((left, right) => parseDateValue(right, new Date(0)) - parseDateValue(left, new Date(0)))[0] || "";

  return {
    ...totals,
    weightedCapRate:
      totals.weightedCapRateDenominator > 0
        ? totals.weightedCapRateNumerator / totals.weightedCapRateDenominator
        : null,
    weightedLtv:
      totals.weightedLtvDenominator > 0
        ? totals.weightedLtvNumerator / totals.weightedLtvDenominator
        : null,
    latestAppraisalDate
  };
}

function buildRealEstateHoldingsSummary(entity = "") {
  return buildRealEstateSummary(
    getRealEstateRows(allInvestments).filter(
      (investment) => !entity || normalizeEntityName(investment.entity) === normalizeEntityName(entity)
    )
  );
}

function getCashRows(investments) {
  return sortInvestmentsAlphabetically(investments.filter(isCashInvestment));
}

function getCashBalance(investment) {
  return toNumber(investment && (investment.amount || investment.internalValue || investment.officialValue));
}

function getCashAccountType(investment) {
  return String((investment && investment.stage) || "Other").trim() || "Other";
}

function getCashInstitution(investment) {
  return String((investment && investment.owner) || "").trim();
}

function buildCashHoldingsSummary(entity = "") {
  const positions = getCashRows(allInvestments).filter(
    (investment) => !entity || normalizeEntityName(investment.entity) === normalizeEntityName(entity)
  );
  const totalBalance = positions.reduce((sum, investment) => sum + getCashBalance(investment), 0);
  const largestAccount = positions.reduce((largest, investment) => {
    const balance = getCashBalance(investment);
    return !largest || balance > largest.balance
      ? {
          investment,
          balance
        }
      : largest;
  }, null);
  const latestBalanceDate = positions
    .map((investment) => investment.valuationDate)
    .filter(Boolean)
    .sort((left, right) => parseDateValue(right, new Date(0)) - parseDateValue(left, new Date(0)))[0] || "";

  return {
    positions,
    totalBalance,
    largestAccount,
    latestBalanceDate
  };
}

function getCashByEntity(investments = allInvestments) {
  const grouped = new Map();
  getCashRows(investments).forEach((investment) => {
    const entity = normalizeEntityName(investment.entity) || "No entity";
    grouped.set(entity, (grouped.get(entity) || 0) + getCashBalance(investment));
  });
  return Array.from(grouped.entries()).sort(([left], [right]) => left.localeCompare(right));
}

function publicStockValuationNeedsPatch(investment, quote) {
  const nextPayload = getQuotePatchPayload(investment, quote);
  return (
    normalizeMoneyString(investment.marketPrice || "", 6) !==
      normalizeMoneyString(nextPayload.marketPrice || "", 6) ||
    String(investment.marketPriceDate || "") !== String(nextPayload.marketPriceDate || "") ||
    normalizeMoneyString(investment.marketValue || "", 6) !==
      normalizeMoneyString(nextPayload.marketValue || "", 6) ||
    String(investment.valuationDate || "") !== String(nextPayload.valuationDate || "") ||
    normalizeMoneyString(investment.officialValue || "", 6) !==
      normalizeMoneyString(nextPayload.officialValue || "", 6) ||
    normalizeMoneyString(investment.internalValue || "", 6) !==
      normalizeMoneyString(nextPayload.internalValue || "", 6)
  );
}

function getPublicStockQuoteRequestKey(investment) {
  return String(investment.ticker || "").trim().toUpperCase();
}

function waitForPublicStockQuoteSlot(delayMs = 650) {
  return new Promise((resolve) => {
    window.setTimeout(resolve, delayMs);
  });
}

function groupPublicStockPositionsByTicker(positions) {
  const groups = new Map();
  positions.forEach((investment) => {
    const ticker = String(investment.ticker || "").trim().toUpperCase();
    if (!ticker) {
      return;
    }
    if (!groups.has(ticker)) {
      groups.set(ticker, []);
    }
    groups.get(ticker).push(investment);
  });
  return groups;
}

function buildPublicHoldingsSummary(entity) {
  const positions = allInvestments.filter(
    (investment) =>
      isPublicStockInvestment(investment) &&
      normalizeEntityName(investment.entity) === normalizeEntityName(entity)
  );
  const marketValue = positions.reduce((sum, investment) => sum + getStockMetrics(investment).marketValue, 0);
  const costBasis = positions.reduce((sum, investment) => sum + getStockMetrics(investment).totalCostBasis, 0);
  const gainLoss = marketValue - costBasis;
  const gainLossPercent = costBasis > 0 ? gainLoss / costBasis : null;

  return {
    positions,
    marketValue,
    costBasis,
    gainLoss,
    gainLossPercent,
    ytdChangePercent: null
  };
}

function formatSignedMoney(value) {
  const amount = toNumber(value);
  if (!amount) {
    return "$0";
  }
  return amount > 0 ? `+${formatMoney(amount)}` : `-${formatMoney(Math.abs(amount))}`;
}

function formatStockPercent(value) {
  return Number.isFinite(value) ? `${value >= 0 ? "+" : ""}${formatPercent(value)}` : "N/A";
}

function getStockPerformanceClass(value) {
  if (!Number.isFinite(value) || value === 0) {
    return "stock-performance-flat";
  }
  return value > 0 ? "stock-performance-positive" : "stock-performance-negative";
}

function getFilteredPublicStockRows(stocks) {
  const search = String(publicStockFilters.search || "").trim().toLowerCase();
  return stocks.filter((investment) => {
    const matchesEntity =
      !publicStockFilters.entity ||
      normalizeEntityName(investment.entity) === normalizeEntityName(publicStockFilters.entity);
    const matchesSearch =
      !search ||
      String(investment.company || "").toLowerCase().includes(search) ||
      String(investment.ticker || "").toLowerCase().includes(search);
    return matchesEntity && matchesSearch;
  });
}

function isPublicStockRow(investment) {
  return Boolean((investment && investment.isWatchlistOnly) || isPublicStockInvestment(investment));
}

function renderPublicStockFilterOptions(stocks) {
  if (!publicStockEntityFilter) {
    return;
  }

  const selectedEntity = publicStockFilters.entity;
  const entities = Array.from(
    new Set(
      configuredEntities
        .concat(stocks.map((investment) => normalizeEntityName(investment.entity)).filter(Boolean))
        .map(normalizeEntityName)
    )
  ).sort((left, right) => left.localeCompare(right));
  publicStockEntityFilter.innerHTML = [
    '<option value="">All entities</option>',
    ...entities.map((entity) => `<option value="${escapeHtml(entity)}">${escapeHtml(entity)}</option>`)
  ].join("");
  publicStockEntityFilter.value = entities.includes(selectedEntity) ? selectedEntity : "";
  publicStockFilters.entity = publicStockEntityFilter.value;
}

function getQuotePatchPayload(investment, quote) {
  return applyPublicStockValuationSync({
    company: investment.company || "",
    entity: investment.entity || "",
    assetType: investment.assetType || "",
    ticker: quote.symbol || investment.ticker || "",
    exchange: quote.exchangeName || investment.exchange || "",
    shareCount: investment.shareCount || "",
    costBasisPerShare: investment.costBasisPerShare || "",
    marketPrice: quote.price || investment.marketPrice || "",
    marketPriceDate: quote.priceDate || investment.marketPriceDate || "",
    marketValue: investment.marketValue || "",
    amount: investment.amount || "",
    currency: quote.currency || investment.currency || "USD",
    stage: investment.stage || "",
    status: investment.status || "",
    owner: investment.owner || "",
    nextStep: investment.nextStep || "",
    nextStepDueDate: investment.nextStepDueDate || "",
    notes: investment.notes || "",
    deckSummary: investment.deckSummary || "",
    capitalActivity: Array.isArray(investment.capitalActivity) ? investment.capitalActivity : [],
    capitalCallDate: investment.capitalCallDate || "",
    capitalCallAmount: investment.capitalCallAmount || "",
    distributionDate: investment.distributionDate || "",
    distributionAmount: investment.distributionAmount || "",
    valuationDate: investment.valuationDate || "",
    officialValue: investment.officialValue || "",
    internalValue: investment.internalValue || "",
    exitValue: investment.exitValue || "",
    ownershipPercent: investment.ownershipPercent || "",
    entityOwnershipPercent: investment.entityOwnershipPercent || "",
    ownershipNotes: investment.ownershipNotes || "",
    followOnCapitalAmount: investment.followOnCapitalAmount || "",
    followOnCapitalStatus: investment.followOnCapitalStatus || "",
    followOnCapitalNotes: investment.followOnCapitalNotes || "",
    contactName: investment.contactName || "",
    contactPosition: investment.contactPosition || "",
    contactEmail: investment.contactEmail || "",
    contactPhone: investment.contactPhone || "",
    reportingCadence: investment.reportingCadence || "",
    updateRequestStatus: investment.updateRequestStatus || "",
    lastUpdateRequestSentAt: investment.lastUpdateRequestSentAt || "",
    lastUpdateRequestSubject: investment.lastUpdateRequestSubject || "",
    lastUpdateRequestContact: investment.lastUpdateRequestContact || "",
    documentLinks: investment.documentLinks || "",
    documents: Array.isArray(investment.documents) ? investment.documents : [],
    decisionDate: investment.decisionDate || "",
    decisionType: investment.decisionType || "",
    decisionSummary: investment.decisionSummary || "",
    reportUpdates: Array.isArray(investment.reportUpdates) ? investment.reportUpdates : [],
    recipients: Array.isArray(investment.recipients) ? investment.recipients : []
  });
}

function getStockTickerLabel(investment) {
  const ticker = String((investment && investment.ticker) || "").trim().toUpperCase();
  const exchange = String((investment && investment.exchange) || "").trim().toUpperCase();
  if (!ticker) {
    return "No public ticker";
  }
  return exchange ? `${exchange}: ${ticker}` : ticker;
}

function clearStockFields() {
  ["ticker", "exchange", "shareCount", "costBasisPerShare", "marketPrice", "marketPriceDate"].forEach(
    (fieldName) => {
      if (form && form.elements && form.elements[fieldName]) {
        form.elements[fieldName].value = "";
      }
    }
  );
}

function clearBondFields() {
  [
    "bondIssuer",
    "bondDescription",
    "bondType",
    "bondCusip",
    "bondEntityOwner",
    "bondParValue",
    "bondPurchasePrice",
    "bondPurchaseDate",
    "bondCostBasis",
    "bondCouponRate",
    "bondCouponFrequency",
    "bondMaturityDate",
    "bondCallDate",
    "bondCallPrice",
    "bondCurrentPrice",
    "bondMarketPriceDate",
    "bondMarketValue",
    "bondYieldToMaturity",
    "bondYieldToCall",
    "bondCurrentYield",
    "bondCreditRating",
    "bondInsurer",
    "bondTaxStatus",
    "bondAccruedInterest",
    "realEstatePropertyName",
    "realEstateAddress",
    "realEstateCity",
    "realEstateState",
    "realEstateZip",
    "realEstateEntityOwner",
    "realEstatePropertyType",
    "realEstateOwnershipPercent",
    "realEstateOwnershipNotes",
    "realEstateAcquisitionDate",
    "realEstatePurchasePrice",
    "realEstateCostBasis",
    "realEstateAppraisedValue",
    "realEstateAppraisalDate",
    "realEstateAppraiser",
    "realEstateAppraisalDocument",
    "realEstateInternalValueOverride",
    "realEstateInternalValueDate",
    "realEstateDebt",
    "realEstateLoanLender",
    "realEstateDebtInterestRate",
    "realEstateDebtMaturityDate",
    "realEstateDebtService",
    "realEstateLoanNotes",
    "realEstateNoi",
    "realEstateRevenue",
    "realEstateCapRate",
    "realEstateNoiMargin",
    "realEstateOccupancy",
    "realEstateSquareFootage",
    "realEstateAcreage",
    "realEstateUnits",
    "realEstatePropertyTaxes",
    "realEstateInsurance",
    "realEstateOtherExpenses",
    "realEstateOperatingNotes"
  ].forEach((fieldName) => {
    if (form && form.elements && form.elements[fieldName]) {
      form.elements[fieldName].value = "";
    }
  });
}

function clearRealEstateFields() {
  [
    "realEstatePropertyName",
    "realEstateAddress",
    "realEstateCity",
    "realEstateState",
    "realEstateZip",
    "realEstateEntityOwner",
    "realEstatePropertyType",
    "realEstateOwnershipPercent",
    "realEstateOwnershipNotes",
    "realEstateAcquisitionDate",
    "realEstatePurchasePrice",
    "realEstateCostBasis",
    "realEstateAppraisedValue",
    "realEstateAppraisalDate",
    "realEstateAppraiser",
    "realEstateAppraisalDocument",
    "realEstateInternalValueOverride",
    "realEstateInternalValueDate",
    "realEstateDebt",
    "realEstateLoanLender",
    "realEstateDebtInterestRate",
    "realEstateDebtMaturityDate",
    "realEstateDebtService",
    "realEstateLoanNotes",
    "realEstateNoi",
    "realEstateRevenue",
    "realEstateCapRate",
    "realEstateNoiMargin",
    "realEstateOccupancy",
    "realEstateSquareFootage",
    "realEstateAcreage",
    "realEstateUnits",
    "realEstatePropertyTaxes",
    "realEstateInsurance",
    "realEstateOtherExpenses",
    "realEstateOperatingNotes"
  ].forEach((fieldName) => {
    if (form && form.elements && form.elements[fieldName]) {
      form.elements[fieldName].value = "";
    }
  });
}

function updateStockDetailsVisibility(options = {}) {
  if (!stockDetailsPanel || !form || !form.elements || !form.elements.assetType) {
    return;
  }

  const showStockDetails = isStockAssetType(form.elements.assetType.value);
  const publicStockDetails = isPublicStockAssetType(form.elements.assetType.value);
  const cashDetails = isCashAssetType(form.elements.assetType.value);
  const bondDetails = isBondAssetType(form.elements.assetType.value);
  const realEstateDetails = isRealEstateAssetType(form.elements.assetType.value);
  stockDetailsPanel.classList.toggle("hidden", !showStockDetails);
  if (cashDetailsPanel) {
    cashDetailsPanel.classList.toggle("hidden", !cashDetails);
  }
  if (bondDetailsPanel) {
    bondDetailsPanel.classList.toggle("hidden", !bondDetails);
  }
  if (realEstateDetailsPanel) {
    realEstateDetailsPanel.classList.toggle("hidden", !realEstateDetails);
  }
  if (!showStockDetails && options.clearHiddenFields) {
    clearStockFields();
  }
  if (!bondDetails && options.clearHiddenFields) {
    clearBondFields();
  }
  if (!realEstateDetails && options.clearHiddenFields) {
    clearRealEstateFields();
  }
  if (cashDetails) {
    syncCashPanelFromForm();
    syncCashFormFields();
  }
  if (bondDetails) {
    syncBondPanelFromForm();
    syncBondFormFields();
  }
  if (realEstateDetails) {
    syncRealEstatePanelFromForm();
    syncRealEstateFormFields();
  }
  ["valuationDate", "officialValue", "internalValue"].forEach((fieldName) => {
    if (form.elements[fieldName]) {
      form.elements[fieldName].readOnly = publicStockDetails || cashDetails || bondDetails || realEstateDetails;
    }
  });
  if (form.elements.exitValue) {
    form.elements.exitValue.readOnly = cashDetails;
  }
  if (valuationHelperText) {
    valuationHelperText.textContent = cashDetails
      ? "For Cash, balance date drives valuation date and current balance drives official and internal value. Cash does not create IRR cash flows."
      : bondDetails
        ? "For Fixed Income, market price date drives valuation date and market value drives official and internal value. Exit value stays manual."
        : realEstateDetails
          ? "For Real Estate, appraisal date drives valuation date and net equity drives official and internal value. Exit value stays manual."
          : publicStockDetails
            ? "For Public Stocks, valuation date, official value, and internal value are driven by share count and current market price. Exit value stays manual."
            : "Use the latest valuation date when you update official, internal, or exit marks.";
  }
  syncPublicStockFormValuation();
  updateBondValuePreview();
  updateRealEstateValuePreview();
  updateStockValuePreview();
}

function syncRealEstatePanelFromForm() {
  if (!form || !form.elements || !isRealEstateAssetType(form.elements.assetType.value)) {
    return;
  }
  if (realEstatePropertyNameField && !realEstatePropertyNameField.value) {
    realEstatePropertyNameField.value = form.elements.company ? form.elements.company.value : "";
  }
  if (realEstatePropertyTypeField && !realEstatePropertyTypeField.value) {
    realEstatePropertyTypeField.value = form.elements.stage ? form.elements.stage.value : "";
  }
  if (realEstateEntityOwnerField && !realEstateEntityOwnerField.value) {
    realEstateEntityOwnerField.value = form.elements.owner ? form.elements.owner.value : "";
  }
}

function syncRealEstateFormFields() {
  if (!form || !form.elements || !isRealEstateAssetType(form.elements.assetType.value)) {
    return;
  }
  if (form.elements.company && realEstatePropertyNameField) {
    form.elements.company.value = realEstatePropertyNameField.value;
  }
  if (form.elements.stage && realEstatePropertyTypeField) {
    form.elements.stage.value = realEstatePropertyTypeField.value;
  }
  if (form.elements.owner && realEstateEntityOwnerField) {
    form.elements.owner.value = realEstateEntityOwnerField.value;
  }
  if (form.elements.status && !form.elements.status.value) {
    form.elements.status.value = "Active";
  }

  const synced = applyRealEstateValuationSync({
    assetType: "Real Estate",
    amount: form.elements.amount ? form.elements.amount.value : "",
    status: form.elements.status ? form.elements.status.value : "",
    valuationDate: form.elements.valuationDate ? form.elements.valuationDate.value : "",
    officialValue: form.elements.officialValue ? form.elements.officialValue.value : "",
    internalValue: form.elements.internalValue ? form.elements.internalValue.value : "",
    ownershipPercent: form.elements.ownershipPercent ? form.elements.ownershipPercent.value : "",
    realEstatePropertyType: realEstatePropertyTypeField ? realEstatePropertyTypeField.value : "",
    realEstateEntityOwner: realEstateEntityOwnerField ? realEstateEntityOwnerField.value : "",
    realEstateOwnershipPercent: realEstateOwnershipPercentField ? realEstateOwnershipPercentField.value : "",
    realEstatePurchasePrice: realEstatePurchasePriceField ? realEstatePurchasePriceField.value : "",
    realEstateCostBasis: realEstateCostBasisField ? realEstateCostBasisField.value : "",
    realEstateAppraisedValue: realEstateAppraisedValueField ? realEstateAppraisedValueField.value : "",
    realEstateAppraisalDate: realEstateAppraisalDateField ? realEstateAppraisalDateField.value : "",
    realEstateInternalValueOverride: realEstateInternalValueOverrideField
      ? realEstateInternalValueOverrideField.value
      : "",
    realEstateDebt: realEstateDebtField ? realEstateDebtField.value : "",
    realEstateNoi: realEstateNoiField ? realEstateNoiField.value : "",
    realEstateRevenue: realEstateRevenueField ? realEstateRevenueField.value : ""
  });

  if (realEstateCapRateField) {
    realEstateCapRateField.value = synced.realEstateCapRate || "";
  }
  if (form.elements.realEstateCapRate) {
    form.elements.realEstateCapRate.value = synced.realEstateCapRate || "";
  }
  if (form.elements.realEstateNoiMargin) {
    form.elements.realEstateNoiMargin.value = synced.realEstateNoiMargin || "";
  }
  if (form.elements.amount) {
    form.elements.amount.value = synced.amount || "";
  }
  if (form.elements.valuationDate) {
    form.elements.valuationDate.value = synced.valuationDate || "";
  }
  if (form.elements.officialValue) {
    form.elements.officialValue.value = synced.officialValue || "";
  }
  if (form.elements.internalValue) {
    form.elements.internalValue.value = synced.internalValue || "";
  }
  if (form.elements.ownershipPercent) {
    form.elements.ownershipPercent.value = synced.ownershipPercent || "";
  }
}

function updateRealEstateValuePreview() {
  if (!realEstateValuePreview || !form || !form.elements || !isRealEstateAssetType(form.elements.assetType.value)) {
    return;
  }
  const metrics = getRealEstateMetrics({
    realEstateOwnershipPercent: realEstateOwnershipPercentField ? realEstateOwnershipPercentField.value : "",
    realEstateAppraisedValue: realEstateAppraisedValueField ? realEstateAppraisedValueField.value : "",
    realEstateDebt: realEstateDebtField ? realEstateDebtField.value : "",
    realEstateNoi: realEstateNoiField ? realEstateNoiField.value : "",
    realEstateRevenue: realEstateRevenueField ? realEstateRevenueField.value : "",
    realEstateInternalValueOverride: realEstateInternalValueOverrideField
      ? realEstateInternalValueOverrideField.value
      : ""
  });
  const internalValueText = metrics.hasInternalValueOverride
    ? ` • internal override ${formatMoney(metrics.internalValueOverride)}`
    : "";
  realEstateValuePreview.textContent =
    metrics.appraisedValue > 0
      ? `Gross ${formatMoney(metrics.appraisedValue)} • entity gross ${formatMoney(metrics.entityValue)} • entity debt ${formatMoney(metrics.entityDebt)} • net equity ${formatMoney(metrics.netEquity)} • LTV ${formatPercent(metrics.ltv)} • cap rate ${formatPercent(metrics.capRate)} • NOI margin ${formatPercent(metrics.noiMargin)}${internalValueText}`
      : "Net equity will calculate from appraised value, ownership, and debt.";
}

function syncBondPanelFromForm() {
  if (!form || !form.elements || !isBondAssetType(form.elements.assetType.value)) {
    return;
  }
  if (bondIssuerField && !bondIssuerField.value) {
    bondIssuerField.value = form.elements.company ? form.elements.company.value : "";
  }
  if (bondTypeField && !bondTypeField.value) {
    bondTypeField.value = form.elements.stage ? form.elements.stage.value : "";
  }
  if (bondEntityOwnerField && !bondEntityOwnerField.value) {
    bondEntityOwnerField.value = form.elements.owner ? form.elements.owner.value : "";
  }
}

function syncBondFormFields() {
  if (!form || !form.elements || !isBondAssetType(form.elements.assetType.value)) {
    return;
  }
  if (form.elements.company && bondIssuerField) {
    form.elements.company.value = bondIssuerField.value;
  }
  if (form.elements.stage && bondTypeField) {
    form.elements.stage.value = bondTypeField.value;
  }
  if (form.elements.owner && bondEntityOwnerField) {
    form.elements.owner.value = bondEntityOwnerField.value;
  }
  if (form.elements.amount && bondCostBasisField) {
    form.elements.amount.value = bondCostBasisField.value;
  }
  if (form.elements.status && !form.elements.status.value) {
    form.elements.status.value = "Active";
  }

  const synced = applyBondValuationSync({
    assetType: "Bond / Fixed Income",
    amount: form.elements.amount ? form.elements.amount.value : "",
    status: form.elements.status ? form.elements.status.value : "",
    valuationDate: form.elements.valuationDate ? form.elements.valuationDate.value : "",
    officialValue: form.elements.officialValue ? form.elements.officialValue.value : "",
    internalValue: form.elements.internalValue ? form.elements.internalValue.value : "",
    bondParValue: bondParValueField ? bondParValueField.value : "",
    bondPurchasePrice: bondPurchasePriceField ? bondPurchasePriceField.value : "",
    bondCostBasis: bondCostBasisField ? bondCostBasisField.value : "",
    bondCouponRate: bondCouponRateField ? bondCouponRateField.value : "",
    bondCurrentPrice: bondCurrentPriceField ? bondCurrentPriceField.value : "",
    bondMarketPriceDate: bondMarketPriceDateField ? bondMarketPriceDateField.value : ""
  });

  if (bondCostBasisField && synced.bondCostBasis && !bondCostBasisField.value) {
    bondCostBasisField.value = synced.bondCostBasis;
  }
  if (bondMarketValueField) {
    bondMarketValueField.value = synced.bondMarketValue || "";
  }
  if (bondCurrentYieldField) {
    bondCurrentYieldField.value = synced.bondCurrentYield || "";
  }
  if (form.elements.amount) {
    form.elements.amount.value = synced.amount || "";
  }
  if (form.elements.valuationDate) {
    form.elements.valuationDate.value = synced.valuationDate || "";
  }
  if (form.elements.officialValue) {
    form.elements.officialValue.value = synced.officialValue || "";
  }
  if (form.elements.internalValue) {
    form.elements.internalValue.value = synced.internalValue || "";
  }
}

function updateBondValuePreview() {
  if (!bondValuePreview || !form || !form.elements || !isBondAssetType(form.elements.assetType.value)) {
    return;
  }
  const metrics = getBondMetrics({
    bondParValue: bondParValueField ? bondParValueField.value : "",
    bondPurchasePrice: bondPurchasePriceField ? bondPurchasePriceField.value : "",
    bondCostBasis: bondCostBasisField ? bondCostBasisField.value : "",
    bondCouponRate: bondCouponRateField ? bondCouponRateField.value : "",
    bondCurrentPrice: bondCurrentPriceField ? bondCurrentPriceField.value : ""
  });
  bondValuePreview.textContent =
    metrics.marketValue > 0
      ? `Market value ${formatMoney(metrics.marketValue)} • annual coupon ${formatMoney(metrics.annualCouponIncome)} • current yield ${formatPercent(metrics.currentYield)}`
      : "Market value and current yield will calculate from par value, price, and coupon.";
}

function syncCashPanelFromForm() {
  if (!form || !form.elements || !isCashAssetType(form.elements.assetType.value)) {
    return;
  }
  if (cashAccountNameField) {
    cashAccountNameField.value = form.elements.company ? form.elements.company.value : "";
  }
  if (cashInstitutionField) {
    cashInstitutionField.value = form.elements.owner ? form.elements.owner.value : "";
  }
  if (cashAccountTypeField) {
    cashAccountTypeField.value = form.elements.stage ? form.elements.stage.value : "";
  }
  if (cashBalanceField) {
    cashBalanceField.value = form.elements.amount ? form.elements.amount.value : "";
  }
  if (cashBalanceDateField) {
    cashBalanceDateField.value = form.elements.valuationDate ? form.elements.valuationDate.value : "";
  }
}

function syncCashFormFields() {
  if (!form || !form.elements || !isCashAssetType(form.elements.assetType.value)) {
    return;
  }
  if (form.elements.company && cashAccountNameField) {
    form.elements.company.value = cashAccountNameField.value;
  }
  if (form.elements.owner && cashInstitutionField) {
    form.elements.owner.value = cashInstitutionField.value;
  }
  if (form.elements.stage && cashAccountTypeField) {
    form.elements.stage.value = cashAccountTypeField.value;
  }
  if (form.elements.amount && cashBalanceField) {
    form.elements.amount.value = cashBalanceField.value;
  }
  if (form.elements.valuationDate && cashBalanceDateField) {
    form.elements.valuationDate.value = cashBalanceDateField.value;
  }
  if (form.elements.status) {
    form.elements.status.value = "Active";
  }
  const synced = applyCashValuationSync({
    assetType: "Cash",
    amount: form.elements.amount ? form.elements.amount.value : "",
    valuationDate: form.elements.valuationDate ? form.elements.valuationDate.value : "",
    status: "Active"
  });
  if (form.elements.officialValue) {
    form.elements.officialValue.value = synced.officialValue || "";
  }
  if (form.elements.internalValue) {
    form.elements.internalValue.value = synced.internalValue || "";
  }
  if (form.elements.exitValue) {
    form.elements.exitValue.value = "";
  }
}

function syncPublicStockFormValuation() {
  if (!form || !form.elements || !isPublicStockAssetType(form.elements.assetType.value)) {
    return;
  }

  const previewInvestment = {
    assetType: "Public Stock",
    shareCount: form.elements.shareCount ? form.elements.shareCount.value : "",
    marketPrice: form.elements.marketPrice ? form.elements.marketPrice.value : "",
    marketPriceDate: form.elements.marketPriceDate ? form.elements.marketPriceDate.value : ""
  };
  const syncedValuation = getPublicStockSyncedValuation(previewInvestment);
  if (!syncedValuation) {
    return;
  }

  if (form.elements.valuationDate) {
    form.elements.valuationDate.value = syncedValuation.valuationDate;
  }
  if (form.elements.officialValue) {
    form.elements.officialValue.value = syncedValuation.officialValue;
  }
  if (form.elements.internalValue) {
    form.elements.internalValue.value = syncedValuation.internalValue;
  }
}

function updateStockValuePreview() {
  if (!stockValuePreview || !form || !form.elements) {
    return;
  }
  syncPublicStockFormValuation();

  const previewInvestment = {
    amount: form.elements.amount ? form.elements.amount.value : "",
    shareCount: form.elements.shareCount ? form.elements.shareCount.value : "",
    costBasisPerShare: form.elements.costBasisPerShare ? form.elements.costBasisPerShare.value : "",
    marketPrice: form.elements.marketPrice ? form.elements.marketPrice.value : ""
  };
  const marketValue = getStockMarketValue(previewInvestment);
  const costBasis = getStockCostBasis(previewInvestment);
  const gainLoss = getStockGainLoss(previewInvestment);
  stockValuePreview.textContent = marketValue
    ? `Market value ${formatMoney(marketValue)}${costBasis ? ` • Cost basis ${formatMoney(costBasis)} • Gain/loss ${formatMoney(gainLoss)}` : ""}`
    : "Market value will calculate from shares and current price.";
}

async function fetchStockQuoteForForm() {
  if (!form || !form.elements || !form.elements.ticker) {
    return;
  }

  const ticker = String(form.elements.ticker.value || "").trim().toUpperCase();
  if (!ticker) {
    if (stockQuoteMessage) {
      stockQuoteMessage.textContent = "Enter a ticker first.";
    }
    return;
  }

  if (fetchStockQuoteButton) {
    fetchStockQuoteButton.disabled = true;
    fetchStockQuoteButton.textContent = "Updating...";
  }
  if (stockQuoteMessage) {
    stockQuoteMessage.textContent = `Looking up ${ticker}...`;
  }

  try {
    const quote = await fetchJson(`/api/stock-quote?ticker=${encodeURIComponent(ticker)}`);
    if (form.elements.marketPrice) {
      form.elements.marketPrice.value = normalizeMoneyString(String(quote.price || ""), 6);
    }
    if (form.elements.marketPriceDate) {
      form.elements.marketPriceDate.value = quote.priceDate || "";
    }
    if (form.elements.exchange && quote.exchangeName && !form.elements.exchange.value) {
      form.elements.exchange.value = quote.exchangeName;
    }
    updateStockValuePreview();
    if (stockQuoteMessage) {
      stockQuoteMessage.textContent = `Updated ${quote.symbol || ticker} at ${formatMoney(quote.price)}${quote.priceDate ? ` on ${quote.priceDate}` : ""}.`;
    }
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      if (stockQuoteMessage) {
        stockQuoteMessage.textContent = "Your session expired. Please sign in again.";
      }
      return;
    }

    if (stockQuoteMessage) {
      stockQuoteMessage.textContent = error.message || "Stock price could not be loaded.";
    }
  } finally {
    if (fetchStockQuoteButton) {
      fetchStockQuoteButton.disabled = false;
      fetchStockQuoteButton.textContent = "Update price from ticker";
    }
  }
}

function formatPercent(value) {
  if (!Number.isFinite(value)) {
    return "N/A";
  }

  return `${(value * 100).toFixed(1)}%`;
}

function formatTurns(value) {
  if (!Number.isFinite(value)) {
    return "N/A";
  }

  return `${value.toFixed(2)}x`;
}

function parseDateValue(value, fallback) {
  const text = String(value || "").trim();
  if (!text) {
    return fallback || null;
  }

  const parsed = new Date(text);
  return Number.isNaN(parsed.getTime()) ? fallback || null : parsed;
}

function yearFraction(startDate, endDate) {
  return (endDate.getTime() - startDate.getTime()) / (365 * 24 * 60 * 60 * 1000);
}

function getLatestCashFlowDate(cashFlows) {
  return (Array.isArray(cashFlows) ? cashFlows : []).reduce((latest, cashFlow) => {
    if (!(cashFlow.date instanceof Date) || !Number.isFinite(cashFlow.date.getTime())) {
      return latest;
    }

    return !latest || cashFlow.date > latest ? cashFlow.date : latest;
  }, null);
}

function isTerminalMarkAfterCashFlows(cashFlows, terminalMark) {
  if (!terminalMark || !terminalMark.date) {
    return false;
  }

  const latestCashFlowDate = getLatestCashFlowDate(cashFlows);
  return !latestCashFlowDate || terminalMark.date >= latestCashFlowDate;
}

function xnpv(rate, cashFlows) {
  const firstDate = cashFlows[0].date;
  return cashFlows.reduce(
    (sum, cashFlow) =>
      sum + cashFlow.amount / Math.pow(1 + rate, yearFraction(firstDate, cashFlow.date)),
    0
  );
}

function dxnpv(rate, cashFlows) {
  const firstDate = cashFlows[0].date;
  return cashFlows.reduce((sum, cashFlow) => {
    const fraction = yearFraction(firstDate, cashFlow.date);
    if (fraction === 0) {
      return sum;
    }

    return sum - (fraction * cashFlow.amount) / Math.pow(1 + rate, fraction + 1);
  }, 0);
}

function bisectXirrRoot(cashFlows, low, high) {
  let lowValue = xnpv(low, cashFlows);
  let highValue = xnpv(high, cashFlows);

  if (Math.abs(lowValue) < 1e-7) {
    return low;
  }
  if (Math.abs(highValue) < 1e-7) {
    return high;
  }
  if (lowValue * highValue > 0) {
    return null;
  }

  for (let iteration = 0; iteration < 80; iteration += 1) {
    const mid = (low + high) / 2;
    const midValue = xnpv(mid, cashFlows);
    if (Math.abs(midValue) < 1e-7) {
      return mid;
    }

    if (lowValue * midValue <= 0) {
      high = mid;
      highValue = midValue;
    } else {
      low = mid;
      lowValue = midValue;
    }
  }

  return (low + high) / 2;
}

function findXirrByBrackets(cashFlows) {
  const guesses = [
    -0.9999, -0.95, -0.75, -0.5, -0.25, -0.1, -0.05, 0, 0.05, 0.1, 0.15, 0.25,
    0.5, 0.75, 1, 1.5, 2, 3, 5, 10, 25, 50, 100, 250, 1000
  ];
  const roots = [];

  for (let index = 0; index < guesses.length - 1; index += 1) {
    const low = guesses[index];
    const high = guesses[index + 1];
    const lowValue = xnpv(low, cashFlows);
    const highValue = xnpv(high, cashFlows);
    if (!Number.isFinite(lowValue) || !Number.isFinite(highValue)) {
      continue;
    }

    if (Math.abs(lowValue) < 1e-7) {
      roots.push(low);
      continue;
    }

    if (lowValue * highValue <= 0) {
      const root = bisectXirrRoot(cashFlows, low, high);
      if (Number.isFinite(root)) {
        roots.push(root);
      }
    }
  }

  const uniqueRoots = roots.filter(
    (root, index) => roots.findIndex((candidate) => Math.abs(candidate - root) < 1e-6) === index
  );
  return uniqueRoots.sort((left, right) => Math.abs(left - 0.15) - Math.abs(right - 0.15))[0] ?? null;
}

function calculateXirr(cashFlows) {
  if (!Array.isArray(cashFlows) || cashFlows.length < 2) {
    return null;
  }

  const sorted = cashFlows
    .filter((cashFlow) => cashFlow.date instanceof Date && Number.isFinite(cashFlow.amount))
    .sort((left, right) => left.date - right.date);

  const hasNegative = sorted.some((cashFlow) => cashFlow.amount < 0);
  const hasPositive = sorted.some((cashFlow) => cashFlow.amount > 0);
  if (sorted.length < 2 || !hasNegative || !hasPositive) {
    return null;
  }

  let rate = 0.15;
  for (let index = 0; index < 50; index += 1) {
    const value = xnpv(rate, sorted);
    const derivative = dxnpv(rate, sorted);
    if (Math.abs(value) < 1e-7) {
      return rate;
    }

    if (!Number.isFinite(derivative) || Math.abs(derivative) < 1e-10) {
      break;
    }

    const nextRate = rate - value / derivative;
    if (!Number.isFinite(nextRate) || nextRate <= -0.9999 || nextRate > 1000) {
      break;
    }

    rate = nextRate;
  }

  return findXirrByBrackets(sorted);
}

function pickLatestNumericValue(updates, fieldName) {
  const sorted = [...updates].sort((left, right) => {
    const rightDate = parseDateValue(right.valuationDate, parseDateValue(right.createdAt, new Date(0)));
    const leftDate = parseDateValue(left.valuationDate, parseDateValue(left.createdAt, new Date(0)));
    return rightDate - leftDate;
  });

  for (const update of sorted) {
    const amount = toNumber(update[fieldName]);
    if (amount > 0) {
      return {
        value: amount,
        date: parseDateValue(update.valuationDate, parseDateValue(update.createdAt, new Date()))
      };
    }
  }

  return { value: 0, date: parseDateValue(sorted[0] && sorted[0].createdAt, new Date()) };
}

function buildPerformanceInputs(updates) {
  const updateActivities = updates.map((update) => {
    const pipelineUpdate =
      isPipelineStatus(update.status) || isPipelineStatus(update.stage);
    const activityRows = isCashInvestment(update) || isBondInvestment(update) || isRealEstateInvestment(update)
      ? []
      : normalizeCapitalActivityRows(
          update.capitalActivity && update.capitalActivity.length
            ? update.capitalActivity
            : buildLegacyCapitalActivityRows(update)
        );

    return {
      update,
      pipelineUpdate,
      activities: activityRows.map((activity) => ({
        ...activity,
        fallbackDate: parseDateValue(update.createdAt, null)
      }))
    };
  });

  const reconciliationOverride = updateActivities.find(({ activities }) =>
    activities.some((activity) => {
      const type = String(activity.type || "").toLowerCase();
      const notes = String(activity.notes || "").trim();
      return (
        (type.includes("capital call") ||
          type.includes("investment amount") ||
          type.includes("fee")) &&
        notes === "Updated from entity reconciliation"
      );
    })
  );

  const normalizedActivities = updateActivities.flatMap(({ update, pipelineUpdate, activities }) => {
    if (!reconciliationOverride || reconciliationOverride.update.id === update.id) {
      return activities.filter(
        (activity) => !(pipelineUpdate && isContributionCapitalType(activity.type))
      );
    }

    return activities.filter((activity) => {
      if (pipelineUpdate && isContributionCapitalType(activity.type)) {
        return false;
      }

      return !isContributionCapitalType(activity.type);
    });
  });

  const hasActualCalledCapital = normalizedActivities.some((activity) => {
    const type = String(activity.type || "").toLowerCase();
    return type.includes("capital call") || type.includes("fee");
  });
  const committedCapital = normalizedActivities.reduce((sum, activity) => {
    const amount = toNumber(activity.amount);
    return isCommittedCapitalType(activity.type) ? sum + amount : sum;
  }, 0);

  const effectiveActivities = normalizedActivities.filter((activity) => {
    const type = String(activity.type || "").toLowerCase();
    if (isCommittedCapitalType(type)) {
      return false;
    }
    if (activity.legacyFallback && type.includes("investment amount")) {
      return false;
    }
    if (hasActualCalledCapital && type.includes("investment amount")) {
      return false;
    }

    return true;
  });

  const investedCapital = effectiveActivities.reduce((sum, activity) => {
    const amount = toNumber(activity.amount);
    return isContributionCapitalType(activity.type) ? sum + amount : sum;
  }, 0);
  const distributions = effectiveActivities.reduce((sum, activity) => {
    const type = String(activity.type || "").toLowerCase();
    const amount = toNumber(activity.amount);
    return !type.includes("capital call") &&
      !isCommittedCapitalType(type) &&
      !type.includes("investment amount") &&
      !type.includes("fee")
      ? sum + amount
      : sum;
  }, 0);
  const officialMark = pickLatestNumericValue(updates, "officialValue");
  const internalMark = pickLatestNumericValue(updates, "internalValue");
  const exitMark = pickLatestNumericValue(updates, "exitValue");

  const baseCashFlows = [];
  effectiveActivities.forEach((activity) => {
    const amount = toNumber(activity.amount);
    const date = parseDateValue(activity.date, activity.fallbackDate);
    const type = String(activity.type || "").toLowerCase();

    if (!amount || !date) {
      return;
    }

    if (isContributionCapitalType(type)) {
      baseCashFlows.push({ date, amount: -amount });
      return;
    }

    baseCashFlows.push({ date, amount });
  });

  return {
    recordedCalls: effectiveActivities.reduce((sum,a)=>String(a.type).toLowerCase().includes("capital call") ? sum+toNumber(a.amount) : sum,0),
    isCashPosition: updates.some(isCashInvestment),
    isBondPosition: updates.some(isBondInvestment),
    isRealEstatePosition: updates.some(isRealEstateInvestment),
    committedCapital,
    investedCapital,
    distributions,
    officialMark,
    internalMark,
    exitMark,
    baseCashFlows
  };
}

function buildPerformanceView(baseCashFlows, terminalMark, investedCapital, distributions) {
  const terminalValue = terminalMark && terminalMark.value ? terminalMark.value : 0;
  const terminalDate = terminalMark && terminalMark.date ? terminalMark.date : null;
  const cashFlows = [...baseCashFlows];
  if (terminalValue > 0 && terminalDate && isTerminalMarkAfterCashFlows(baseCashFlows, terminalMark)) {
    cashFlows.push({ date: terminalDate, amount: terminalValue });
  }

  return {
    xirr: calculateXirr(cashFlows),
    moic:
      investedCapital > 0 ? (distributions + terminalValue) / investedCapital : null
  };
}

function buildCompanyPerformance(updates) {
  const {
    committedCapital,
    investedCapital,
    distributions,
    officialMark,
    internalMark,
    exitMark,
    baseCashFlows
  } = buildPerformanceInputs(updates);

  return {
    committedCapital,
    investedCapital,
    distributions,
    officialValue: officialMark.value,
    internalValue: internalMark.value,
    exitValue: exitMark.value,
    official: buildPerformanceView(baseCashFlows, officialMark, investedCapital, distributions),
    internal: buildPerformanceView(baseCashFlows, internalMark, investedCapital, distributions),
    exit: buildPerformanceView(baseCashFlows, exitMark, investedCapital, distributions)
  };
}

function getCompanyCollections(investments) {
  if (allCompanies.length) {
    return allCompanies
      .flatMap((company) => {
        const groupedUpdates = new Map();

        (company.updates || []).forEach((investment) => {
          const key = getInvestmentPositionKey(investment);
          if (!key) {
            return;
          }

          if (!groupedUpdates.has(key)) {
            groupedUpdates.set(key, []);
          }

          groupedUpdates.get(key).push(investment);
        });

        return Array.from(groupedUpdates.entries()).map(([key, updates]) => {
          const sortedUpdates = [...updates].sort(
            (left, right) => new Date(right.createdAt) - new Date(left.createdAt)
          );
          const latest = sortedUpdates[0];
          const sameEntity = (row) =>
            normalizeEntityName(row && row.entity) === normalizeEntityName(latest.entity);

          return {
            key,
            companyKey: company.companyKey,
            latest,
            updates: sortedUpdates,
            tasks: (company.tasks || []).filter(sameEntity),
            documents: (company.documents || []).filter(
              (document) => !document.entity || sameEntity(document)
            ),
            researchEntries: (company.researchEntries || []).filter(
              (entry) => !entry.entity || sameEntity(entry)
            ),
            capitalActivities: (company.capitalActivities || []).filter(
              (entry) => !entry.entity || sameEntity(entry)
            ),
            followOnHistory: (company.followOnHistory || []).filter(
              (entry) => !entry.entity || sameEntity(entry)
            ),
            decisionLog: (company.decisionLog || []).filter(
              (entry) => !entry.entity || sameEntity(entry)
            ),
            reportUpdates: (company.reportUpdates || []).filter(
              (entry) => !entry.entity || sameEntity(entry)
            ),
            valuationHistory: (company.valuationHistory || []).filter(
              (entry) => !entry.entity || sameEntity(entry)
            ),
            ownershipHistory: (company.ownershipHistory || []).filter(
              (entry) => !entry.entity || sameEntity(entry)
            ),
            performance: buildCompanyPerformance(sortedUpdates)
          };
        });
      })
      .filter((company) => company.latest);
  }

  const grouped = new Map();

  investments.forEach((investment) => {
    const key = getInvestmentPositionKey(investment);
    if (!key) {
      return;
    }

    if (!grouped.has(key)) {
      grouped.set(key, []);
    }

    grouped.get(key).push(investment);
  });

  return Array.from(grouped.entries())
    .map(([key, updates]) => {
      const sortedUpdates = [...updates].sort(
        (left, right) => new Date(right.createdAt) - new Date(left.createdAt)
      );
      return {
        key,
        latest: sortedUpdates[0],
        updates: sortedUpdates,
        performance: buildCompanyPerformance(sortedUpdates)
      };
    })
    .filter((company) => company.latest);
}

function buildAggregatePerformance(companyCollections) {
  const companyInputs = companyCollections.map((company) => ({
    company,
    inputs: buildPerformanceInputs(company.updates)
  }));

  const reportedAmount = calculateReportedAmountTotal(companyInputs);
  const investedCapital = companyInputs.reduce(
    (sum, { inputs }) => sum + inputs.investedCapital,
    0
  );
  const distributions = companyInputs.reduce(
    (sum, { inputs }) => sum + inputs.distributions,
    0
  );
  const officialValue = companyInputs.reduce(
    (sum, { inputs }) => sum + inputs.officialMark.value,
    0
  );
  const internalValue = companyInputs.reduce(
    (sum, { inputs }) => sum + inputs.internalMark.value,
    0
  );
  const exitValue = companyInputs.reduce(
    (sum, { inputs }) => sum + inputs.exitMark.value,
    0
  );

  const buildAggregateView = (markName) => {
    const cashFlows = [];
    let terminalTotal = 0;

    companyInputs.forEach(({ inputs }) => {
      if (inputs.isCashPosition || inputs.isBondPosition || inputs.isRealEstatePosition) {
        return;
      }
      cashFlows.push(...inputs.baseCashFlows);
      const terminalMark = inputs[markName];
      if (
        terminalMark.value > 0 &&
        terminalMark.date &&
        isTerminalMarkAfterCashFlows(inputs.baseCashFlows, terminalMark)
      ) {
        cashFlows.push({ date: terminalMark.date, amount: terminalMark.value });
        terminalTotal += terminalMark.value;
      }
    });

    return {
      xirr: calculateXirr(cashFlows),
      moic:
        investedCapital > 0 ? (distributions + terminalTotal) / investedCapital : null
    };
  };

  return {
    reportedAmount,
    investedCapital,
    distributions,
    officialValue,
    internalValue,
    exitValue,
    official: buildAggregateView("officialMark"),
    internal: buildAggregateView("internalMark"),
    exit: buildAggregateView("exitMark")
  };
}

function calculateReportedAmountTotal(companyInputs) {
  return companyInputs.reduce((sum, { company }) => {
    const latest = company && company.latest ? company.latest : null;
    const latestStatus = String((latest && latest.status) || "").trim();
    const latestReportedAmount = toNumber(latest && latest.amount);
    const includeInReportedAmount = isCommittedStatus(latestStatus);

    return includeInReportedAmount ? sum + latestReportedAmount : sum;
  }, 0);
}

function isCommittedStatus(status) {
  return ["Approved", "Closed / Archived"].includes(normalizeStatusName(status));
}

function isEntityPerformanceStatus(status) {
  return [
    "Approved",
    "Funded",
    "Active",
    "Partially Realized",
    "Realized",
    "Written Off",
    "Closed / Archived"
  ].includes(normalizeStatusName(status));
}

function isPipelineStatus(status) {
  return ["New Lead", "Under Review"].includes(normalizeStatusName(status));
}

function isPipelineRow(row) {
  return (
    isPipelineStatus(row && row.latest && row.latest.status) ||
    isPipelineStatus(row && row.latest && row.latest.stage)
  );
}

function buildEntityRows(investments, entity) {
  const normalizedEntity = normalizeEntityName(entity);
  return getCompanyCollections(investments)
    .filter((company) => {
      if (!normalizedEntity) {
        return true;
      }

      return normalizeEntityName(company.latest.entity) === normalizedEntity;
    })
    .map((company) => {
      const performance = company.performance || buildCompanyPerformance(company.updates);
      const status = normalizeStatusName(company.latest && company.latest.status);
      const reportedAmount = toNumber(company.latest && company.latest.amount);
      const includeReportedAmount = isCommittedStatus(status);
      const includeInEntityPerformance = isEntityPerformanceStatus(status);

      return {
        company,
        latest: company.latest,
        performance,
        reportedAmount,
        includedReportedAmount: includeReportedAmount ? reportedAmount : 0,
        includeReportedAmount,
        includeInEntityPerformance
      };
    });
}

function sumEntityRows(rows, selector) {
  return rows.reduce((sum, row) => sum + selector(row), 0);
}

function buildEntityRowTotals(rows) {
  const includedRows = rows.filter((row) => row.includeInEntityPerformance);
  const entityCompanies = includedRows.map((row) => row.company);
  const aggregatePerformance = buildAggregatePerformance(entityCompanies);

  return {
    reportedAmount: sumEntityRows(includedRows, (row) => row.includedReportedAmount),
    investedCapital: sumEntityRows(includedRows, (row) => row.performance.investedCapital),
    distributions: sumEntityRows(includedRows, (row) => row.performance.distributions),
    officialValue: sumEntityRows(includedRows, (row) => row.performance.officialValue),
    internalValue: sumEntityRows(includedRows, (row) => row.performance.internalValue),
    exitValue: sumEntityRows(includedRows, (row) => row.performance.exitValue),
    official: aggregatePerformance.official,
    internal: aggregatePerformance.internal,
    exit: aggregatePerformance.exit
  };
}

function buildEntityCashFlowAuditRows(rows, markName = "internalMark") {
  return rows
    .filter((row) => row.includeInEntityPerformance)
    .flatMap((row) => {
      const companyName = row.latest && row.latest.company ? row.latest.company : "Unnamed investment";
      const inputs = buildPerformanceInputs(row.company.updates);
      const cashFlowRows = inputs.baseCashFlows.map((cashFlow) => ({
        company: companyName,
        date: cashFlow.date,
        type: cashFlow.amount < 0 ? "Contribution" : "Distribution",
        amount: cashFlow.amount,
        includedInXirr: true
      }));
      if (inputs.isCashPosition || inputs.isBondPosition || inputs.isRealEstatePosition) {
        return cashFlowRows;
      }
      const terminalMark = inputs[markName];
      const terminalIncluded =
        terminalMark &&
        terminalMark.value > 0 &&
        terminalMark.date &&
        isTerminalMarkAfterCashFlows(inputs.baseCashFlows, terminalMark);

      if (terminalMark && terminalMark.value > 0 && terminalMark.date) {
        cashFlowRows.push({
          company: companyName,
          date: terminalMark.date,
          type: "Terminal NAV",
          amount: terminalMark.value,
          includedInXirr: terminalIncluded
        });
      }

      return cashFlowRows;
    })
    .sort((left, right) => {
      const dateDelta = (left.date || new Date(0)) - (right.date || new Date(0));
      if (dateDelta) {
        return dateDelta;
      }

      return left.company.localeCompare(right.company);
    });
}

function csvEscape(value) {
  const text = String(value === null || value === undefined ? "" : value);
  if (/[",\n\r]/.test(text)) {
    return `"${text.replace(/"/g, '""')}"`;
  }

  return text;
}

function downloadTextFile(filename, content, mimeType = "text/csv;charset=utf-8") {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function buildReconciliationCsv() {
  const headers = [
    "Entity",
    "Company",
    "Stage",
    "Status",
    "Owner",
    "Reported amount field",
    "Included committed capital",
    "Included in committed total?",
    "Called capital",
    "Official NAV",
    "Internal NAV",
    "Latest update date",
    "Latest update id"
  ];
  const rows = [];
  const entities = Array.from(
    new Set(
      configuredEntities
        .concat(
          getCompanyCollections(allInvestments)
            .map((company) => normalizeEntityName(company.latest.entity))
            .filter(Boolean)
        )
        .map(normalizeEntityName)
    )
  ).filter(Boolean);

  entities.forEach((entity) => {
    const entityRows = buildEntityRows(allInvestments, entity).sort((left, right) =>
      String(left.latest.company || "").localeCompare(String(right.latest.company || ""), undefined, {
        sensitivity: "base"
      })
    );

    entityRows.forEach((row) => {
      rows.push([
        entity,
        row.latest.company || "",
        row.latest.stage || "",
        normalizeStatusName(row.latest.status) || "",
        row.latest.owner || "",
        row.reportedAmount,
        row.includedReportedAmount,
        row.includeReportedAmount ? "Yes" : "No",
        row.performance.investedCapital,
        row.performance.officialValue,
        row.performance.internalValue,
        row.latest.updatedAt || row.latest.createdAt || "",
        row.latest.id || ""
      ]);
    });

    const totals = buildEntityRowTotals(entityRows);
    rows.push([
      entity,
      "SUBTOTAL",
      "",
      "",
      "",
      "",
      totals.reportedAmount,
      "",
      totals.investedCapital,
      totals.officialValue,
      totals.internalValue,
      "",
      ""
    ]);
  });

  return [headers, ...rows].map((row) => row.map(csvEscape).join(",")).join("\n");
}

function buildCompanyPerformanceMap(investments) {
  const grouped = new Map();

  investments.forEach((investment) => {
    const key = getInvestmentPositionKey(investment);
    if (!key) {
      return;
    }

    if (!grouped.has(key)) {
      grouped.set(key, []);
    }
    grouped.get(key).push(investment);
  });

  const performanceMap = new Map();
  grouped.forEach((updates, key) => {
    performanceMap.set(key, buildCompanyPerformance(updates));
  });

  return performanceMap;
}

function buildEntityPerformanceMap(investments) {
  const performanceMap = new Map();
  const companyCollections = getCompanyCollections(investments);
  const entityList = Array.from(
    new Set(
      configuredEntities
        .concat(
          companyCollections.map((company) => normalizeEntityName(company.latest.entity)).filter(Boolean)
        )
        .map(normalizeEntityName)
    )
  ).filter(Boolean);

  entityList.forEach((entity) => {
    const entityCompanies = companyCollections.filter(
      (company) =>
        normalizeEntityName(company.latest.entity) === normalizeEntityName(entity) &&
        isEntityPerformanceStatus(company.latest.status)
    );
    performanceMap.set(entity, buildAggregatePerformance(entityCompanies));
  });

  return performanceMap;
}

function buildDashboardCards(investments) {
  const companySummaries = getCompanyCollections(investments);
  const allEntityRows = buildEntityRows(investments);
  const performanceRows = allEntityRows.filter(
    (row) => row && row.includeInEntityPerformance
  );
  const qualityAlerts = buildDataQualityAlerts();
  const pipelineRows = allEntityRows.filter(isPipelineRow);
  const openCount = pipelineRows.length;
  const openPipelineAmount = sumEntityRows(pipelineRows, (row) => row.reportedAmount);
  const approvedCount = companySummaries.filter((summary) =>
    statusEquals(summary.latest && summary.latest.status, "Approved")
  ).length;
  const openReminderCount = isDashboardViewer()
    ? Number(digestStatus.openReminderCount || 0)
    : allTasks.filter(
        (task) =>
          task.autoManaged &&
          task.sourceKind === "next-step" &&
          String(task.status || "").trim() !== "Completed"
      ).length;
  const totalCommittedCapital = sumEntityRows(
    performanceRows,
    (row) => row.includedReportedAmount
  );
  const totalInvestedCapital = sumEntityRows(
    performanceRows,
    (row) => row.performance.investedCapital
  );
  const officialNav = sumEntityRows(
    performanceRows,
    (row) => row.performance.officialValue
  );
  const internalNav = sumEntityRows(
    performanceRows,
    (row) => row.performance.internalValue
  );
  const updateRequestStats = buildUpdateRequestStats(investments);
  const publicStockRows = getPublicStockRows(investments).filter(isPublicStockRow);
  const savedPublicStockRows = publicStockRows.filter((investment) => !investment.isWatchlistOnly);
  const stockMarketValue = savedPublicStockRows.reduce((sum, investment) => sum + getStockMarketValue(investment), 0);
  const cashRows = getCashRows(investments);
  const totalCash = cashRows.reduce((sum, investment) => sum + getCashBalance(investment), 0);
  const fixedIncomeRows = getBondRows(investments);
  const fixedIncomeSummary = buildFixedIncomeSummary(fixedIncomeRows);
  const realEstateRows = getRealEstateRows(investments);
  const realEstateSummary = buildRealEstateSummary(realEstateRows);
  const totalUnfundedCommitments = Math.max(totalCommittedCapital - totalInvestedCapital, 0);
  const liquidityCoverage =
    totalUnfundedCommitments > 0 ? totalCash / totalUnfundedCommitments : null;
  const cashByEntityCards = getCashByEntity(investments).map(([entity, balance]) => ({
    label: `Cash - ${entity}`,
    value: formatMoney(balance),
    action: "cash"
  }));

  let cards = [
    { label: "Updates", value: String(investments.length), action: "portfolio" },
    { label: "Companies", value: String(companySummaries.length), action: "portfolio" },
    { label: "Pipeline deals", value: String(openCount), action: "pipeline" },
    {
      label: "Pipeline amount",
      value: formatMoney(openPipelineAmount),
      action: "pipeline"
    },
    {
      label: "Approved",
      value: String(approvedCount),
      action: "portfolio",
      status: "Approved"
    },
    { label: "Open reminders", value: String(openReminderCount), action: "tasks" },
    {
      label: "Update requests",
      value: `${updateRequestStats.sent} sent / ${updateRequestStats.awaiting} awaiting / ${updateRequestStats.followUp} follow-up`,
      action: "portfolio"
    },
    { label: "Public stocks", value: String(savedPublicStockRows.length), action: "public-stocks" },
    { label: "Stock market value", value: formatMoney(stockMarketValue), action: "public-stocks" },
    { label: "Fixed income positions", value: String(fixedIncomeRows.length), action: "fixed-income" },
    { label: "Fixed income market value", value: formatMoney(fixedIncomeSummary.marketValue), action: "fixed-income" },
    { label: "Real estate properties", value: String(realEstateRows.length), action: "real-estate" },
    { label: "Real estate net equity", value: formatMoney(realEstateSummary.netEquity), action: "real-estate" },
    { label: "Total cash", value: formatMoney(totalCash), action: "cash" },
    { label: "Total unfunded commitments", value: formatMoney(totalUnfundedCommitments), action: "portfolio" },
    { label: "Liquidity coverage", value: formatTurns(liquidityCoverage), action: "cash" },
    { label: "Data alerts", value: String(qualityAlerts.length), action: "quality" },
    { label: "Total committed capital", value: formatMoney(totalCommittedCapital), action: "portfolio" },
    { label: "Called capital", value: formatMoney(totalInvestedCapital), action: "portfolio" },
    { label: "Official NAV", value: formatMoney(officialNav), action: "portfolio" },
    { label: "Internal NAV", value: formatMoney(internalNav), action: "portfolio" }
  ];

  if (isDashboardViewer()) {
    cards = cards.filter((card) => !["Open reminders", "Data alerts"].includes(card.label));
  }

  const entityTotals = (configuredEntities.length ? configuredEntities.map(normalizeEntityName) : [])
    .map((entity) => ({
      label: entity,
      value: String(
        companySummaries.filter(
          (company) => normalizeEntityName(company.latest.entity) === normalizeEntityName(entity)
        ).length
      ),
      action: "entity",
      entity
    }));

  return cards.concat(cashByEntityCards, entityTotals);
}

function daysSinceDate(value) {
  const parsed = parseDateValue(value, null);
  if (!parsed) {
    return null;
  }

  return Math.floor((Date.now() - parsed.getTime()) / (24 * 60 * 60 * 1000));
}

function getEffectiveUpdateRequestStatus(investment) {
  const status = String((investment && investment.updateRequestStatus) || "").trim();
  if (status === "Requested") {
    const sentDaysAgo = daysSinceDate(investment && investment.lastUpdateRequestSentAt);
    if (sentDaysAgo !== null && sentDaysAgo >= 7) {
      return "Follow-up Needed";
    }
  }

  return status;
}

function buildUpdateRequestStats(investments) {
  const companySummaries = getCompanyCollections(investments);
  return companySummaries.reduce(
    (stats, company) => {
      const latest = company.latest || {};
      const status = getEffectiveUpdateRequestStatus(latest);
      if (latest.lastUpdateRequestSentAt || status) {
        stats.sent += 1;
      }
      if (status === "Requested") {
        stats.awaiting += 1;
      }
      if (status === "Follow-up Needed") {
        stats.followUp += 1;
      }
      return stats;
    },
    { sent: 0, awaiting: 0, followUp: 0 }
  );
}

function addQualityAlert(alerts, row, severity, title, detail) {
  const alertId =
    row.latest.id ||
    companyEntityKey(row.latest.company, row.latest.entity) ||
    `${companyKey(row.latest.company)}::${Date.now()}`;
  const alertKey = `${alertId}::${companyKey(title)}`;
  alerts.push({
    id: alertId,
    alertKey,
    company: row.latest.company || "Unnamed investment",
    entity: normalizeEntityName(row.latest.entity) || "No entity",
    severity,
    title,
    detail
  });
}

function buildDataQualityAlerts() {
  const alerts = [];
  const rows = buildEntityRows(allInvestments);

  rows.forEach((row) => {
    const latest = row.latest || {};
    const performance = row.performance || {};
    const normalizedStatus = normalizeStatusName(latest.status);
    const reportedAmount = row.reportedAmount;
    const calledCapital = performance.investedCapital || 0;
    const hasCommittedStatus = isCommittedStatus(normalizedStatus);
    const isPipeline = isPipelineRow(row);
    const staleValuationDays = daysSinceDate(latest.valuationDate);

    if (!latest.company) {
      addQualityAlert(alerts, row, "High", "Missing company name", "This row cannot be reconciled cleanly without a company name.");
    }

    if (!normalizeEntityName(latest.entity)) {
      addQualityAlert(
        alerts,
        row,
        "High",
        "Missing entity",
        "Assign this investment to Beaman Ventures, Lee Beaman, Lee Beaman IRA, Katherine Trust, or Natalie Trust."
      );
    }

    if (!normalizedStatus) {
      addQualityAlert(alerts, row, "High", "Missing status", "Choose a status so the app knows whether this belongs in pipeline, committed capital, or archive views.");
    }

    if (latest.status && normalizedStatus !== String(latest.status || "").trim()) {
      addQualityAlert(
        alerts,
        row,
        "Medium",
        "Legacy status wording",
        `This record uses "${latest.status}". Save it once as "${normalizedStatus}" to clean up filters and exports.`
      );
    }

    if (hasCommittedStatus && !reportedAmount) {
      addQualityAlert(alerts, row, "High", "Committed deal missing reported amount", "Approved or closed deals should have a reported amount for committed capital totals.");
    }

    if (isPipeline && !reportedAmount) {
      addQualityAlert(alerts, row, "Medium", "Pipeline deal missing amount", "Pipeline deals can stay open, but adding an expected amount makes the pipeline total useful.");
    }

    if (reportedAmount > 0 && calledCapital > reportedAmount) {
      addQualityAlert(
        alerts,
        row,
        "High",
        "Called capital exceeds committed capital",
        `${formatMoney(calledCapital)} called against ${formatMoney(reportedAmount)} committed.`
      );
    }

    if ((performance.officialValue > 0 || performance.internalValue > 0) && !latest.valuationDate) {
      addQualityAlert(alerts, row, "Medium", "Valuation date missing", "Add a valuation date so stale marks and XIRR timing are easier to audit.");
    } else if (staleValuationDays !== null && staleValuationDays > 180) {
      addQualityAlert(
        alerts,
        row,
        "Medium",
        "Valuation may be stale",
        `Latest valuation date is ${formatDisplayDate(latest.valuationDate)}, about ${staleValuationDays} days ago.`
      );
    }

    const performanceInputs = buildPerformanceInputs(row.company.updates);
    const latestCashFlowDate = getLatestCashFlowDate(performanceInputs.baseCashFlows);
    const valuationDate = parseDateValue(latest.valuationDate, null);
    if (
      latestCashFlowDate &&
      valuationDate &&
      latestCashFlowDate > valuationDate &&
      (performance.officialValue > 0 || performance.internalValue > 0)
    ) {
      addQualityAlert(
        alerts,
        row,
        "High",
        "Cash flow after valuation date",
        `Latest cash flow is ${formatDisplayDate(latestCashFlowDate)}, after the valuation date ${formatDisplayDate(valuationDate)}. Update the valuation date so XIRR can be calculated correctly.`
      );
    }

    if ((hasCommittedStatus || statusEquals(normalizedStatus, "Funded") || statusEquals(normalizedStatus, "Active")) && !latest.nextStep) {
      addQualityAlert(alerts, row, "Low", "No next step", "Add a next step if this investment needs an upcoming follow-up or valuation review.");
    }

    if ((hasCommittedStatus || statusEquals(normalizedStatus, "Funded") || statusEquals(normalizedStatus, "Active")) && !latest.contactName && !latest.contactEmail && !latest.contactPhone) {
      addQualityAlert(alerts, row, "Low", "Contact info missing", "Add the best contact for future updates.");
    }
  });

  const severityRank = { High: 0, Medium: 1, Low: 2 };
  return alerts
    .filter((alert) => !isAlertDismissed(alert.alertKey))
    .sort((left, right) => {
      const severityDelta = severityRank[left.severity] - severityRank[right.severity];
      if (severityDelta) {
        return severityDelta;
      }

      return left.company.localeCompare(right.company);
    });
}

function renderDashboard(investments) {
  const cards = buildDashboardCards(investments);
  const restrictedDashboardActions = new Set(["portfolio", "tasks", "quality"]);
  dashboardCards.innerHTML = cards
    .map(
      (card) => `
        <article
          class="dashboard-card"
          ${card.action && !(isDashboardViewer() && restrictedDashboardActions.has(card.action))
            ? `data-dashboard-action="${escapeHtml(card.action)}"`
            : ""}
          ${card.entity ? `data-entity="${escapeHtml(card.entity)}"` : ""}
          ${card.status ? `data-status="${escapeHtml(card.status)}"` : ""}
        >
          <p class="dashboard-label">${escapeHtml(card.label)}</p>
          <p class="dashboard-value">${escapeHtml(card.value)}</p>
        </article>
      `
    )
    .join("");

  const entityCards = Array.from(entityPerformanceMap.entries())
    .map(([entity]) => ({ entity, rows: buildEntityRows(allInvestments, entity) }))
    .filter(
      ({ entity }) =>
        !currentFilters().entity ||
        normalizeEntityName(currentFilters().entity) === normalizeEntityName(entity)
    );

  entityPerformanceCards.innerHTML = entityCards
    .map(
      ({ entity, rows }) => {
        const totals = buildEntityRowTotals(rows);
        const publicHoldings = buildPublicHoldingsSummary(entity);
        const cashHoldings = buildCashHoldingsSummary(entity);
        const fixedIncomeHoldings = buildFixedIncomeHoldingsSummary(entity);
        const realEstateHoldings = buildRealEstateHoldingsSummary(entity);
        const cashNavPercent =
          totals.internalValue > 0 ? cashHoldings.totalBalance / totals.internalValue : null;
        const metrics = [
          { label: "Total committed capital", value: formatMoney(totals.reportedAmount) },
          { label: "Called capital", value: formatMoney(totals.investedCapital) },
          {
            label: "Unfunded commitment",
            value: formatMoney(Math.max(totals.reportedAmount - totals.investedCapital, 0))
          },
          { label: "Official NAV", value: formatMoney(totals.officialValue) },
          { label: "Internal NAV", value: formatMoney(totals.internalValue) },
          { label: "Internal XIRR", value: formatPercent(totals.internal.xirr) },
          { label: "Internal MOIC", value: formatTurns(totals.internal.moic) }
        ];
        const isLeeBeamanIraEntity = normalizeEntityName(entity) === "Lee Beaman IRA";
        const publicHoldingsTitle = isLeeBeamanIraEntity ? entity : "Public equity";

        return `
        <section class="entity-performance-group" data-entity="${escapeHtml(entity)}" data-entity-group="${escapeHtml(entity)}">
          ${
            isLeeBeamanIraEntity
              ? ""
              : `
                <div class="entity-performance-group-header">
                  <div>
                    <p class="dashboard-label">Entity</p>
                    <h3>${escapeHtml(entity)}</h3>
                  </div>
                  ${isDashboardViewer() ? "" : '<span class="entity-open-pill">Open entity</span>'}
                </div>
              `
          }
          <div class="entity-performance-group-grid">
        ${
          isLeeBeamanIraEntity
            ? ""
            : `
              <article class="dashboard-card entity-performance-card entity-summary-card" data-entity="${escapeHtml(entity)}">
                <p class="dashboard-label">Entity summary</p>
                <div class="entity-metric-grid">
                  ${metrics
                    .map(
                      (metric) => `
                        <div class="entity-metric-box">
                          <p class="dashboard-label">${escapeHtml(metric.label)}</p>
                          <p class="dashboard-value">${escapeHtml(metric.value)}</p>
                        </div>
                      `
                    )
                    .join("")}
                </div>
              </article>
            `
        }
        ${
          publicHoldings.positions.length
            ? `
              <article class="dashboard-card entity-performance-card entity-holdings-card public-holdings-card" data-holdings-action="public-stocks" data-entity="${escapeHtml(entity)}" role="button" tabindex="0">
                <div class="entity-performance-header">
                  <div>
                    <p class="dashboard-label">Public Holdings</p>
                    <h3>${escapeHtml(publicHoldingsTitle)}</h3>
                  </div>
                  <span class="status-chip">${escapeHtml(String(publicHoldings.positions.length))} position${publicHoldings.positions.length === 1 ? "" : "s"}</span>
                </div>
                <div class="entity-metric-grid">
                  ${[
                    { label: "Current public holdings value", value: formatMoney(publicHoldings.marketValue) },
                    { label: "Total public stock cost basis", value: formatMoney(publicHoldings.costBasis) },
                    { label: "Unrealized gain/loss $", value: formatSignedMoney(publicHoldings.gainLoss), performance: publicHoldings.gainLoss },
                    { label: "Unrealized gain/loss %", value: formatStockPercent(publicHoldings.gainLossPercent), performance: publicHoldings.gainLossPercent },
                    { label: "Public stock positions", value: String(publicHoldings.positions.length) },
                    { label: "YTD change %", value: formatStockPercent(publicHoldings.ytdChangePercent) }
                  ]
                    .map(
                      (metric) => `
                        <div class="entity-metric-box">
                          <p class="dashboard-label">${escapeHtml(metric.label)}</p>
                          <p class="dashboard-value ${metric.performance === undefined ? "" : escapeHtml(getStockPerformanceClass(metric.performance))}">${escapeHtml(metric.value)}</p>
                        </div>
                      `
                    )
                    .join("")}
                </div>
              </article>
            `
            : ""
        }
        ${
          fixedIncomeHoldings.positions.length
            ? `
              <article class="dashboard-card entity-performance-card entity-holdings-card fixed-income-holdings-card" data-holdings-action="fixed-income" data-entity="${escapeHtml(entity)}" role="button" tabindex="0">
                <div class="entity-performance-header">
                  <div>
                    <p class="dashboard-label">Fixed Income Holdings</p>
                    <h3>Fixed income</h3>
                  </div>
                  <span class="status-chip">${escapeHtml(String(fixedIncomeHoldings.positions.length))} position${fixedIncomeHoldings.positions.length === 1 ? "" : "s"}</span>
                </div>
                <div class="entity-metric-grid">
                  ${[
                    { label: "Current fixed income market value", value: formatMoney(fixedIncomeHoldings.marketValue) },
                    { label: "Total par value", value: formatMoney(fixedIncomeHoldings.parValue) },
                    { label: "Annual coupon income", value: formatMoney(fixedIncomeHoldings.annualCouponIncome) },
                    { label: "Weighted average coupon", value: formatPercent(fixedIncomeHoldings.weightedCoupon) },
                    { label: "Weighted average YTM", value: formatPercent(fixedIncomeHoldings.weightedYtm) },
                    { label: "Bond positions", value: String(fixedIncomeHoldings.positions.length) },
                    { label: "Next maturity", value: fixedIncomeHoldings.nextMaturity || "N/A" }
                  ]
                    .map(
                      (metric) => `
                        <div class="entity-metric-box">
                          <p class="dashboard-label">${escapeHtml(metric.label)}</p>
                          <p class="dashboard-value">${escapeHtml(metric.value)}</p>
                        </div>
                      `
                    )
                    .join("")}
                </div>
              </article>
            `
            : ""
        }
        ${
          realEstateHoldings.positions.length
            ? `
              <article class="dashboard-card entity-performance-card entity-holdings-card real-estate-holdings-card" data-holdings-action="real-estate" data-entity="${escapeHtml(entity)}" role="button" tabindex="0">
                <div class="entity-performance-header">
                  <div>
                    <p class="dashboard-label">Real Estate Holdings</p>
                    <h3>Real estate</h3>
                  </div>
                  <span class="status-chip">${escapeHtml(String(realEstateHoldings.positions.length))} propert${realEstateHoldings.positions.length === 1 ? "y" : "ies"}</span>
                </div>
                <div class="entity-metric-grid">
                  ${[
                    { label: "Appraised value", value: formatMoney(realEstateHoldings.appraisedValue) },
                    { label: "Net equity value", value: formatMoney(realEstateHoldings.netEquity) },
                    { label: "Total debt", value: formatMoney(realEstateHoldings.debt) },
                    { label: "Annual NOI", value: formatMoney(realEstateHoldings.noi) },
                    { label: "Weighted average cap rate", value: formatPercent(realEstateHoldings.weightedCapRate) },
                    { label: "Weighted average LTV", value: formatPercent(realEstateHoldings.weightedLtv) },
                    { label: "Properties", value: String(realEstateHoldings.positions.length) },
                    { label: "Latest appraisal date", value: realEstateHoldings.latestAppraisalDate || "N/A" }
                  ]
                    .map(
                      (metric) => `
                        <div class="entity-metric-box">
                          <p class="dashboard-label">${escapeHtml(metric.label)}</p>
                          <p class="dashboard-value">${escapeHtml(metric.value)}</p>
                        </div>
                      `
                    )
                    .join("")}
                </div>
              </article>
            `
            : ""
        }
        ${
          cashHoldings.positions.length
            ? `
              <article class="dashboard-card entity-performance-card entity-holdings-card cash-holdings-card" data-holdings-action="cash" data-entity="${escapeHtml(entity)}" role="button" tabindex="0">
                <div class="entity-performance-header">
                  <div>
                    <p class="dashboard-label">Cash Holdings</p>
                    <h3>Cash</h3>
                  </div>
                  <span class="status-chip">${escapeHtml(String(cashHoldings.positions.length))} account${cashHoldings.positions.length === 1 ? "" : "s"}</span>
                </div>
                <div class="entity-metric-grid">
                  ${[
                    { label: "Total cash balance", value: formatMoney(cashHoldings.totalBalance) },
                    { label: "Cash accounts", value: String(cashHoldings.positions.length) },
                    { label: "Cash as % of Internal NAV", value: formatStockPercent(cashNavPercent) },
                    {
                      label: "Largest cash account",
                      value: cashHoldings.largestAccount
                        ? `${cashHoldings.largestAccount.investment.company || "Unnamed account"} ${formatMoney(cashHoldings.largestAccount.balance)}`
                        : "N/A"
                    },
                    { label: "Latest balance date", value: cashHoldings.latestBalanceDate || "N/A" }
                  ]
                    .map(
                      (metric) => `
                        <div class="entity-metric-box">
                          <p class="dashboard-label">${escapeHtml(metric.label)}</p>
                          <p class="dashboard-value">${escapeHtml(metric.value)}</p>
                        </div>
                      `
                    )
                    .join("")}
                </div>
              </article>
            `
            : ""
        }
          </div>
        </section>
      `;
      }
    )
    .join("");
}

function renderDataQuality() {
  const alerts = buildDataQualityAlerts();
  const highCount = alerts.filter((alert) => alert.severity === "High").length;
  const mediumCount = alerts.filter((alert) => alert.severity === "Medium").length;
  const lowCount = alerts.filter((alert) => alert.severity === "Low").length;

  dataQualitySummary.innerHTML = [
    { label: "Total alerts", value: String(alerts.length) },
    { label: "High priority", value: String(highCount) },
    { label: "Medium priority", value: String(mediumCount) },
    { label: "Low priority", value: String(lowCount) }
  ]
    .map(
      (item) => `
        <article class="dashboard-card">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="dashboard-value">${escapeHtml(item.value)}</p>
        </article>
      `
    )
    .join("");

  dataQualityList.innerHTML = alerts.length
    ? alerts
        .map(
          (alert) => `
            <article class="quality-alert-card quality-alert-${escapeHtml(alert.severity.toLowerCase())}">
              <div class="update-head">
                <div>
                  <p class="dashboard-label">${escapeHtml(alert.entity)} • ${escapeHtml(alert.company)}</p>
                  <h3>${escapeHtml(alert.title)}</h3>
                </div>
                <span class="status-chip">${escapeHtml(alert.severity)}</span>
              </div>
              <p class="update-meta">${escapeHtml(alert.detail)}</p>
              <div class="card-actions">
                <button class="secondary-button card-action-button" type="button" data-action="edit-quality-investment" data-id="${escapeHtml(alert.id)}">Edit investment</button>
                ${
                  canEditWorkspace()
                    ? `<button class="secondary-button card-action-button" type="button" data-action="dismiss-quality-alert" data-alert-key="${escapeHtml(
                        alert.alertKey
                      )}">Dismiss for 30 days</button>`
                    : ""
                }
              </div>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No data quality issues found. The reconciliation gremlins are quiet for now.</p>';
}

function renderEntityDetail() {
  if (!selectedEntity) {
    entityDetailSection.classList.add("hidden");
    entityDetailSummary.innerHTML = "";
    entityDetailInvestments.innerHTML = "";
    entityDetailTitle.textContent = "Entity detail";
    entityDetailCopy.textContent = "";
    return;
  }

  const investments = sortInvestmentsAlphabetically(
    allInvestments.filter(
      (investment) => normalizeEntityName(investment.entity) === normalizeEntityName(selectedEntity)
    )
  );
  const entityRows = buildEntityRows(allInvestments, selectedEntity);
  const performance = buildEntityRowTotals(entityRows);

  entityDetailSection.classList.remove("hidden");
  entityDetailTitle.textContent = selectedEntity;
  const investmentCount = entityRows.length;
  entityDetailCopy.textContent = `${investmentCount} investment${investmentCount === 1 ? "" : "s"} tracked under this entity.`;
  entityDetailSummary.innerHTML = [
    { label: "Total committed capital", value: formatMoney(performance.reportedAmount) },
    { label: "Called capital", value: formatMoney(performance.investedCapital) },
    {
      label: "Unfunded commitment",
      value: formatMoney(Math.max(performance.reportedAmount - performance.investedCapital, 0))
    },
    { label: "Distributions", value: formatMoney(performance.distributions) },
    { label: "Official NAV", value: formatMoney(performance.officialValue) },
    { label: "Internal NAV", value: formatMoney(performance.internalValue) },
    { label: "Internal XIRR", value: formatPercent(performance.internal.xirr) },
    { label: "Internal MOIC", value: formatTurns(performance.internal.moic) },
    { label: "Official XIRR", value: formatPercent(performance.official.xirr) },
    { label: "Official MOIC", value: formatTurns(performance.official.moic) },
    { label: "Current investments", value: String(investmentCount) }
  ]
    .map(
      (item) => `
        <article class="dashboard-card">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="dashboard-value">${escapeHtml(item.value)}</p>
        </article>
      `
    )
    .join("");

  const investmentMarkup = investments.length
    ? investments
        .map((investment) => {
          const companyPerformance =
            companyPerformanceMap.get(getInvestmentPositionKey(investment)) ||
            buildCompanyPerformance([investment]);
          return `
            <article class="update-card">
              <div class="update-head">
                ${
                  canOpenCompanyDetails()
                    ? `<button class="link-button company-link" type="button" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">
                        ${escapeHtml(investment.company)}
                      </button>`
                    : `<h3>${escapeHtml(investment.company)}</h3>`
                }
                <span class="status-chip">${escapeHtml(normalizeStatusName(investment.status) || "Update")}</span>
              </div>
              <p class="update-meta">${escapeHtml(investment.stage || "Stage not set")} • Owner: ${escapeHtml(investment.owner || "Not set")}</p>
              <p class="update-meta">Official NAV ${escapeHtml(formatMoney(companyPerformance.officialValue))} • XIRR ${escapeHtml(formatPercent(companyPerformance.official.xirr))}</p>
              <p class="update-notes">${escapeHtml(summarizeText(investment.notes, "No notes provided."))}</p>
              ${
                canOpenCompanyDetails() || canEditWorkspace()
                  ? `<div class="card-actions">
                      ${
                        canOpenCompanyDetails()
                          ? `<button class="secondary-button card-action-button" type="button" data-action="view-company" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">View company</button>`
                          : ""
                      }
                      ${
                        canEditWorkspace()
                          ? `<button class="secondary-button card-action-button" type="button" data-action="edit" data-id="${investment.id}">Edit</button>`
                          : ""
                      }
                    </div>`
                  : ""
              }
            </article>
          `;
        })
        .join("")
    : '<p class="update-meta">No investments are assigned to this entity yet.</p>';

  entityDetailInvestments.innerHTML = investmentMarkup;
}

function getAllEntityNames() {
  return Array.from(
    new Set(
      configuredEntities
        .concat(allInvestments.map((item) => normalizeEntityName(item.entity)).filter(Boolean))
        .map(normalizeEntityName)
    )
  ).sort();
}

function renderXirrAuditOptions() {
  if (!xirrAuditEntitySelect) {
    return;
  }

  const entities = getAllEntityNames();
  if (!selectedXirrAuditEntity && entities.length) {
    selectedXirrAuditEntity = entities[0];
  }

  xirrAuditEntitySelect.innerHTML = ['<option value="">Select an entity</option>']
    .concat(entities.map((entity) => `<option value="${escapeHtml(entity)}">${escapeHtml(entity)}</option>`))
    .join("");
  xirrAuditEntitySelect.value = entities.includes(selectedXirrAuditEntity) ? selectedXirrAuditEntity : "";
  selectedXirrAuditEntity = xirrAuditEntitySelect.value;
}

function buildXirrAuditMarkup(cashFlowAuditRows) {
  return cashFlowAuditRows.length
    ? `
      <section class="cash-flow-audit">
        <div class="panel-header panel-header-stack">
          <div>
            <h3>XIRR cash-flow audit</h3>
            <p class="section-copy">These dated cash flows feed the entity Internal XIRR. Excluded NAV rows usually mean the valuation date is before the latest contribution.</p>
          </div>
        </div>
        <table class="reconciliation-table">
          <thead>
            <tr>
              <th>Date</th>
              <th>Company</th>
              <th>Type</th>
              <th>Amount</th>
              <th>XIRR use</th>
            </tr>
          </thead>
          <tbody>
            ${cashFlowAuditRows
              .map(
                (row) => `
                  <tr>
                    <td>${escapeHtml(formatDisplayDate(row.date))}</td>
                    <td>${escapeHtml(row.company)}</td>
                    <td>${escapeHtml(row.type)}</td>
                    <td>${escapeHtml(formatMoney(row.amount))}</td>
                    <td>${escapeHtml(row.includedInXirr ? "Included" : "Excluded: valuation before cash flow")}</td>
                  </tr>
                `
              )
              .join("")}
          </tbody>
        </table>
      </section>
    `
    : '<p class="update-meta">No dated cash flows are available for XIRR yet.</p>';
}

function renderXirrAudit() {
  if (!xirrAuditSummary || !xirrAuditTable) {
    return;
  }

  renderXirrAuditOptions();
  if (!selectedXirrAuditEntity) {
    xirrAuditSummary.innerHTML = "";
    xirrAuditTable.innerHTML = '<p class="update-meta">Select an entity to review XIRR cash flows.</p>';
    return;
  }

  const entityRows = buildEntityRows(allInvestments, selectedXirrAuditEntity);
  const performance = buildEntityRowTotals(entityRows);
  const cashFlowAuditRows = buildEntityCashFlowAuditRows(entityRows, "internalMark");

  xirrAuditSummary.innerHTML = [
    { label: "Entity", value: selectedXirrAuditEntity },
    { label: "Internal XIRR", value: formatPercent(performance.internal.xirr) },
    { label: "Internal NAV", value: formatMoney(performance.internalValue) },
    { label: "Cash-flow rows", value: String(cashFlowAuditRows.length) }
  ]
    .map(
      (item) => `
        <article class="dashboard-card">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="dashboard-value">${escapeHtml(item.value)}</p>
        </article>
      `
    )
    .join("");
  xirrAuditTable.innerHTML = buildXirrAuditMarkup(cashFlowAuditRows);
}

function renderFilterOptions() {
  const entities = getAllEntityNames();
  const statuses = CANONICAL_STATUSES;
  const stages = Array.from(new Set(allInvestments.map((item) => item.stage).filter(Boolean))).sort();
  const owners = Array.from(new Set(allInvestments.map((item) => item.owner).filter(Boolean))).sort();

  const assignOptions = (element, placeholder, values) => {
    const currentValue = element.value;
    element.innerHTML = [`<option value="">${placeholder}</option>`]
      .concat(values.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`))
      .join("");
    if (element === statusFilter) {
      const normalizedCurrentValue = normalizeStatusName(currentValue);
      element.value = values.includes(normalizedCurrentValue) ? normalizedCurrentValue : "";
      return;
    }

    element.value = values.includes(currentValue) ? currentValue : "";
  };

  assignOptions(entityFilter, "All entities", entities);
  assignOptions(statusFilter, "All statuses", statuses);
  assignOptions(stageFilter, "All stages", stages);
  assignOptions(ownerFilter, "All owners", owners);
}

function renderConfiguredEntitySelects() {
  const renderSelect = (element, placeholder) => {
    if (!element) {
      return;
    }
    const currentValue = normalizeEntityName(element.value);
    element.innerHTML = [`<option value="">${placeholder}</option>`]
      .concat(
        configuredEntities.map(
          (entity) => `<option value="${escapeHtml(entity)}">${escapeHtml(entity)}</option>`
        )
      )
      .join("");
    element.value = configuredEntities.includes(currentValue) ? currentValue : "";
  };

  renderSelect(form && form.elements ? form.elements.entity : null, "Select entity");
  renderSelect(taskForm && taskForm.elements ? taskForm.elements.entity : null, "Select entity");
  renderSelect(aiAnalystEntityField, "Any entity");
  renderSelect(aiAnalysisEntityField, "Let AI match entity");
}

function renderAiAnalysisInvestmentOptions() {
  if (!aiAnalysisInvestmentField) {
    return;
  }

  const currentValue = aiAnalysisInvestmentField.value;
  aiAnalysisInvestmentField.innerHTML = ['<option value="">Let AI match investment</option>']
    .concat(
      sortInvestmentsAlphabetically(allInvestments).map(
        (investment) =>
          `<option value="${escapeHtml(investment.id)}">${escapeHtml(investment.company)}${investment.entity ? ` - ${escapeHtml(investment.entity)}` : ""}</option>`
      )
    )
    .join("");
  aiAnalysisInvestmentField.value = allInvestments.some((investment) => investment.id === currentValue)
    ? currentValue
    : "";
}

function renderCompanySuggestions() {
  const companies = Array.from(
    new Set(
      (allCompanies.length ? allCompanies.map((item) => item.company) : allInvestments.map((item) => item.company)).filter(
        Boolean
      )
    )
  ).sort((left, right) => left.localeCompare(right));

  companySuggestions.innerHTML = companies
    .map((company) => `<option value="${escapeHtml(company)}"></option>`)
    .join("");
}

function summarizeText(value, fallback) {
  const text = String(value || "").trim();
  if (!text) {
    return fallback;
  }

  return text.length > 220 ? `${text.slice(0, 217)}...` : text;
}

function formatSummaryField(value, formatter = null) {
  if (value === null || value === undefined || value === "") {
    return "Not Available";
  }

  if (formatter) {
    return formatter(value);
  }

  return String(value).trim() || "Not Available";
}

function joinSummarySentences(parts, fallback = "Not Available") {
  const cleaned = parts
    .map((part) => String(part || "").trim())
    .filter(Boolean);

  return cleaned.length ? cleaned.join(" ") : fallback;
}

function buildInvestmentExecutiveSummary(latest, performance, latestUpdateText) {
  const status = normalizeStatusName(latest.status) || "Not Available";
  const investedCapital = formatSummaryField(performance.investedCapital, formatMoney);
  const currentValue = formatSummaryField(
    performance.internalValue || performance.officialValue,
    formatMoney
  );
  const returnedCapital = formatSummaryField(performance.distributions, formatMoney);
  const updateSentence =
    latestUpdateText && latestUpdateText !== "Not Available"
      ? `Latest investor update: ${latestUpdateText}`
      : "";

  return joinSummarySentences([
    `${latest.company || "This investment"} is currently marked as ${status}.`,
    `Called capital stands at ${investedCapital}, with ${returnedCapital} returned to date and current value/NAV estimated at ${currentValue}.`,
    updateSentence
  ]);
}

function buildInvestmentChangeSummary(earliest, latest, performance) {
  const changes = [];
  const earliestStatus = normalizeStatusName(earliest.status);
  const latestStatus = normalizeStatusName(latest.status);
  if (earliestStatus || latestStatus) {
    changes.push(
      `Status moved from ${earliestStatus || "Not Available"} to ${latestStatus || "Not Available"}.`
    );
  }

  const earliestAmount = toNumber(earliest.amount);
  const latestAmount = toNumber(latest.amount);
  if (earliestAmount || latestAmount) {
    changes.push(
      `Reported commitment shifted from ${formatMoney(earliestAmount)} to ${formatMoney(latestAmount || earliestAmount)}.`
    );
  }

  if (performance.distributions > 0) {
    changes.push(`Capital returned now totals ${formatMoney(performance.distributions)}.`);
  }

  if (performance.internalValue || performance.officialValue) {
    changes.push(
      `Current marks stand at official NAV ${formatMoney(performance.officialValue)} and internal NAV ${formatMoney(performance.internalValue)}.`
    );
  }

  return joinSummarySentences(changes);
}

function buildInvestmentSummaryContext() {
  if (!selectedCompany) {
    return null;
  }

  const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
  const companyUpdates = companyRecord
    ? [...companyRecord.updates]
    : allInvestments
        .filter(
          (investment) =>
            companyKey(investment.company) === companyKey(selectedCompany) &&
            normalizeEntityName(investment.entity) === normalizeEntityName(selectedCompanyEntity)
        )
        .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  if (!companyUpdates.length) {
    return null;
  }

  const latest = companyUpdates[0];
  const earliest = companyUpdates[companyUpdates.length - 1];
  const performance =
    companyPerformanceMap.get(companyEntityKey(selectedCompany, selectedCompanyEntity)) ||
    buildCompanyPerformance(companyUpdates);
  const latestApprovedReport = companyRecord?.reportUpdates?.find((row) => row.aiProposalId && row.aiSummary);
  const latestUpdateText = latestApprovedReport
    ? latestApprovedReport.aiSummary.split("\n").map((line) => line.replace(/^•\s*/, "")).join(" ")
    : summarizeText(latest.notes || latest.deckSummary || latest.decisionSummary, "Not Available");
  const currentValue = performance.internalValue || performance.officialValue || null;
  const totalValue = currentValue + performance.distributions;
  const gainLoss = totalValue - performance.investedCapital;
  const moic = performance.internal.moic ?? performance.official.moic;
  const irr = performance.internal.xirr ?? performance.official.xirr;
  const originalInvestmentAmount = performance.committedCapital || toNumber(latest.amount) || null;
  const overview = joinSummarySentences([
    latest.stage ? `${latest.stage} investment.` : "",
    latest.entity ? `Tracked under ${normalizeEntityName(latest.entity)}.` : "",
    latest.owner ? `Current owner: ${latest.owner}.` : "",
    latest.contactName ? `Primary contact: ${latest.contactName}.` : "",
    latest.notes ? `Latest context: ${summarizeText(latest.notes, "")}` : ""
  ]);
  const risks = joinSummarySentences(
    [
      latest.followOnCapitalNotes,
      latest.ownershipNotes,
      latest.decisionSummary && latest.decisionType ? `${latest.decisionType}: ${latest.decisionSummary}` : ""
    ],
    "Not Available"
  );
  const recommendation = joinSummarySentences(
    [
      latest.nextStep ? `Next step: ${latest.nextStep}.` : "",
      latest.followOnCapitalStatus ? `Follow-on status: ${latest.followOnCapitalStatus}.` : "",
      latest.nextStepDueDate ? `Reminder date: ${formatDisplayDate(latest.nextStepDueDate)}.` : ""
    ],
    "Not Available"
  );

  return {
    latest,
    earliest,
    performance,
    originalInvestmentAmount,
    latestUpdateText,
    currentValue,
    totalValue,
    gainLoss,
    moic,
    irr,
    overview,
    risks,
    recommendation,
    executiveSummary: buildInvestmentExecutiveSummary(latest, performance, latestUpdateText),
    changeSummary: buildInvestmentChangeSummary(earliest, latest, performance)
  };
}

function renderInvestmentSummary() {
  const context = buildInvestmentSummaryContext();
  latestCompanySummaryContext = context;
  if (!context) {
    investmentSummaryPanel.classList.add("hidden");
    investmentSummaryDocument.innerHTML = "";
    return;
  }

  const {
    latest,
    performance,
    originalInvestmentAmount,
    currentValue,
    totalValue,
    gainLoss,
    moic,
    irr
  } = context;

  const sections = [
    {
      title: "Executive Summary",
      body: context.executiveSummary
    },
    {
      title: "Company / Fund Overview",
      body: context.overview
    },
    {
      title: "Key Updates",
      body: context.latestUpdateText
    },
    {
      title: "What Has Changed Since Investment",
      body: context.changeSummary
    },
    {
      title: "Current Risks / Open Questions",
      body: context.risks
    },
    {
      title: "Next Steps / Recommendation",
      body: context.recommendation
    },
    {
      title: "Notes for Lee / Internal Discussion",
      body: joinSummarySentences(
        [latest.decisionSummary, latest.documentLinks, latest.notes],
        "Not Available"
      )
    }
  ];

  if (
    investmentSummaryAiNotes &&
    companyKey(investmentSummaryAiNotes.company) === companyKey(selectedCompany) &&
    normalizeEntityName(investmentSummaryAiNotes.entity) === normalizeEntityName(selectedCompanyEntity)
  ) {
    sections.push({
      title: "AI Analyst Notes",
      body: investmentSummaryAiNotes.answer || "Not Available"
    });
  }

  investmentSummaryDocument.innerHTML = `
    <header class="investment-summary-header">
      <div>
        <p class="investment-summary-eyebrow">Investment Summary</p>
        <h2>${escapeHtml(latest.company || selectedCompany)}</h2>
        <p class="investment-summary-meta">${escapeHtml(
          normalizeEntityName(latest.entity) || "Not Available"
        )} • ${escapeHtml(normalizeStatusName(latest.status) || "Not Available")} • Prepared ${escapeHtml(
          formatDisplayDate(new Date().toISOString())
        )}</p>
      </div>
    </header>
    <section class="investment-summary-grid">
      <article class="investment-summary-kpi">
        <p class="dashboard-label">Original investment amount</p>
        <p class="dashboard-value">${escapeHtml(formatSummaryField(originalInvestmentAmount, formatMoney))}</p>
      </article>
      <article class="investment-summary-kpi">
        <p class="dashboard-label">Current value / NAV</p>
        <p class="dashboard-value">${escapeHtml(formatSummaryField(currentValue, formatMoney))}</p>
      </article>
      <article class="investment-summary-kpi">
        <p class="dashboard-label">Capital returned</p>
        <p class="dashboard-value">${escapeHtml(
          formatSummaryField(performance.distributions, formatMoney)
        )}</p>
      </article>
      <article class="investment-summary-kpi">
        <p class="dashboard-label">Total value realized + unrealized</p>
        <p class="dashboard-value">${escapeHtml(formatSummaryField(totalValue, formatMoney))}</p>
      </article>
      <article class="investment-summary-kpi">
        <p class="dashboard-label">Gain / Loss</p>
        <p class="dashboard-value">${escapeHtml(formatSummaryField(gainLoss, formatMoney))}</p>
      </article>
      <article class="investment-summary-kpi">
        <p class="dashboard-label">MOIC</p>
        <p class="dashboard-value">${escapeHtml(formatSummaryField(moic, formatTurns))}</p>
      </article>
      <article class="investment-summary-kpi">
        <p class="dashboard-label">IRR</p>
        <p class="dashboard-value">${escapeHtml(formatSummaryField(irr, formatPercent))}</p>
      </article>
      <article class="investment-summary-kpi">
        <p class="dashboard-label">Investment status</p>
        <p class="dashboard-value">${escapeHtml(
          formatSummaryField(normalizeStatusName(latest.status))
        )}</p>
      </article>
    </section>
    <section class="investment-summary-sections">
      ${sections
        .map(
          (section) => `
            <article class="investment-summary-section">
              <h3>${escapeHtml(section.title)}</h3>
              <p>${escapeHtml(section.body)}</p>
            </article>
          `
        )
        .join("")}
    </section>
    <footer class="investment-summary-footer">
      Prepared for internal discussion purposes only. Figures should be verified against source documents before making investment decisions.
    </footer>
  `;
}

function openInvestmentSummary() {
  renderInvestmentSummary();
  if (!latestCompanySummaryContext) {
    return;
  }

  investmentSummaryPanel.classList.remove("hidden");
  investmentSummaryPanel.scrollIntoView({ behavior: "smooth", block: "start" });
}

function closeInvestmentSummary() {
  latestCompanySummaryContext = null;
  investmentSummaryPanel.classList.add("hidden");
  investmentSummaryDocument.innerHTML = "";
  document.body.classList.remove("print-investment-summary");
}

function printInvestmentSummary() {
  if (investmentSummaryPanel.classList.contains("hidden")) {
    openInvestmentSummary();
  }

  document.body.classList.add("print-investment-summary");
  window.print();
}

function sortInvestmentsAlphabetically(investments) {
  return [...investments].sort((left, right) =>
    String(left.company || "").localeCompare(String(right.company || ""), undefined, {
      sensitivity: "base"
    })
  );
}

function beginEditInvestment(investmentId) {
  const investment = allInvestments.find((item) => item.id === investmentId);
  if (!investment) {
    return;
  }

  editingInvestmentId.value = investment.id;
  form.elements.company.value = investment.company || "";
  form.elements.entity.value = investment.entity || "";
  form.elements.assetType.value = investment.assetType || "Private Investment";
  form.elements.ticker.value = investment.ticker || "";
  form.elements.exchange.value = investment.exchange || "";
  form.elements.shareCount.value = investment.shareCount || "";
  form.elements.costBasisPerShare.value = investment.costBasisPerShare || "";
  form.elements.marketPrice.value = investment.marketPrice || "";
  form.elements.marketPriceDate.value = investment.marketPriceDate || "";
  [
    "bondIssuer",
    "bondDescription",
    "bondType",
    "bondCusip",
    "bondEntityOwner",
    "bondParValue",
    "bondPurchasePrice",
    "bondPurchaseDate",
    "bondCostBasis",
    "bondCouponRate",
    "bondCouponFrequency",
    "bondMaturityDate",
    "bondCallDate",
    "bondCallPrice",
    "bondCurrentPrice",
    "bondMarketPriceDate",
    "bondMarketValue",
    "bondYieldToMaturity",
    "bondYieldToCall",
    "bondCurrentYield",
    "bondCreditRating",
    "bondInsurer",
    "bondTaxStatus",
    "bondAccruedInterest"
  ].forEach((fieldName) => {
    if (form.elements[fieldName]) {
      form.elements[fieldName].value = investment[fieldName] || "";
    }
  });
  form.elements.investmentAliases.value = (investment.investmentAliases || []).join(", ");
  form.elements.amount.value = investment.amount || "";
  form.elements.currency.value = investment.currency || "USD";
  form.elements.stage.value = investment.stage || "";
  form.elements.status.value = normalizeStatusName(investment.status) || "";
  form.elements.owner.value = investment.owner || "";
  form.elements.nextStep.value = investment.nextStep || "";
  form.elements.nextStepDueDate.value = investment.nextStepDueDate || "";
  form.elements.contactName.value = investment.contactName || "";
  form.elements.contactPosition.value = investment.contactPosition || "";
  form.elements.contactEmail.value = investment.contactEmail || "";
  form.elements.contactPhone.value = investment.contactPhone || "";
  form.elements.reportingCadence.value = investment.reportingCadence || "";
  form.elements.updateRequestStatus.value = investment.updateRequestStatus || "";
  form.elements.recipients.value = Array.isArray(investment.recipients)
    ? investment.recipients.join(", ")
    : "";
  notesField.value = investment.notes || "";
  deckSummaryField.value = investment.deckSummary || "";
  renderCapitalActivityRows(
    normalizeCapitalActivityRows(
      investment.capitalActivity && investment.capitalActivity.length
        ? investment.capitalActivity
        : buildLegacyCapitalActivityRows(investment)
    )
  );
  form.elements.valuationDate.value = investment.valuationDate || "";
  form.elements.officialValue.value = investment.officialValue || "";
  form.elements.internalValue.value = investment.internalValue || "";
  form.elements.exitValue.value = investment.exitValue || "";
  form.elements.ownershipPercent.value = investment.ownershipPercent || "";
  form.elements.entityOwnershipPercent.value = investment.entityOwnershipPercent || "";
  form.elements.ownershipNotes.value = investment.ownershipNotes || "";
  form.elements.followOnCapitalAmount.value = investment.followOnCapitalAmount || "";
  form.elements.followOnCapitalStatus.value = investment.followOnCapitalStatus || "";
  form.elements.followOnCapitalNotes.value = investment.followOnCapitalNotes || "";
  form.elements.documentLinks.value = investment.documentLinks || "";
  uploadedDocuments = Array.isArray(investment.documents) ? [...investment.documents] : [];
  renderUploadedDocuments();
  form.elements.decisionDate.value = investment.decisionDate || "";
  form.elements.decisionType.value = investment.decisionType || "";
  form.elements.decisionSummary.value = investment.decisionSummary || "";
  submitButton.textContent = "Save changes";
  cancelEditButton.classList.remove("hidden");
  formMessage.textContent = `Editing ${investment.company}.`;
  applyFormInputFormatting();
  updateStockDetailsVisibility();
  showWorkspaceView("capture");
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function resetFormToCreateMode() {
  form.reset();
  editingInvestmentId.value = "";
  submitButton.textContent = "Save update and send email";
  cancelEditButton.classList.add("hidden");
  updateDeckFileLabel(null);
  emailMessage.textContent = "";
  deckMessage.textContent = "";
  deckSummaryField.value = "";
  uploadedDocuments = [];
  renderUploadedDocuments();
  documentMessage.textContent = "";
  renderCapitalActivityRows([]);
  applyFormInputFormatting();
  updateStockDetailsVisibility({ clearHiddenFields: true });
}

function prefillStockPosition(preset) {
  resetFormToCreateMode();
  const defaults = {
    company: "",
    entity: "Beaman Ventures",
    assetType: "Public Stock",
    ticker: "",
    exchange: "NASDAQ",
    currency: "USD",
    stage: "Public Equity",
    status: "Active",
    notes: ""
  };
  const stock = { ...defaults, ...preset };

  Object.entries(stock).forEach(([fieldName, value]) => {
    if (form.elements[fieldName]) {
      form.elements[fieldName].value = value;
    }
  });

  if (notesField && stock.notes) {
    notesField.value = stock.notes;
  }

  formMessage.textContent = `${stock.company} stock position ready. Add shares, cost basis, current price, and save.`;
  updateStockDetailsVisibility();
  showWorkspaceView("capture");
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function beginEditTask(taskId) {
  const task = allTasks.find((item) => item.id === taskId);
  if (!task) {
    return;
  }

  editingTaskId.value = task.id;
  taskForm.elements.title.value = task.title || "";
  taskForm.elements.company.value = task.company || "";
  taskForm.elements.entity.value = task.entity || "";
  taskForm.elements.dueDate.value = task.dueDate || "";
  taskForm.elements.priority.value = task.priority || "Medium";
  taskForm.elements.category.value = task.category || "";
  taskForm.elements.assignee.value = task.assignee || "";
  taskForm.elements.status.value = task.status || "Open";
  taskForm.elements.description.value = task.description || "";
  saveTaskButton.textContent = "Save task changes";
  cancelTaskEditButton.textContent = "Cancel task edit";
  cancelTaskEditButton.classList.remove("hidden");
  taskMessage.textContent = `Editing task: ${task.title}`;
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function resetTaskForm() {
  bvTaskDraftScope = "";
  taskForm.reset();
  editingTaskId.value = "";
  saveTaskButton.textContent = "Save task";
  cancelTaskEditButton.classList.add("hidden");
}

async function deleteTaskById(taskId) {
  if (!window.confirm("Delete this task?")) {
    return;
  }

  taskMessage.textContent = "Deleting task...";
  try {
    await fetchJson(`/api/tasks/${taskId}`, { method: "DELETE" });
    if (editingTaskId.value === taskId) {
      resetTaskForm();
    }
    await loadTasks();
    taskMessage.textContent = "Task deleted.";
  } catch (error) {
    taskMessage.textContent = error.message;
  }
}

async function deleteInvestmentById(investmentId) {
  if (!window.confirm("Delete this investment update?")) {
    return;
  }

  formMessage.textContent = "Deleting update...";

  try {
    await fetchJson(`/api/investments/${investmentId}`, { method: "DELETE" });
    if (editingInvestmentId.value === investmentId) {
      resetFormToCreateMode();
    }
    await loadUpdates();
    formMessage.textContent = "Investment update deleted.";
  } catch (error) {
    formMessage.textContent = error.message;
  }
}

function buildReconciliationCapitalActivity(investment, investedCapitalValue) {
  const normalizedAmount = normalizeMoneyString(investedCapitalValue);
  const existingRows = normalizeCapitalActivityRows(
    investment.capitalActivity && investment.capitalActivity.length
      ? investment.capitalActivity
      : buildLegacyCapitalActivityRows(investment)
  );

  const contributionRows = existingRows.filter((row) => {
    const type = String(row.type || "").toLowerCase();
    return (
      type.includes("capital call") ||
      type.includes("investment amount") ||
      type.includes("fee")
    );
  });

  const nonContributionRows = existingRows.filter((row) => {
    const type = String(row.type || "").toLowerCase();
    return !(
      type.includes("capital call") ||
      type.includes("investment amount") ||
      type.includes("fee")
    );
  });

  const contributionDate =
    contributionRows
      .map((row) => row.date)
      .filter(Boolean)
      .sort()[0] || investment.capitalCallDate || investment.createdAt || "";

  return normalizedAmount
    ? [
        {
          date: contributionDate,
          type: "Investment Amount",
          amount: normalizedAmount,
          notes: "Updated from entity reconciliation"
        }
      ].concat(nonContributionRows)
    : nonContributionRows;
}

function getReconciliationInputs(investmentId) {
  return Array.from(
    reconciliationList.querySelectorAll(
      `[data-edit-input="true"][data-id="${CSS.escape(investmentId)}"]`
    )
  );
}

function getReconciliationValues(investmentId) {
  const inputs = getReconciliationInputs(investmentId);
  return inputs.reduce((result, input) => {
    result[input.dataset.field] = input.value;
    return result;
  }, {});
}

function setReconciliationRowDirty(investmentId, isDirty = true) {
  const row = reconciliationList.querySelector(`[data-reconciliation-row-id="${CSS.escape(investmentId)}"]`);
  if (row) {
    row.classList.toggle("reconciliation-dirty-row", isDirty);
  }

  if (isDirty) {
    dirtyReconciliationRows.add(investmentId);
  } else {
    dirtyReconciliationRows.delete(investmentId);
  }

  if (saveAllReconciliationButton) {
    saveAllReconciliationButton.disabled = !dirtyReconciliationRows.size || savingAllReconciliation;
  }

  if (reconciliationMessage && !savingAllReconciliation) {
    reconciliationMessage.textContent = dirtyReconciliationRows.size
      ? `${dirtyReconciliationRows.size} unsaved reconciliation change${dirtyReconciliationRows.size === 1 ? "" : "s"}.`
      : "All reconciliation changes saved.";
  }
}

async function saveReconciliationRows(investmentIds) {
  const ids = Array.from(new Set(investmentIds)).filter(Boolean);
  if (!ids.length) {
    if (reconciliationMessage) {
      reconciliationMessage.textContent = "No reconciliation changes to save.";
    }
    return;
  }

  savingAllReconciliation = true;
  if (saveAllReconciliationButton) {
    saveAllReconciliationButton.disabled = true;
    saveAllReconciliationButton.textContent = "Saving...";
  }
  if (reconciliationMessage) {
    reconciliationMessage.textContent = `Saving ${ids.length} reconciliation change${ids.length === 1 ? "" : "s"}...`;
  }

  try {
    for (const investmentId of ids) {
      const values = getReconciliationValues(investmentId);
      await saveReconciliationRow(investmentId, values, { reload: false });
    }

    await loadUpdates();
    ids.forEach((investmentId) => setReconciliationRowDirty(investmentId, false));

    if (reconciliationMessage) {
      reconciliationMessage.textContent = `${ids.length} reconciliation change${ids.length === 1 ? "" : "s"} saved.`;
    }
  } finally {
    savingAllReconciliation = false;
    if (saveAllReconciliationButton) {
      saveAllReconciliationButton.textContent = "Save all changes";
      saveAllReconciliationButton.disabled = !dirtyReconciliationRows.size;
    }
  }
}

async function saveReconciliationRow(investmentId, values, options = {}) {
  const investment = allInvestments.find((item) => item.id === investmentId);
  if (!investment) {
    return;
  }

  const reportedAmount = normalizeMoneyString(values.reportedAmount);
  const investedCapital = normalizeMoneyString(values.investedCapital);
  const officialValue = normalizeMoneyString(values.officialValue);
  const internalValue = normalizeMoneyString(values.internalValue);
  const valuationDate = String(values.valuationDate || "").trim();
  const nextStepDueDate = String(values.nextStepDueDate || "").trim();

  const payload = {
    company: String(values.company || investment.company || "").trim(),
    entity: values.entity || investment.entity,
    assetType: investment.assetType || "",
    ticker: investment.ticker || "",
    exchange: investment.exchange || "",
    shareCount: investment.shareCount || "",
    costBasisPerShare: investment.costBasisPerShare || "",
    marketPrice: investment.marketPrice || "",
    marketPriceDate: investment.marketPriceDate || "",
    marketValue: investment.marketValue || "",
    amount: reportedAmount,
    currency: investment.currency || "USD",
    stage: values.stage || "",
    status: normalizeStatusName(values.status) || "",
    owner: values.owner || investment.owner || "",
    nextStep: investment.nextStep || "",
    notes: investment.notes || "",
    deckSummary: investment.deckSummary || "",
    capitalActivity: buildReconciliationCapitalActivity(investment, investedCapital),
    capitalCallDate: investment.capitalCallDate || "",
    capitalCallAmount: investment.capitalCallAmount || "",
    distributionDate: investment.distributionDate || "",
    distributionAmount: investment.distributionAmount || "",
    valuationDate,
    officialValue,
    internalValue,
    exitValue: investment.exitValue || "",
    ownershipPercent: investment.ownershipPercent || "",
    entityOwnershipPercent: investment.entityOwnershipPercent || "",
    ownershipNotes: investment.ownershipNotes || "",
    followOnCapitalAmount: investment.followOnCapitalAmount || "",
    followOnCapitalStatus: investment.followOnCapitalStatus || "",
    followOnCapitalNotes: investment.followOnCapitalNotes || "",
    contactName: investment.contactName || "",
    contactPosition: investment.contactPosition || "",
    contactEmail: investment.contactEmail || "",
    contactPhone: investment.contactPhone || "",
    reportingCadence: investment.reportingCadence || "",
    updateRequestStatus: investment.updateRequestStatus || "",
    lastUpdateRequestSentAt: investment.lastUpdateRequestSentAt || "",
    lastUpdateRequestSubject: investment.lastUpdateRequestSubject || "",
    lastUpdateRequestContact: investment.lastUpdateRequestContact || "",
    nextStepDueDate,
    documentLinks: investment.documentLinks || "",
    documents: Array.isArray(investment.documents) ? investment.documents : [],
    decisionDate: investment.decisionDate || "",
    decisionType: investment.decisionType || "",
    decisionSummary: investment.decisionSummary || "",
    recipients: Array.isArray(investment.recipients) ? investment.recipients : []
  };

  await fetchJson(`/api/investments/${investmentId}`, {
    method: "PATCH",
    headers: {
      "Content-Type": "application/json"
    },
    body: JSON.stringify(payload)
  });

  if (options.reload !== false) {
    await loadUpdates();
  }
}

function timelineDateValue(value, fallback = "") {
  return String(value || fallback || "").trim();
}

function timelineAmountValue(value, currency = "USD") {
  const amount = toNumber(value);
  return amount ? `${currency || "USD"} ${normalizeMoneyString(value)}` : "";
}

function addTimelineEvent(events, event) {
  const date = timelineDateValue(event.date, event.fallbackDate);
  const hasContent = date || event.title || event.description || event.amount;
  if (!hasContent) {
    return;
  }

  const timelineEvent = {
    date,
    type: String(event.type || "Update").trim() || "Update",
    title: String(event.title || event.type || "Timeline event").trim(),
    amount: String(event.amount || "").trim(),
    description: String(event.description || "").trim(),
    source: String(event.source || "").trim(),
    category: String(event.category || event.type || "Update").trim()
  };
  const eventKey = [
    timelineEvent.date,
    timelineEvent.type,
    timelineEvent.title,
    timelineEvent.amount,
    timelineEvent.description,
    timelineEvent.source
  ]
    .join("::")
    .toLowerCase();
  const alreadyIncluded = events.some((existingEvent) => {
    const existingKey = [
      existingEvent.date,
      existingEvent.type,
      existingEvent.title,
      existingEvent.amount,
      existingEvent.description,
      existingEvent.source
    ]
      .join("::")
      .toLowerCase();
    return existingKey === eventKey;
  });
  if (!alreadyIncluded) {
    events.push(timelineEvent);
  }
}

function buildInvestmentTimelineEvents(companyRecord, companyUpdates, relatedTasks) {
  const events = [];
  const companyDocuments = companyRecord && Array.isArray(companyRecord.documents)
    ? companyRecord.documents
    : [];

  companyUpdates.forEach((investment) => {
    const currency = investment.currency || "USD";
    addTimelineEvent(events, {
      date: investment.createdAt,
      type: "Update",
      title: investment.createdAt === (companyUpdates[companyUpdates.length - 1] || {}).createdAt
        ? "Initial investment record"
        : "Investment update saved",
      amount: timelineAmountValue(investment.amount, currency),
      description: summarizeText(investment.notes, investment.nextStep || investment.status || ""),
      source: investment.submittedBy ? `Submitted by ${investment.submittedBy}` : "Investment record"
    });

    normalizeCapitalActivityRows(
      investment.capitalActivity && investment.capitalActivity.length
        ? investment.capitalActivity
        : buildLegacyCapitalActivityRows(investment)
    ).forEach((activity) => {
      const normalizedType = String(activity.type || "").toLowerCase();
      const eventType = normalizedType.includes("distribution") ||
        normalizedType.includes("dividend") ||
        normalizedType.includes("return") ||
        normalizedType.includes("exit")
        ? "Distribution"
        : "Capital Call";
      addTimelineEvent(events, {
        date: activity.date,
        fallbackDate: investment.createdAt,
        type: eventType,
        title: activity.type || eventType,
        amount: timelineAmountValue(activity.amount, currency),
        description: activity.notes || "",
        source: "Capital activity"
      });
    });

    if (investment.valuationDate || investment.officialValue || investment.internalValue || investment.exitValue) {
      const marks = [
        investment.officialValue ? `Official ${formatMoney(investment.officialValue)}` : "",
        investment.internalValue ? `Internal ${formatMoney(investment.internalValue)}` : "",
        investment.exitValue ? `Exit ${formatMoney(investment.exitValue)}` : ""
      ].filter(Boolean);
      addTimelineEvent(events, {
        date: investment.valuationDate,
        fallbackDate: investment.createdAt,
        type: "Valuation",
        title: "Valuation updated",
        amount: marks.join(" / "),
        description: "Latest mark captured for this investment.",
        source: "Valuation"
      });
    }

    if (investment.ownershipPercent || investment.entityOwnershipPercent || investment.ownershipNotes) {
      addTimelineEvent(events, {
        date: investment.createdAt,
        type: "Ownership",
        title: "Ownership updated",
        amount: [
          investment.ownershipPercent ? `Total ${investment.ownershipPercent}%` : "",
          investment.entityOwnershipPercent ? `Entity ${investment.entityOwnershipPercent}%` : ""
        ].filter(Boolean).join(" / "),
        description: investment.ownershipNotes || "",
        source: "Ownership"
      });
    }

    if (investment.followOnCapitalAmount || investment.followOnCapitalStatus || investment.followOnCapitalNotes) {
      addTimelineEvent(events, {
        date: investment.createdAt,
        type: "Follow-on",
        title: investment.followOnCapitalStatus || "Follow-on capital update",
        amount: timelineAmountValue(investment.followOnCapitalAmount, currency),
        description: investment.followOnCapitalNotes || "",
        source: "Follow-on"
      });
    }

    if (investment.decisionDate || investment.decisionType || investment.decisionSummary) {
      addTimelineEvent(events, {
        date: investment.decisionDate,
        fallbackDate: investment.createdAt,
        type: "Decision",
        title: investment.decisionType || "Decision logged",
        description: investment.decisionSummary || "",
        source: "Decision log"
      });
    }

    if (investment.deckSummary) {
      addTimelineEvent(events, {
        date: investment.createdAt,
        type: "Research",
        title: "Deck summary saved",
        description: summarizeText(investment.deckSummary, ""),
        source: "AI research"
      });
    }

    if (investment.documentLinks) {
      addTimelineEvent(events, {
        date: investment.createdAt,
        type: "Document",
        title: "Document links added",
        description: summarizeText(investment.documentLinks, ""),
        source: "Linked documents"
      });
    }

    if (Array.isArray(investment.documents)) {
      investment.documents.forEach((document) => {
        addTimelineEvent(events, {
          date: document.uploadedAt,
          fallbackDate: investment.createdAt,
          type: "Document",
          title: document.name || "Document uploaded",
          description: document.url || "",
          source: "Uploaded document"
        });
      });
    }

    if (investment.lastUpdateRequestSentAt) {
      addTimelineEvent(events, {
        date: investment.lastUpdateRequestSentAt,
        type: "Update",
        title: "Update request sent",
        description: investment.lastUpdateRequestSubject || investment.lastUpdateRequestContact || "",
        source: investment.lastUpdateRequestContact || "Update request"
      });
    }
  });

  const structuredCollections = [
    { rows: companyRecord ? companyRecord.valuationHistory : [], type: "Valuation", source: "Valuation history" },
    { rows: companyRecord ? companyRecord.ownershipHistory : [], type: "Ownership", source: "Ownership history" },
    { rows: companyRecord ? companyRecord.followOnHistory : [], type: "Follow-on", source: "Follow-on history" },
    { rows: companyRecord ? companyRecord.decisionLog : [], type: "Decision", source: "Decision log" },
    { rows: companyRecord ? companyRecord.researchEntries : [], type: "Research", source: "Research" },
    { rows: companyRecord ? companyRecord.reportUpdates : [], type: "Update", source: "Investor update" }
  ];

  structuredCollections.forEach(({ rows, type, source }) => {
    (Array.isArray(rows) ? rows : []).forEach((row) => {
      addTimelineEvent(events, {
        date: row.date,
        type: row.type || type,
        title: row.title || row.type || type,
        amount: row.amount || [
          row.officialValue ? `Official ${formatMoney(row.officialValue)}` : "",
          row.internalValue ? `Internal ${formatMoney(row.internalValue)}` : "",
          row.exitValue ? `Exit ${formatMoney(row.exitValue)}` : ""
        ].filter(Boolean).join(" / "),
        description:
          (row.aiProposalId ? getAiUpdateSafety().savedInvestorReportHighlights(row) : "") ||
          row.aiSummary ||
          row.summary ||
          row.notes ||
          row.originalNotes ||
          row.keyMetrics ||
          row.actionItems ||
          "",
        source: row.sourceType || row.reportPeriod || source
      });
    });
  });

  companyDocuments.forEach((document) => {
    addTimelineEvent(events, {
      date: document.uploadedAt,
      type: "Document",
      title: document.name || "Document uploaded",
      description: document.notes || document.url || "",
      source: document.source || "Company vault"
    });
  });

  relatedTasks.forEach((task) => {
    addTimelineEvent(events, {
      date: task.completedAt || task.dueDate || task.createdAt,
      type: "Task",
      title: task.title || "Task",
      description: task.description || task.status || "",
      source: [task.category, task.status, task.assignee].filter(Boolean).join(" / ")
    });
  });

  return events.sort((left, right) => {
    const rightTime = parseDateValue(right.date, new Date(0)).getTime();
    const leftTime = parseDateValue(left.date, new Date(0)).getTime();
    return rightTime - leftTime;
  });
}

function renderInvestmentTimeline(events) {
  if (!investmentTimeline) {
    return;
  }

  investmentTimeline.innerHTML = events.length
    ? events
        .map(
          (event) => `
            <article class="investment-timeline-event investment-timeline-${escapeHtml(
              event.type.toLowerCase().replace(/[^a-z0-9]+/g, "-")
            )}">
              <div class="investment-timeline-marker">
                <span class="timeline-type-label">${escapeHtml(event.type)}</span>
                <span class="dashboard-label">${escapeHtml(formatDisplayDateOrText(event.date))}</span>
              </div>
              <div class="investment-timeline-body">
                <div class="update-head">
                  <h4>${escapeHtml(event.title)}</h4>
                  ${event.amount ? `<span class="status-chip">${escapeHtml(event.amount)}</span>` : ""}
                </div>
                ${event.description ? `<p class="update-meta">${escapeHtml(event.type === "AI Material Developments" ? event.description : summarizeText(event.description, ""))}</p>` : ""}
                ${event.source ? `<p class="dashboard-label">${escapeHtml(event.source)}</p>` : ""}
              </div>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No dated investment history is available yet.</p>';
}

function renderCompanyPanel() {
  if (!selectedCompany) {
    companyPanel.classList.add("hidden");
    closeInvestmentSummary();
    resetReportUpdateComposer();
    closeReportInsightPanel();
    companySummary.innerHTML = "";
    companyHighlights.innerHTML = "";
    companyContactInfo.innerHTML = "";
    companyPerformanceSummary.innerHTML = "";
    companyEntityPerformance.innerHTML = "";
    companyOwnershipSummary.innerHTML = "";
    companyDeckSummaries.innerHTML = "";
    companyDecisionLog.innerHTML = "";
    companyNextSteps.innerHTML = "";
    companyTasks.innerHTML = "";
    companyFollowOnCapital.innerHTML = "";
    companyValuationHistory.innerHTML = "";
    if (investmentTimeline) {
      investmentTimeline.innerHTML = "";
    }
    companyTimeline.innerHTML = "";
    reportUpdatesList.innerHTML = "";
    companyDocumentMessage.textContent = "";
    return;
  }

  const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
  const companyUpdates = companyRecord
    ? [...companyRecord.updates]
    : allInvestments
        .filter(
          (investment) =>
            companyKey(investment.company) === companyKey(selectedCompany) &&
            normalizeEntityName(investment.entity) === normalizeEntityName(selectedCompanyEntity)
        )
        .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  if (!companyUpdates.length) {
    companyPanel.classList.add("hidden");
    closeInvestmentSummary();
    resetReportUpdateComposer();
    closeReportInsightPanel();
    reportUpdatesList.innerHTML = "";
    return;
  }

  companyDocumentMessage.textContent = "";

  const latest = companyUpdates[0];
  const earliest = companyUpdates[companyUpdates.length - 1];
  const reportRows = normalizeReportUpdateRows(companyRecord
    ? companyRecord.reportUpdates
    : companyUpdates.flatMap((investment) => investment.reportUpdates || []));
  const latestReport = getAiUpdateSafety().latestInvestorReport(reportRows);
  const latestReportDate = latestReport && getAiUpdateSafety().reportCalendarDate(latestReport.aiSourceDate || latestReport.date);
  const latestRecordDate = getAiUpdateSafety().reportCalendarDate(latest.createdAt);
  const latestUpdateIsReport = latestReportDate && (!latestRecordDate || latestReportDate >= latestRecordDate);
  const totalAmount = companyUpdates.reduce((sum, investment) => sum + toNumber(investment.amount), 0);
  const uniqueOwners = Array.from(
    new Set(companyUpdates.map((investment) => investment.owner).filter(Boolean))
  );
  const uniqueStatuses = Array.from(
    new Set(companyUpdates.map((investment) => normalizeStatusName(investment.status)).filter(Boolean))
  );
  const nextSteps = Array.from(
    new Set(companyUpdates.map((investment) => investment.nextStep).filter(Boolean))
  );
  const deckSummaries = companyRecord
    ? companyRecord.researchEntries.filter((entry) => entry.type === "Deck Summary")
    : companyUpdates.filter((investment) => investment.deckSummary);
  const followOnUpdates = companyRecord
    ? companyRecord.followOnHistory
    : companyUpdates.filter(
        (investment) =>
          investment.followOnCapitalAmount ||
          investment.followOnCapitalStatus ||
          investment.followOnCapitalNotes
      );
  const decisionUpdates = companyRecord
    ? companyRecord.decisionLog
    : companyUpdates.filter(
        (investment) =>
          investment.documentLinks ||
          investment.decisionDate ||
          investment.decisionType ||
          investment.decisionSummary
      );
  const companyDocumentCount = companyRecord
    ? (Array.isArray(companyRecord.documents) ? companyRecord.documents.length : 0)
    : companyUpdates.reduce(
        (count, investment) => count + (Array.isArray(investment.documents) ? investment.documents.length : 0),
        0
      );
  const relatedTasks = companyRecord
    ? companyRecord.tasks
    : allTasks
        .filter(
          (task) =>
            companyKey(task.company) === companyKey(selectedCompany) &&
            normalizeEntityName(task.entity) === normalizeEntityName(selectedCompanyEntity)
        )
        .sort(
          (left, right) =>
            new Date(left.dueDate || left.createdAt) - new Date(right.dueDate || right.createdAt)
        );
  const valuationUpdates = companyRecord
    ? companyRecord.valuationHistory
    : companyUpdates.filter(
        (investment) =>
          investment.valuationDate ||
          investment.officialValue ||
          investment.internalValue ||
          investment.exitValue
      );
  const ownershipUpdates = companyRecord
    ? companyRecord.ownershipHistory
    : companyUpdates.filter(
        (investment) =>
          investment.ownershipPercent ||
          investment.entityOwnershipPercent ||
          investment.ownershipNotes
      );
  const perEntityCompanyPerformance = Array.from(
    new Set(companyUpdates.map((investment) => normalizeEntityName(investment.entity)).filter(Boolean))
  ).map((entity) => ({
    entity,
    performance: buildCompanyPerformance(
      companyUpdates.filter(
        (investment) => normalizeEntityName(investment.entity) === normalizeEntityName(entity)
      )
    )
  }));
  companyPanel.classList.remove("hidden");
  renderInvestmentTimeline(buildInvestmentTimelineEvents(companyRecord, companyUpdates, relatedTasks));
  const performance =
    companyPerformanceMap.get(companyEntityKey(selectedCompany, selectedCompanyEntity)) ||
    buildCompanyPerformance(companyUpdates);
  companyPanelTitle.textContent = latest.company || selectedCompany;
  companyPanelCopy.textContent = `${companyUpdates.length} investment record${companyUpdates.length === 1 ? "" : "s"} · ${reportRows.length} saved investor report${reportRows.length === 1 ? "" : "s"}.`;
  if (requestLatestUpdateButton) {
    requestLatestUpdateButton.classList.toggle("hidden", !canEditWorkspace());
    requestLatestUpdateButton.disabled = !latest.contactEmail;
    requestLatestUpdateButton.title = latest.contactEmail
      ? "Request the latest update from this investment contact"
      : "Add a primary contact email before requesting an update";
  }
  companySummary.innerHTML = [
    { label: "Latest status", value: normalizeStatusName(latest.status) || "Not set" },
    { label: "Latest entity", value: normalizeEntityName(latest.entity) || "Not set" },
    { label: "Latest stage", value: latest.stage || "Not set" },
    { label: "Latest owner", value: latest.owner || "Not set" },
    { label: "Reported amount", value: formatMoney(totalAmount) },
    { label: "Open reminders", value: String(relatedTasks.filter((task) => task.status !== "Completed").length) },
    { label: "Vault documents", value: String(companyDocumentCount) },
    { label: "Research entries", value: String(deckSummaries.length) }
  ]
    .map(
      (item) => `
        <article class="company-summary-card">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="dashboard-value">${escapeHtml(item.value)}</p>
        </article>
      `
    )
    .join("");

  companyHighlights.innerHTML = [
    { label: "Latest update", value: latestUpdateIsReport ? formatInvestorSourceDate(latestReportDate) : formatDiagnosticDateTime(latest.createdAt) },
    ...(latestReport ? [
      { label: "Latest investor report", value: [latestReport.title || latestReport.type || "Investor report", formatInvestorSourceDate(latestReportDate)].join(" · ") },
      { label: "Latest report highlights", value: getAiUpdateSafety().savedInvestorReportHighlights(latestReport) || "See saved report for details." }
    ] : []),
    { label: "First entered", value: formatDiagnosticDateTime(earliest.createdAt) },
    { label: "Submitted by", value: latest.submittedBy || "Unknown" },
    {
      label: "Entities used",
      value:
        Array.from(
          new Set(companyUpdates.map((investment) => normalizeEntityName(investment.entity)).filter(Boolean))
        ).join(", ") || "Not set"
    },
    { label: "Owners involved", value: uniqueOwners.length ? uniqueOwners.join(", ") : "Not set" },
    { label: "Statuses used", value: uniqueStatuses.length ? uniqueStatuses.join(", ") : "Not set" },
    { label: "Investment record notes", value: latest.notes || "No notes provided." },
    {
      label: "Latest deck summary",
      value: summarizeText(latest.deckSummary, "No deck summary provided yet.")
    }
  ]
    .map(
      (item) => `
        <div class="highlight-row">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="highlight-value">${escapeHtml(item.value)}</p>
        </div>
      `
    )
    .join("");

  companyContactInfo.innerHTML = [
    { label: "Name", value: latest.contactName || "Not set" },
    { label: "Position", value: latest.contactPosition || "Not set" },
    { label: "Email", value: latest.contactEmail || "Not set" },
    { label: "Phone", value: latest.contactPhone || "Not set" },
    { label: "Reporting cadence", value: latest.reportingCadence || "Unknown" },
    {
      label: "Update request status",
      value: getEffectiveUpdateRequestStatus(latest) || "Not requested"
    },
    {
      label: "Last request sent",
      value: latest.lastUpdateRequestSentAt
        ? formatDisplayDate(latest.lastUpdateRequestSentAt)
        : "Not sent"
    }
  ]
    .map(
      (item) => `
        <div class="highlight-row">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="highlight-value">${escapeHtml(item.value)}</p>
        </div>
      `
    )
    .join("");

  companyPerformanceSummary.innerHTML = [
    { label: "Called capital", value: formatMoney(performance.investedCapital) },
    { label: "Distributions", value: formatMoney(performance.distributions) },
    { label: "Official value", value: formatMoney(performance.officialValue) },
    { label: "Internal value", value: formatMoney(performance.internalValue) },
    { label: "Official MOIC", value: formatTurns(performance.official.moic) },
    { label: "Internal MOIC", value: formatTurns(performance.internal.moic) },
    { label: "Official XIRR", value: formatPercent(performance.official.xirr) },
    { label: "Internal XIRR", value: formatPercent(performance.internal.xirr) },
    { label: "Exit XIRR", value: formatPercent(performance.exit.xirr) }
  ]
    .map(
      (item) => `
        <div class="highlight-row">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="highlight-value">${escapeHtml(item.value)}</p>
        </div>
      `
    )
    .join("");

  companyEntityPerformance.innerHTML = perEntityCompanyPerformance.length
    ? perEntityCompanyPerformance
        .map(
          ({ entity, performance }) => `
            <div class="highlight-row">
              <p class="dashboard-label">${escapeHtml(entity)}</p>
              <p class="highlight-value">Invested ${escapeHtml(formatMoney(performance.investedCapital))} • Official NAV ${escapeHtml(
                formatMoney(performance.officialValue)
              )}</p>
              <p class="update-meta">XIRR ${escapeHtml(formatPercent(performance.official.xirr))} • MOIC ${escapeHtml(
                formatTurns(performance.official.moic)
              )}</p>
            </div>
          `
        )
        .join("")
    : '<p class="update-meta">No entity-level performance yet.</p>';

  companyOwnershipSummary.innerHTML = ownershipUpdates.length
    ? ownershipUpdates
        .slice(0, 6)
        .map(
          (investment) => `
            <div class="highlight-row">
              <p class="dashboard-label">${escapeHtml(investment.entity || "Entity not set")}</p>
              <p class="highlight-value">Total ${escapeHtml(investment.totalPercent || investment.ownershipPercent || "Not set")}${
                investment.totalPercent || investment.ownershipPercent ? "%" : ""
              } • Entity ${escapeHtml(investment.entityPercent || investment.entityOwnershipPercent || "Not set")}${
                investment.entityPercent || investment.entityOwnershipPercent ? "%" : ""
              }</p>
              <p class="update-meta">${escapeHtml(investment.notes || investment.ownershipNotes || "No ownership notes.")}</p>
            </div>
          `
        )
        .join("")
    : '<p class="update-meta">No ownership allocation notes yet.</p>';

  companyNextSteps.innerHTML = nextSteps.length
    ? `<ul class="company-list">${nextSteps
        .slice(0, 6)
        .map((nextStep) => `<li>${escapeHtml(nextStep)}</li>`)
        .join("")}</ul>`
    : '<p class="update-meta">No next steps recorded yet.</p>';

  companyTasks.innerHTML = relatedTasks.length
    ? relatedTasks
        .map(
          (task) => `
            <article class="timeline-card timeline-card-compact">
              <p class="dashboard-label">${escapeHtml(task.title)}</p>
              <p class="update-meta">${escapeHtml(task.status)} • Due ${escapeHtml(task.dueDate || "not set")} • ${escapeHtml(task.assignee || "Unassigned")}</p>
              <p class="highlight-value">${escapeHtml(task.description || "No task details.")}</p>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No company tasks yet.</p>';

  companyDeckSummaries.innerHTML = deckSummaries.length
    ? deckSummaries
        .slice(0, 4)
        .map(
          (investment) => `
            <article class="timeline-card timeline-card-compact">
              <p class="dashboard-label">${escapeHtml(formatDiagnosticDateTime(investment.date || investment.createdAt))}</p>
              <p class="highlight-value">${escapeHtml(investment.summary || investment.deckSummary)}</p>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No deck summaries saved yet.</p>';

  companyDecisionLog.innerHTML = decisionUpdates.length
    ? decisionUpdates
        .slice(0, 6)
        .map(
          (investment) => `
            <article class="timeline-card timeline-card-compact">
              <p class="dashboard-label">${escapeHtml(formatDiagnosticDateTime(investment.date || investment.decisionDate || investment.createdAt))}</p>
              <p class="highlight-value">${escapeHtml(investment.type || investment.decisionType || "Decision not set")}</p>
              <p class="update-meta">${escapeHtml(investment.summary || investment.decisionSummary || "No decision summary.")}</p>
              ${
                investment.documentLinks
                  ? `<p class="update-meta">${escapeHtml(investment.documentLinks)}</p>`
                  : ""
              }
              ${companyRecord && Array.isArray(companyRecord.documents) && companyRecord.documents.length
                  ? `<div class="document-pill-row">${companyRecord.documents
                      .map(
                        (document) =>
                          document.source === "company-vault" && canEditWorkspace()
                            ? `<span class="document-pill document-pill-with-action"><a class="document-pill-link" href="${escapeHtml(document.url)}" target="_blank" rel="noreferrer">${escapeHtml(document.name)}</a><button type="button" class="document-pill-remove" data-action="delete-company-document" data-document-id="${escapeHtml(document.id)}">Remove</button></span>`
                            : `<a class="document-pill" href="${escapeHtml(document.url)}" target="_blank" rel="noreferrer">${escapeHtml(document.name)}</a>`
                      )
                      .join("")}</div>`
                  : ""
              }
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No linked documents or decisions yet.</p>';

  companyFollowOnCapital.innerHTML = followOnUpdates.length
    ? followOnUpdates
        .slice(0, 4)
        .map(
          (investment) => `
            <div class="highlight-row">
              <p class="dashboard-label">${escapeHtml(formatDiagnosticDateTime(investment.date || investment.createdAt))}</p>
              <p class="highlight-value">${
                investment.amount || investment.followOnCapitalAmount
                  ? `${escapeHtml(investment.currency || latest.currency)} ${escapeHtml(investment.amount || investment.followOnCapitalAmount)}`
                  : "Amount not set"
              } • ${escapeHtml(investment.type || investment.followOnCapitalStatus || "Status not set")}</p>
              <p class="update-meta">${escapeHtml(investment.notes || investment.followOnCapitalNotes || "No follow-on notes.")}</p>
            </div>
          `
        )
        .join("")
    : '<p class="update-meta">No follow-on capital entries yet.</p>';

  companyValuationHistory.innerHTML = valuationUpdates.length
    ? valuationUpdates
        .map(
          (investment) => `
            <article class="timeline-card timeline-card-compact">
              <p class="dashboard-label">${escapeHtml(
                formatDiagnosticDateTime(investment.date || investment.valuationDate || investment.createdAt)
              )}</p>
              <p class="highlight-value">Official ${escapeHtml(
                investment.officialValue ? `${investment.currency || latest.currency} ${investment.officialValue}` : "not set"
              )}</p>
              <p class="update-meta">Internal ${escapeHtml(
                investment.internalValue ? `${investment.currency || latest.currency} ${investment.internalValue}` : "not set"
              )} • Exit ${escapeHtml(
                investment.exitValue ? `${investment.currency || latest.currency} ${investment.exitValue}` : "not set"
              )}</p>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No valuation history yet.</p>';

  renderReportUpdatesSection(companyRecord);

  companyTimeline.innerHTML = companyUpdates
    .map(
      (investment) => `
        <article class="timeline-card">
          <div class="update-head">
            <h3>${escapeHtml(normalizeStatusName(investment.status) || "Update")}</h3>
            <span class="status-chip">${escapeHtml(investment.stage || "No stage")}</span>
          </div>
          <p class="update-meta">
            ${escapeHtml(formatDiagnosticDateTime(investment.createdAt))} • ${escapeHtml(investment.entity || "No entity")} • Owner: ${escapeHtml(investment.owner || "Not set")}
          </p>
          <p class="update-meta">
            Amount: ${
              investment.amount
                ? `${escapeHtml(investment.currency)} ${escapeHtml(investment.amount)}`
                : "Amount not specified"
            } • Submitted by: ${escapeHtml(investment.submittedBy || "Unknown")}
          </p>
          ${
            summarizeCapitalActivity(investment)
              ? `<p class="update-meta">Cash activity: ${escapeHtml(summarizeCapitalActivity(investment))}</p>`
              : ""
          }
          ${
            investment.officialValue || investment.internalValue || investment.exitValue
              ? `<p class="update-meta">Marks: Official ${
                  investment.officialValue
                    ? `${escapeHtml(investment.currency)} ${escapeHtml(investment.officialValue)}`
                    : "not set"
                } • Internal ${
                  investment.internalValue
                    ? `${escapeHtml(investment.currency)} ${escapeHtml(investment.internalValue)}`
                    : "not set"
                } • Exit ${
                  investment.exitValue
                    ? `${escapeHtml(investment.currency)} ${escapeHtml(investment.exitValue)}`
                    : "not set"
                }</p>`
              : ""
          }
          ${
            investment.ownershipPercent || investment.entityOwnershipPercent || investment.ownershipNotes
              ? `<p class="update-meta">Ownership: Total ${
                  escapeHtml(investment.ownershipPercent || "Not set")
                }${investment.ownershipPercent ? "%" : ""} • Entity ${escapeHtml(
                  investment.entityOwnershipPercent || "Not set"
                )}${investment.entityOwnershipPercent ? "%" : ""}</p>`
              : ""
          }
          <p class="update-meta">
            Next: ${escapeHtml(investment.nextStep || "No next step provided")}
          </p>
          <p class="update-notes">${escapeHtml(investment.notes || "No notes provided.")}</p>
          ${
            investment.deckSummary
              ? `<div class="update-subsection"><p class="dashboard-label">Deck summary</p><p class="update-notes">${escapeHtml(investment.deckSummary)}</p></div>`
              : ""
          }
          ${
            investment.followOnCapitalAmount || investment.followOnCapitalStatus || investment.followOnCapitalNotes
              ? `<div class="update-subsection"><p class="dashboard-label">Follow-on capital</p><p class="update-meta">${
                  investment.followOnCapitalAmount
                    ? `${escapeHtml(investment.currency)} ${escapeHtml(investment.followOnCapitalAmount)}`
                    : "Amount not set"
                } • ${escapeHtml(investment.followOnCapitalStatus || "Status not set")}</p><p class="update-meta">${escapeHtml(investment.followOnCapitalNotes || "No follow-on notes.")}</p></div>`
              : ""
          }
          ${
            investment.decisionDate || investment.decisionType || investment.decisionSummary || investment.documentLinks
              ? `<div class="update-subsection"><p class="dashboard-label">Decision log</p><p class="update-meta">${
                  escapeHtml(investment.decisionDate || "No decision date")
                } • ${escapeHtml(investment.decisionType || "No decision type")}</p><p class="update-meta">${escapeHtml(
                  investment.decisionSummary || "No decision summary."
                )}</p>${
                  investment.documentLinks
                    ? `<p class="update-meta">${escapeHtml(investment.documentLinks)}</p>`
                    : ""
                }${
                  Array.isArray(investment.documents) && investment.documents.length
                    ? `<div class="document-pill-row">${investment.documents
                        .map(
                          (document) =>
                            `<a class="document-pill" href="${escapeHtml(document.url)}" target="_blank" rel="noreferrer">${escapeHtml(document.name)}</a>`
                        )
                        .join("")}</div>`
                    : ""
                }</div>`
              : ""
          }
        </article>
      `
    )
    .join("");

  if (!investmentSummaryPanel.classList.contains("hidden")) {
    renderInvestmentSummary();
  }
}

function renderUpdates(investments) {
  if (!investments.length) {
    updatesList.innerHTML =
      '<p class="update-meta">No updates yet. Your first submission will show up here.</p>';
    return;
  }

  updatesList.innerHTML = sortInvestmentsAlphabetically(investments)
    .map((investment) => {
      const performance =
        companyPerformanceMap.get(getInvestmentPositionKey(investment)) ||
        buildCompanyPerformance([investment]);
      const amount = investment.amount
        ? `${escapeHtml(investment.currency)} ${escapeHtml(investment.amount)}`
        : "Amount not specified";

      return `
        <article class="update-card">
          <div class="update-head">
            <button class="link-button company-link" type="button" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">
              ${escapeHtml(investment.company)}
            </button>
            <span class="status-chip">${escapeHtml(normalizeStatusName(investment.status) || "Update")}</span>
          </div>
          <p class="update-meta">
            ${escapeHtml(investment.entity || "Entity not specified")} • ${amount} • ${escapeHtml(investment.stage || "Stage not specified")}
          </p>
          <p class="update-meta">
            Owner: ${escapeHtml(investment.owner || "Not set")} • Submitted by:
            ${escapeHtml(investment.submittedBy || "Unknown")}
          </p>
          <p class="update-meta">
            Official XIRR: ${escapeHtml(formatPercent(performance.official.xirr))} • Official MOIC: ${escapeHtml(
              formatTurns(performance.official.moic)
            )}
          </p>
          ${
            summarizeCapitalActivity(investment)
              ? `<p class="update-meta">Cash activity: ${escapeHtml(summarizeCapitalActivity(investment))}</p>`
              : ""
          }
          <p class="update-meta">
            Next: ${escapeHtml(investment.nextStep || "Not set")}
          </p>
          <p class="update-notes">${escapeHtml(investment.notes || "No notes provided.")}</p>
          ${
            investment.deckSummary
              ? `<p class="update-meta"><strong>Deck summary:</strong> ${escapeHtml(summarizeText(investment.deckSummary, ""))}</p>`
              : ""
          }
          ${
            investment.followOnCapitalAmount || investment.followOnCapitalStatus
              ? `<p class="update-meta"><strong>Follow-on:</strong> ${
                  investment.followOnCapitalAmount
                    ? `${escapeHtml(investment.currency)} ${escapeHtml(investment.followOnCapitalAmount)}`
                    : "Amount not set"
                } • ${escapeHtml(investment.followOnCapitalStatus || "Status not set")}</p>`
              : ""
          }
          ${
            investment.decisionType || investment.decisionSummary
              ? `<p class="update-meta"><strong>Decision:</strong> ${escapeHtml(
                  investment.decisionType || "Decision not set"
                )} • ${escapeHtml(investment.decisionSummary || "No summary")}</p>`
              : ""
          }
          ${
            Array.isArray(investment.documents) && investment.documents.length
              ? `<div class="document-pill-row">${investment.documents
                  .slice(0, 3)
                  .map(
                    (document) =>
                      `<a class="document-pill" href="${escapeHtml(document.url)}" target="_blank" rel="noreferrer">${escapeHtml(document.name)}</a>`
                  )
                  .join("")}</div>`
              : ""
          }
          <div class="card-actions">
            <button class="secondary-button card-action-button" type="button" data-action="view-company" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">View company</button>
            <button class="secondary-button card-action-button" type="button" data-action="edit" data-id="${investment.id}">Edit</button>
            <button class="secondary-button card-action-button danger-button" type="button" data-action="delete" data-id="${investment.id}">Delete</button>
          </div>
        </article>
      `;
    })
    .join("");
}

function renderTasks() {
  const filteredTasks = allTasks.filter((task) => {
    const filters = currentFilters();
    const matchesEntity = !filters.entity || task.entity === filters.entity;
    const matchesSearch =
      !filters.search ||
      [task.title, task.company, task.description, task.assignee, task.category]
        .join(" ")
        .toLowerCase()
        .includes(filters.search);
    const matchesOwner = !filters.owner || task.assignee === filters.owner;
    return matchesEntity && matchesSearch && matchesOwner;
  });

  if (!filteredTasks.length) {
    tasksList.innerHTML = '<p class="update-meta">No tasks yet.</p>';
    return;
  }

  tasksList.innerHTML = filteredTasks
    .map(
      (task) => `
        <article class="update-card">
          <div class="update-head">
            <h3>${escapeHtml(task.title)}</h3>
            <span class="status-chip">${escapeHtml(task.status)}</span>
          </div>
          <p class="update-meta">${escapeHtml(task.company || "General")} • ${escapeHtml(task.entity || "No entity")} • ${escapeHtml(task.priority)}</p>
          <p class="update-meta">Due ${escapeHtml(task.dueDate || "not set")} • Assignee: ${escapeHtml(task.assignee || "Not set")} • Category: ${escapeHtml(task.category || "General")}</p>
          <p class="update-notes">${escapeHtml(task.description || "No task details.")}</p>
          ${
            canEditWorkspace()
              ? `<div class="card-actions">
                  <button class="secondary-button card-action-button" type="button" data-action="edit-task" data-task-id="${escapeHtml(task.id)}">Edit</button>
                  <button class="secondary-button card-action-button danger-button" type="button" data-action="delete-task" data-task-id="${escapeHtml(task.id)}">Delete</button>
                </div>`
              : ""
          }
        </article>
      `
    )
    .join("");
}

function getAiProposalInvestmentName(proposal) {
  return (
    (proposal && proposal.investment && proposal.investment.company) ||
    (proposal && proposal.proposalType === "new-deal" && proposal.dealData && proposal.dealData.companyName && proposal.dealData.companyName.value) ||
    (proposal?.sourceType==="Inbox opportunity discovery" && proposal.opportunityName) ||
    "Unmatched investment"
  );
}

function getAiProposalEntity(proposal) {
  if(proposal?.sourceType==="Inbox opportunity discovery"&&!proposal.entityConfirmed)return "Entity unconfirmed";
  return (
    (proposal && proposal.investment && proposal.investment.entity) ||
    (proposal && proposal.proposedEntity) ||
    (proposal && proposal.entityId) ||
    "No entity"
  );
}

function getAiProposalTypeLabel(proposal) {
  if(getAiUpdateSafety().bvInboxDiscoveryProposalCaution?.(proposal))return "Source-type caution — verify original";
  if(proposal?.sourceType==="Inbox opportunity discovery")return "Business Inbox opportunity — verify source";
  if(getAiUpdateSafety().bvDecisionDocumentSource?.(proposal))return "Decision-document review";
  if (!proposal || proposal.proposalType !== "new-deal") {
    return "Existing Investment Update";
  }
  return proposal.matchResult && proposal.matchResult.status === "ambiguous"
    ? "Ambiguous Review"
    : "Potential New Deal";
}

function dealClaimValue(proposal, field) {
  const safety = getAiUpdateSafety();
  if (safety.formatDealClaimValue) return safety.formatDealClaimValue(proposal, field);
  const claim = proposal && proposal.dealData && proposal.dealData[field];
  const claims = Array.isArray(claim) ? claim : claim && typeof claim === "object" ? [claim] : [];
  return claims.map((item) => {
    if (!item || typeof item !== "object") return String(item || "");
    if (typeof item.value === "string" || typeof item.value === "number") return String(item.value);
    return "";
  }).filter(Boolean).join("\n");
}

function dealClaimStatus(proposal, field) {
  const safety = getAiUpdateSafety();
  const claim = proposal && proposal.dealData && proposal.dealData[field];
  const claims = safety.getDisplayDealClaimItems
    ? safety.getDisplayDealClaimItems(proposal, field)
    : Array.isArray(claim) ? claim : claim && typeof claim === "object" ? [claim] : [];
  const statuses = Array.from(new Set(claims.map((item) => item && item.evidenceStatus).filter(Boolean)));
  return statuses.length ? statuses.join(" / ") : "unresolved";
}

function renderDealFieldEvidence(proposal, field) {
  const safety = getAiUpdateSafety();
  const claim = proposal && proposal.dealData && proposal.dealData[field];
  const claims = safety.getDisplayDealClaimItems
    ? safety.getDisplayDealClaimItems(proposal, field)
    : Array.isArray(claim) ? claim : claim && typeof claim === "object" ? [claim] : [];
  const evidence = [];
  claims.forEach((item) => {
    if (item && item.sourceEvidence) evidence.push({
      ...item,
      label: item.currentAvailability === false ? "Historical derived evidence (not current availability)" : "Source evidence"
    });
    (Array.isArray(item && item.supersededEvidence) ? item.supersededEvidence : []).forEach((superseded) => {
      if (superseded && (superseded.value || superseded.sourceEvidence)) evidence.push({ ...superseded, label: "Superseded attachment evidence" });
    });
  });
  return evidence.length
    ? `<ul class="ai-change-list">${evidence.map((item) => `<li><strong>${escapeHtml(item.label)}:</strong> ${escapeHtml(item.value || "")}${item.sourceLocation ? `<br><span class="update-meta">${escapeHtml(item.sourceLocation)}</span>` : ""}${item.sourceEvidence ? `<br><span class="update-meta">${escapeHtml(item.sourceEvidence)}</span>` : ""}</li>`).join("")}</ul>`
    : "";
}

function renderDealClaimList(proposal, field, emptyMessage) {
  const safety = getAiUpdateSafety();
  const claims = safety.getDisplayDealClaimItems
    ? safety.getDisplayDealClaimItems(proposal, field)
    : proposal && proposal.dealData && Array.isArray(proposal.dealData[field]) ? proposal.dealData[field] : [];
  return claims.length
    ? `<ul class="ai-change-list">${claims.map((claim) => `<li>${escapeHtml(claim.value || "")}${claim.evidenceStatus ? ` <span class="status-chip">${escapeHtml(claim.evidenceStatus)}</span>` : ""}</li>`).join("")}</ul>`
    : `<p class="update-meta">${escapeHtml(emptyMessage)}</p>`;
}

function dealClaimListText(proposal, field) {
  const safety = getAiUpdateSafety();
  const claims = safety.getDisplayDealClaimItems
    ? safety.getDisplayDealClaimItems(proposal, field)
    : proposal && proposal.dealData && Array.isArray(proposal.dealData[field]) ? proposal.dealData[field] : [];
  return claims.map((claim) => claim.value || "").filter(Boolean).join("\n");
}

function renderNewDealProposalDetail(proposal) {
  const match = proposal.matchResult || {};
  const candidates = Array.isArray(match.candidates) ? match.candidates : [];
  const documents = Array.isArray(proposal.documents) ? proposal.documents : [];
  const entityOptions = configuredEntities.map((entity) =>
    `<option value="${escapeHtml(entity)}" ${entity === proposal.proposedEntity ? "selected" : ""}>${escapeHtml(entity)}</option>`
  ).join("");
  const sourceSiblings = allAiUpdateProposals.filter((item) =>
    proposal.sourceMessageKey && item.sourceMessageKey === proposal.sourceMessageKey &&
      item.status === "pending" &&
      (proposal.opportunityId ? Boolean(item.opportunityId) : !item.opportunityId)
  );
  const opportunityLabel = proposal.opportunityName || dealClaimValue(proposal, "companyName") || "Unpartitioned source";
  const decisionDocument = getAiUpdateSafety().bvDecisionDocumentSource?.(proposal) === true;
  const inboxDiscovery = proposal.sourceType==="Inbox opportunity discovery";
  const sourceCaution = getAiUpdateSafety().bvInboxDiscoveryProposalCaution?.(proposal);
  return `
    <div class="panel-header">
      <div><p class="feature-kicker">${escapeHtml(getAiProposalTypeLabel(proposal))}</p><h3>${escapeHtml(getAiProposalInvestmentName(proposal))}</h3><p class="section-copy">${decisionDocument?"Inspect the original decision document separately; this source cannot create a pipeline deal.":"Review source evidence before creating a pipeline record."}</p></div>
      <button class="secondary-button" type="button" data-action="close-ai-proposal">Close</button>
    </div>
    <section class="ai-detail-section">
      <h4>Source and match</h4>
      ${inboxDiscovery?'<p class="update-meta">Unverified Inbox discovery. Open the original email in Outlook, confirm legal deal name and entity, verify sender and rule out duplicates. Attachment contents and financial facts were not extracted.</p>':""}
      ${sourceCaution?`<p class="update-meta"><strong>Source-type review:</strong> ${escapeHtml(sourceCaution.reason)} This proposal remains pending; nothing has been dismissed or approved.</p>`:""}
      <p class="highlight-value">${escapeHtml(opportunityLabel)}</p>
      <p class="update-meta">${escapeHtml(proposal.sender || "Sender not set")} • ${escapeHtml(proposal.subject || "No subject")} • ${escapeHtml(formatInvestorSourceDate(proposal.sourceDate))}</p>
      <p class="update-meta">Same source email • ${escapeHtml(String(sourceSiblings.length))} separately reviewable opportunit${sourceSiblings.length === 1 ? "y" : "ies"}</p>
      ${sourceSiblings.length > 1 ? `<div class="document-pill-row">${sourceSiblings.map((item) => `<span class="document-pill">${escapeHtml(item.opportunityName || getAiProposalInvestmentName(item))}</span>`).join("")}</div>` : ""}
      <p class="update-meta">${escapeHtml(match.status || "no-match")} • ${escapeHtml(match.reason || proposal.matchReason || "No match reason")}</p>
      ${candidates.length ? `<div class="document-pill-row">${candidates.map((candidate) => `<span class="document-pill">${escapeHtml(candidate.investmentName)} (${escapeHtml(String(candidate.score || 0))})</span>`).join("")}</div>` : '<p class="update-meta">No deterministic existing-investment candidates.</p>'}
    </section>
    <section class="ai-detail-section">
      <h4>Proposed fields</h4>
      <div class="company-summary-grid new-deal-edit-grid">
        <label>Company / fund / deal name (${escapeHtml(dealClaimStatus(proposal, "companyName"))})<input id="newDealCompanyName" value="${escapeHtml(dealClaimValue(proposal, "companyName"))}"></label>
        <label>Contact name (${escapeHtml(dealClaimStatus(proposal, "contactName"))})<input id="newDealContactName" value="${escapeHtml(dealClaimValue(proposal, "contactName"))}"></label>
        <label>Contact email (${escapeHtml(dealClaimStatus(proposal, "contactEmail"))})<input id="newDealContactEmail" type="email" value="${escapeHtml(dealClaimValue(proposal, "contactEmail"))}"></label>
        <label>Entity<select id="newDealEntity">${entityOptions}</select></label>
        <label>Round type (${escapeHtml(dealClaimStatus(proposal, "roundType"))})<input id="newDealRoundType" value="${escapeHtml(dealClaimValue(proposal, "roundType"))}"></label>
        <label>Stage (${escapeHtml(dealClaimStatus(proposal, "stage"))})<input id="newDealStage" value="${escapeHtml(dealClaimValue(proposal, "stage"))}"></label>
        <label>Amount being raised (${escapeHtml(dealClaimStatus(proposal, "amountBeingRaised"))})<input id="newDealAmountRaised" value="${escapeHtml(dealClaimValue(proposal, "amountBeingRaised"))}"></label>
        <label>Target fund size (${escapeHtml(dealClaimStatus(proposal, "targetFundSize"))})<input id="newDealTargetFundSize" value="${escapeHtml(dealClaimValue(proposal, "targetFundSize"))}"></label>
        <label>Minimum LP commitment (${escapeHtml(dealClaimStatus(proposal, "minimumLpCommitment"))})<input id="newDealMinimumLpCommitment" value="${escapeHtml(dealClaimValue(proposal, "minimumLpCommitment"))}"></label>
        <label>Co-investment availability (${escapeHtml(dealClaimStatus(proposal, "coInvestmentAvailability"))})<input id="newDealCoInvestmentAvailability" value="${escapeHtml(dealClaimValue(proposal, "coInvestmentAvailability"))}"></label>
        <label>Amount committed (${escapeHtml(dealClaimStatus(proposal, "amountCommitted"))})<input id="newDealAmountCommitted" value="${escapeHtml(dealClaimValue(proposal, "amountCommitted"))}"></label>
        <label>Amount remaining (${escapeHtml(dealClaimStatus(proposal, "amountRemaining"))})<input id="newDealAmountRemaining" value="${escapeHtml(dealClaimValue(proposal, "amountRemaining"))}"></label>
        <label>Historical / unfunded target difference (derived, non-current) (${escapeHtml(dealClaimStatus(proposal, "historicalTargetDifference"))})<input value="${escapeHtml(dealClaimValue(proposal, "historicalTargetDifference"))}" readonly></label>
        <label>Proposed check size (${escapeHtml(dealClaimStatus(proposal, "proposedCheckSize"))})<input id="newDealCheckSize" value="${escapeHtml(dealClaimValue(proposal, "proposedCheckSize"))}"></label>
        <label>Valuation / cap (${escapeHtml(dealClaimStatus(proposal, "valuationCap"))})<input id="newDealValuationCap" value="${escapeHtml(dealClaimValue(proposal, "valuationCap"))}"></label>
        <label>Security type (${escapeHtml(dealClaimStatus(proposal, "securityType"))})<input id="newDealSecurityType" value="${escapeHtml(dealClaimValue(proposal, "securityType"))}"></label>
        <label>Lead investor (${escapeHtml(dealClaimStatus(proposal, "leadInvestor"))})<input id="newDealLeadInvestor" value="${escapeHtml(dealClaimValue(proposal, "leadInvestor"))}"></label>
      </div>
      ${renderDealFieldEvidence(proposal, "stage")}
      <label>AI summary<textarea id="newDealSummary" rows="4">${escapeHtml(dealClaimValue(proposal, "dealSummary"))}</textarea></label>
      <label>Strategy / what the opportunity does<textarea id="newDealWhatCompanyDoes" rows="3">${escapeHtml(dealClaimValue(proposal, "whatCompanyDoes"))}</textarea></label>
      <label>Business model / fund strategy<textarea id="newDealBusinessModel" rows="3">${escapeHtml(dealClaimValue(proposal, "businessModel"))}</textarea></label>
      <label>Traction / deployment / revenue<textarea id="newDealTractionRevenue" rows="3">${escapeHtml(dealClaimValue(proposal, "tractionRevenue"))}</textarea></label>${renderDealFieldEvidence(proposal, "tractionRevenue")}
      <label>Portfolio / contracts / deployments<textarea id="newDealCustomers" rows="3">${escapeHtml(dealClaimValue(proposal, "customersContractsDeployments"))}</textarea></label>${renderDealFieldEvidence(proposal, "customersContractsDeployments")}
      <label>Financing terms<textarea id="newDealFinancingTerms" rows="3">${escapeHtml(dealClaimValue(proposal, "financingTerms"))}</textarea></label>${renderDealFieldEvidence(proposal, "financingTerms")}
      ${renderDealFieldEvidence(proposal, "historicalTargetDifference")}
      <label>Use of proceeds<textarea id="newDealUseOfProceeds" rows="3">${escapeHtml(dealClaimValue(proposal, "useOfProceeds"))}</textarea></label>
      <label>Key investment points<textarea id="newDealPoints" rows="4">${escapeHtml(dealClaimListText(proposal, "keyInvestmentPoints"))}</textarea></label>
      <label>Key risks<textarea id="newDealRisks" rows="4">${escapeHtml(dealClaimListText(proposal, "keyRisks"))}</textarea></label>
      <label>Next steps<textarea id="newDealNextSteps" rows="3">${escapeHtml(dealClaimListText(proposal, "nextSteps"))}</textarea></label>
      <label>Deadlines / dates<textarea id="newDealDeadlines" rows="3">${escapeHtml(dealClaimListText(proposal, "deadlines"))}</textarea></label>
      <label>Relevant URLs<textarea id="newDealUrls" rows="3">${escapeHtml(dealClaimListText(proposal, "relevantUrls"))}</textarea></label>
      <div class="checkbox-grid"><label class="checkbox-row"><input id="newDealEntityConfirmed" type="checkbox" ${proposal.entityConfirmed ? "checked" : ""}> Entity confirmed</label>
      ${isMasterEditor() ? `<label class="checkbox-row"><input id="newDealNoMatchConfirmed" type="checkbox" ${proposal.noExistingMatchConfirmed ? "checked" : ""}> ${inboxDiscovery?"I reviewed the original source and confirmed no existing investment match":"Confirm no existing investment match"}</label><label class="checkbox-row"><input id="newDealAmountConfirmed" type="checkbox" ${proposal.amountConfirmed ? "checked" : ""} ${proposal.dealData && proposal.dealData.proposedCheckSize && proposal.dealData.proposedCheckSize.evidenceStatus === "verified" ? "" : "disabled"}> Accept verified check size as pipeline amount</label>` : ""}</div>
      ${proposal.status === "pending" && canEditWorkspace() ? `<button class="secondary-button" type="button" data-action="save-new-deal" data-id="${escapeHtml(proposal.id)}">Save corrections</button>` : ""}
    </section>
    <section class="ai-detail-section"><h4>Key investment points</h4>${renderDealClaimList(proposal, "keyInvestmentPoints", "No investment points extracted.")}</section>
    <section class="ai-detail-section"><h4>Key risks</h4>${renderDealClaimList(proposal, "keyRisks", "No risks extracted.")}</section>
    <section class="ai-detail-section"><h4>Next steps and deadlines</h4>${renderDealClaimList(proposal, "nextSteps", "No next steps extracted.")}${renderDealClaimList(proposal, "deadlines", "No deadlines extracted.")}</section>
    <section class="ai-detail-section"><h4>Attachments</h4>${documents.length ? `<div class="digest-preview-list">${documents.map((document) => `<article class="digest-preview-item"><p class="highlight-value">${document.url ? `<a href="${escapeHtml(document.url)}" target="_blank" rel="noreferrer">${escapeHtml(document.name)}</a>` : escapeHtml(document.name || "Attachment")}</p><p class="update-meta">${escapeHtml(document.preservationStatus || "unresolved")} • ${escapeHtml(document.extractionStatus || "not-parsed")}${document.reason ? ` • ${escapeHtml(document.reason)}` : ""}</p></article>`).join("")}</div>` : '<p class="update-meta">No attachments.</p>'}</section>
    <section class="ai-detail-section"><h4>Review</h4><p class="update-meta">Status: ${escapeHtml(proposal.status)}</p>
      ${proposal.status === "pending" && canEditWorkspace() ? `<div class="card-actions">
        ${isMasterEditor() && proposal.sourceMessageKey && !inboxDiscovery ? `<button class="secondary-button" type="button" data-action="reanalyze-source-message" data-id="${escapeHtml(proposal.id)}">${proposal.opportunityId ? "Reanalyze source opportunities" : "Reanalyze source into opportunities"}</button>` : ""}
        ${isMasterEditor() && !decisionDocument ? `<button type="button" data-action="approve-new-deal" data-id="${escapeHtml(proposal.id)}">Approve as New Pipeline Deal</button>${!inboxDiscovery?`<select id="newDealExistingInvestment"><option value="">Select existing investment</option>${allInvestments.map((investment) => `<option value="${escapeHtml(investment.id)}">${escapeHtml(investment.company)} • ${escapeHtml(investment.entity)}</option>`).join("")}</select><button class="secondary-button" type="button" data-action="match-new-deal-existing" data-id="${escapeHtml(proposal.id)}">Match to Existing Investment</button>`:""}` : ""}
        <button class="secondary-button danger-button" type="button" data-action="reject-ai-proposal" data-id="${escapeHtml(proposal.id)}">Dismiss</button>
      </div>` : ""}
    </section>`;
}

function formatConfidence(value) {
  const parsed = Number(value);
  return Number.isFinite(parsed) && parsed > 0 ? `${Math.round(parsed)}%` : "Not scored";
}

function summarizeJsonValue(value) {
  if (value === null || value === undefined || value === "") {
    return "Not provided";
  }
  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }
  return JSON.stringify(value, null, 2);
}

function formatEvidenceStatus(status) {
  const normalized = String(status || "").trim().toLowerCase();
  if (normalized === "verified") {
    return "Verified";
  }
  if (normalized === "probable") {
    return "Probable";
  }
  return "Not verified";
}

function evidenceStatusClass(status) {
  const normalized = String(status || "").trim().toLowerCase();
  return normalized === "verified"
    ? "ai-evidence-verified"
    : normalized === "probable"
      ? "ai-evidence-probable"
      : "ai-evidence-unresolved";
}

function normalizeProposedChanges(value) {
  if (Array.isArray(value)) {
    return value;
  }
  if (value && typeof value === "object") {
    return Object.entries(value).map(([field, change]) =>
      change && typeof change === "object"
        ? { field, ...change }
        : { field, proposedValue: change }
    );
  }
  return [];
}

function getProposedChangeField(change) {
  return change.field || change.action || change.actionType || change.type || "Proposed change";
}

function getProposedChangeCurrentValue(change) {
  return change.currentValue !== undefined
    ? change.currentValue
    : change.current_value !== undefined
      ? change.current_value
      : change.current !== undefined
        ? change.current
        : "";
}

function getProposedChangeProposedValue(change) {
  return change.proposedValue !== undefined
    ? change.proposedValue
    : change.proposed_value !== undefined
      ? change.proposed_value
      : change.value !== undefined
        ? change.value
        : "";
}

function getProposedChangeEvidence(change) {
  return change.sourceEvidence || change.source_evidence || change.evidence || change.source || "";
}

function getAiUpdateSafety() {
  return window.AiUpdateSafety || {
    isVerified: (item) => String((item && item.evidenceStatus) || "").trim().toLowerCase() === "verified",
    sanitizeForActionableView: (analysis) => ({
      ...(analysis || {}),
      extractedFacts: [],
      proposedChanges: [],
      materialDevelopments: [],
      unverifiedClaims: Array.isArray(analysis && analysis.unverifiedClaims)
        ? analysis.unverifiedClaims
        : []
    })
  };
}

function renderUnverifiedClaims(value) {
  const claims = Array.isArray(value) ? value : [];
  if (!claims.length) {
    return '<p class="update-meta">No unverified claims returned.</p>';
  }

  return `
    <div class="ai-fact-list">
      ${claims
        .map(
          (claim) => `
            <article class="ai-extracted-item">
              <p class="dashboard-label">${escapeHtml(claim.source || "Unverified claim")}</p>
              <p class="highlight-value">${escapeHtml(claim.field || "Unlabeled claim")}: ${escapeHtml(summarizeJsonValue(claim.value))}</p>
              ${claim.currentValue ? `<p class="update-meta">Current claimed: ${escapeHtml(claim.currentValue)}</p>` : ""}
              <p class="update-meta"><strong>Source evidence:</strong> ${escapeHtml(claim.sourceEvidence || "Not verified")}</p>
              <span class="status-chip ${evidenceStatusClass(claim.evidenceStatus)}">${escapeHtml(formatEvidenceStatus(claim.evidenceStatus))}</span>
            </article>
          `
        )
        .join("")}
    </div>
  `;
}

function getAiWarningMessage(value) {
  return getAiUpdateSafety().warningMessage
    ? getAiUpdateSafety().warningMessage(value)
    : String(value || "").trim();
}

function formatEvidencePage(item) {
  const page = item && (item.sourcePage || item.source_page || item.pageNumber || item.page);
  return page ? `Page ${page}` : "";
}

function renderExtractedData(value) {
  if (!value || (typeof value === "object" && !Array.isArray(value) && !Object.keys(value).length)) {
    return '<p class="update-meta">No extracted information staged yet.</p>';
  }

  if (value && typeof value === "object" && !Array.isArray(value)) {
    if (Array.isArray(value.facts)) {
      return `
        <div class="ai-extracted-grid">
          ${value.facts
            .map(
              (fact) => `
                <article class="ai-extracted-item">
                  <p class="dashboard-label">${escapeHtml(fact.category || "Fact")}</p>
                  <pre>${escapeHtml(`${fact.field || "Unlabeled"}: ${summarizeJsonValue(fact.value)}`)}</pre>
                  <p class="update-meta">${escapeHtml([fact.unit, fact.period, fact.date && (getAiUpdateSafety().formatReportDateTime(fact.date) || fact.date), fact.factType, formatEvidencePage(fact)].filter(Boolean).join(" • ") || "No period or type")}</p>
                  ${fact.sourceEvidence ? `<p class="update-meta"><strong>Evidence:</strong> ${escapeHtml(fact.sourceEvidence)}</p>` : ""}
                </article>
              `
            )
            .join("")}
        </div>
      `;
    }
    return `
      <div class="ai-extracted-grid">
        ${Object.entries(value)
          .map(
            ([key, entry]) => `
              <article class="ai-extracted-item">
                <p class="dashboard-label">${escapeHtml(key)}</p>
                <pre>${escapeHtml(summarizeJsonValue(entry))}</pre>
              </article>
            `
          )
          .join("")}
      </div>
    `;
  }

  return `<pre class="ai-json-block">${escapeHtml(summarizeJsonValue(value))}</pre>`;
}

function renderMaterialDevelopments(value) {
  const developments = value && Array.isArray(value.materialDevelopments)
    ? value.materialDevelopments
    : [];
  if (!developments.length) {
    return '<p class="update-meta">No material developments staged yet.</p>';
  }

  return `
    <div class="ai-extracted-grid">
      ${developments
        .map(
          (development) => `
            <article class="ai-extracted-item">
              <p class="dashboard-label">${escapeHtml(development.category || "Development")}</p>
              <pre>${escapeHtml(development.summary || "Unlabeled development")}</pre>
              <p class="update-meta">${escapeHtml([formatEvidencePage(development), development.importance, development.riskLevel ? `${development.riskLevel} risk` : "", formatConfidence(development.confidence)].filter(Boolean).join(" • "))}</p>
              ${development.sourceEvidence ? `<p class="update-meta"><strong>Evidence:</strong> ${escapeHtml(development.sourceEvidence)}</p>` : ""}
            </article>
          `
        )
        .join("")}
    </div>
  `;
}

function renderProposedChanges(value) {
  const changes = normalizeProposedChanges(value);
  if (!changes.length) {
    return '<p class="update-meta">No proposed field-level changes staged yet.</p>';
  }

  return `
    <div class="ai-change-list">
      ${changes
        .map((change) => {
          const currentValue = getProposedChangeCurrentValue(change);
          const proposedValue = getProposedChangeProposedValue(change);
          return `
            <article class="ai-change-card">
              <div class="update-head">
                <h4>${escapeHtml(getProposedChangeField(change))}</h4>
                <span class="status-chip">${escapeHtml(formatConfidence(change.confidence))}</span>
              </div>
              <div class="ai-change-comparison">
                <div>
                  <p class="dashboard-label">Current</p>
                  <pre>${escapeHtml(summarizeJsonValue(currentValue))}</pre>
                </div>
                <div>
                  <p class="dashboard-label">Proposed</p>
                  <pre>${escapeHtml(summarizeJsonValue(proposedValue))}</pre>
                </div>
              </div>
              ${
                getProposedChangeEvidence(change)
                  ? `<p class="update-meta"><strong>Evidence:</strong> ${escapeHtml([formatEvidencePage(change), getProposedChangeEvidence(change)].filter(Boolean).join(" • "))}</p>`
                  : ""
              }
              ${
                change.notes
                  ? `<p class="update-meta"><strong>Notes:</strong> ${escapeHtml(change.notes)}</p>`
                  : ""
              }
            </article>
          `;
        })
        .join("")}
    </div>
  `;
}

function renderAiAnalysisReview() {
  if (!aiUpdateAnalysisReview) {
    return;
  }

  if (!latestAiUpdateAnalysis) {
    aiUpdateAnalysisReview.classList.add("hidden");
    aiUpdateAnalysisReview.innerHTML = "";
    return;
  }

  const analysis = getAiUpdateSafety().sanitizeForActionableView(latestAiUpdateAnalysis.analysis || {});
  const safety = getAiUpdateSafety();
  const investmentMatch = analysis.investmentMatch || {};
  const entityMatch = analysis.entityMatch || {};
  const selectedInvestment = aiAnalysisInvestmentField && aiAnalysisInvestmentField.value
    ? allInvestments.find((investment) => investment.id === aiAnalysisInvestmentField.value)
    : null;
  const selectedEntity = aiAnalysisEntityField && aiAnalysisEntityField.value
    ? aiAnalysisEntityField.value
    : "";
  const effectiveInvestmentId = selectedInvestment
    ? selectedInvestment.id
    : investmentMatch.investmentId || "";
  const effectiveInvestmentName = selectedInvestment
    ? selectedInvestment.company
    : investmentMatch.investmentName || "Unmatched";
  const effectiveEntity = selectedEntity || entityMatch.entityName || entityMatch.entityId || "";
  const rawWarnings = Array.isArray(analysis.warnings)
    ? analysis.warnings.map(getAiWarningMessage).filter(Boolean)
    : [];
  const rawUnresolved = Array.isArray(analysis.unresolved)
    ? analysis.unresolved.map(getAiWarningMessage).filter(Boolean)
    : [];
  const facts = Array.isArray(analysis.extractedFacts) ? analysis.extractedFacts : [];
  const materialDevelopments = Array.isArray(analysis.materialDevelopments) ? analysis.materialDevelopments : [];
  const whatChanged = Array.isArray(analysis.whatChanged) ? analysis.whatChanged : [];
  const proposedChanges = Array.isArray(analysis.proposedChanges) ? analysis.proposedChanges : [];
  const unverifiedClaims = Array.isArray(analysis.unverifiedClaims) ? analysis.unverifiedClaims : [];
  const userFacingWarnings = Array.isArray(analysis.userFacingWarnings) && analysis.userFacingWarnings.length
    ? analysis.userFacingWarnings.map(getAiWarningMessage).filter(Boolean)
    : safety.buildUserFacingWarnings
      ? safety.buildUserFacingWarnings({ ...analysis, unverifiedClaims })
      : [];
  const warnings = userFacingWarnings.length ? userFacingWarnings : rawWarnings.concat(rawUnresolved);
  const source = latestAiUpdateAnalysis.source || {};
  const diagnostics = latestAiUpdateAnalysis.diagnostics || source.diagnostics || {};
  const needsMatch = !effectiveInvestmentId;
  const hasVerifiedProposedChange = proposedChanges.some((change) => safety.isVerified(change));
  const hasVerifiedMaterialDevelopment = materialDevelopments.some((development) => safety.isVerified(development));
  const hasVerifiedFact = facts.some((fact) => safety.isVerified(fact) && fact.sourceEvidence);
  const canCreateProposal = !needsMatch && (hasVerifiedProposedChange || hasVerifiedMaterialDevelopment || hasVerifiedFact);
  const sourceDescription = [
    source.sourceType,
    source.filename,
    source.pageCount ? `${source.pageCount} pages` : "",
    source.sender,
    source.subject
  ].filter(Boolean).join(" • ");

  aiUpdateAnalysisReview.classList.remove("hidden");
  aiUpdateAnalysisReview.innerHTML = `
    <section class="ai-detail-section">
      <div class="panel-header">
        <div>
          <h4>Analysis Review</h4>
          <p class="section-copy">Review this result before creating a pending inbox proposal.</p>
        </div>
        <span class="status-chip">${escapeHtml(formatDisplayDate(latestAiUpdateAnalysis.analyzedAt))}</span>
      </div>
      <div class="company-summary-grid">
        <article class="company-summary-card">
          <p class="dashboard-label">Matched investment</p>
          <p class="highlight-value">${escapeHtml(effectiveInvestmentName)}</p>
          <p class="update-meta">${escapeHtml(formatConfidence(investmentMatch.confidence))}</p>
          <p class="update-meta">${escapeHtml(investmentMatch.reason || "No reason provided.")}</p>
        </article>
        <article class="company-summary-card">
          <p class="dashboard-label">Matched entity</p>
          <p class="highlight-value">${escapeHtml(effectiveEntity || "Unresolved")}</p>
          <p class="update-meta">${escapeHtml(formatConfidence(entityMatch.confidence))}</p>
          <p class="update-meta">${escapeHtml(entityMatch.reason || "No reason provided.")}</p>
        </article>
      </div>
      ${sourceDescription ? `<p class="update-meta">${escapeHtml(sourceDescription)}</p>` : ""}
      ${
        diagnostics.totalPages
          ? `<p class="update-meta">Coverage: ${escapeHtml(String(diagnostics.pagesAnalyzed ? diagnostics.pagesAnalyzed.length : 0))}/${escapeHtml(String(diagnostics.totalPages))} pages analyzed • ${escapeHtml(String(diagnostics.extractedCharacterCount || 0))} extracted characters</p>`
          : ""
      }
    </section>

    <section class="ai-detail-section">
      <h4>Warnings / Needs Review</h4>
      ${
        needsMatch || warnings.length
          ? `<div class="ai-warning-list">${[
              needsMatch ? "Choose an investment before creating the proposal." : "",
              ...warnings
            ]
              .filter(Boolean)
              .map((item) => `<p>${escapeHtml(item)}</p>`)
              .join("")}</div>`
          : '<p class="update-meta">No warnings returned.</p>'
      }
    </section>

    <section class="ai-detail-section">
      <h4>Unverified Claims / Needs Review</h4>
      ${renderUnverifiedClaims(unverifiedClaims)}
    </section>

    <section class="ai-detail-section">
      <h4>What Changed</h4>
      ${
        whatChanged.length
          ? `<ul class="ai-bullet-list">${whatChanged.map((item) => `<li>${escapeHtml(item)}</li>`).join("")}</ul>`
          : '<p class="update-meta">No material change summary returned.</p>'
      }
    </section>

    <section class="ai-detail-section">
      <h4>Material Developments</h4>
      ${
        materialDevelopments.length
          ? `<div class="ai-fact-list">${materialDevelopments
              .map(
                (development) => `
                  <article class="ai-extracted-item">
                    <p class="dashboard-label">${escapeHtml(development.category || "Development")}</p>
                    <p class="highlight-value">${escapeHtml(development.summary || "Unlabeled development")}</p>
                    <p class="update-meta">${escapeHtml([formatEvidencePage(development), development.importance, development.riskLevel ? `${development.riskLevel} risk` : "", formatConfidence(development.confidence)].filter(Boolean).join(" • "))}</p>
                    <p class="update-meta"><strong>Source evidence:</strong> ${escapeHtml(development.sourceEvidence || "Not verified")}</p>
                    <span class="status-chip ${evidenceStatusClass(development.evidenceStatus)}">${escapeHtml(formatEvidenceStatus(development.evidenceStatus))}</span>
                  </article>
                `
              )
              .join("")}</div>`
          : '<p class="update-meta">No material developments returned.</p>'
      }
    </section>

    ${renderApprovedReportMetrics({
      aiMetrics: Array.isArray(analysis.reportMetrics) ? analysis.reportMetrics : [],
      expectedMoic: analysis.expectedMoic
    })}

    <section class="ai-detail-section">
      <h4>Structured Facts</h4>
      ${
        facts.length
          ? `<div class="ai-fact-list">${facts
              .map(
                (fact) => `
                  <article class="ai-extracted-item">
                    <p class="dashboard-label">${escapeHtml(fact.category || "Fact")}</p>
                    <p class="highlight-value">${escapeHtml(fact.field || "Unlabeled fact")}: ${escapeHtml(summarizeJsonValue(fact.value))}</p>
                    <p class="update-meta">${escapeHtml([fact.unit, fact.period, fact.date && (getAiUpdateSafety().formatReportDateTime(fact.date) || fact.date), fact.factType, formatEvidencePage(fact)].filter(Boolean).join(" • ") || "No period or type")}</p>
                    <p class="update-meta"><strong>Source evidence:</strong> ${escapeHtml(fact.sourceEvidence || "Not verified")}</p>
                    <div class="ai-evidence-row">
                      <span class="status-chip ${evidenceStatusClass(fact.evidenceStatus)}">${escapeHtml(formatEvidenceStatus(fact.evidenceStatus))}</span>
                      <span class="status-chip">${escapeHtml(formatConfidence(fact.confidence))}</span>
                    </div>
                  </article>
                `
              )
              .join("")}</div>`
          : '<p class="update-meta">No extracted facts returned.</p>'
      }
    </section>

    <section class="ai-detail-section">
      <h4>Proposed Changes</h4>
      ${
        proposedChanges.length
          ? `<div class="ai-change-list">${proposedChanges
              .map(
                (change) => `
                  <article class="ai-change-card ${change.riskLevel === "high" ? "ai-change-card-high-risk" : ""}">
                    <div class="update-head">
                      <h4>${escapeHtml(change.field || change.actionType || "Proposed change")}</h4>
                      <span class="status-chip">${escapeHtml(change.riskLevel || "medium")} risk</span>
                    </div>
                    <div class="ai-change-comparison">
                      <div><p class="dashboard-label">Previous / recorded</p><pre>${escapeHtml(summarizeJsonValue(change.currentValue))}</pre></div>
                      <div><p class="dashboard-label">Proposed</p><pre>${escapeHtml(summarizeJsonValue(change.proposedValue))}</pre></div>
                    </div>
                    <p class="update-meta">${escapeHtml([change.period, change.date && (getAiUpdateSafety().formatReportDateTime(change.date) || change.date), formatConfidence(change.confidence)].filter(Boolean).join(" • "))}</p>
                    <p class="update-meta"><strong>Source evidence:</strong> ${escapeHtml([formatEvidencePage(change), change.sourceEvidence || "Not verified"].filter(Boolean).join(" • "))}</p>
                    <span class="status-chip ${evidenceStatusClass(change.evidenceStatus)}">${escapeHtml(formatEvidenceStatus(change.evidenceStatus))}</span>
                    ${change.notes ? `<p class="update-meta">${escapeHtml(change.notes)}</p>` : ""}
                  </article>
                `
              )
              .join("")}</div>`
          : '<p class="update-meta">No proposed changes returned.</p>'
      }
    </section>

    <div class="card-actions">
      <button type="button" data-action="create-ai-analysis-proposal"${canCreateProposal ? "" : " disabled"}>Create Proposal</button>
      <button type="button" class="secondary-button" data-action="focus-ai-analysis-investment">Change Investment</button>
      <button type="button" class="secondary-button" data-action="focus-ai-analysis-entity">Change Entity</button>
      <button type="button" class="secondary-button danger-button" data-action="cancel-ai-analysis">Cancel</button>
    </div>
  `;
}

function getCurrentAiAnalysisPdfFile() {
  return aiAnalysisPdfFileField && aiAnalysisPdfFileField.files
    ? aiAnalysisPdfFileField.files[0] || null
    : null;
}

function isPdfFile(file) {
  return Boolean(file && /\.pdf$/i.test(file.name || ""));
}

function getDisplayedAiAnalysisPdfName() {
  const text = aiAnalysisPdfFileName ? aiAnalysisPdfFileName.textContent.trim() : "";
  return text && text !== "No PDF selected." ? text : "";
}

function clearLatestAiAnalysisResult() {
  latestAiUpdateAnalysis = null;
  renderAiAnalysisReview();
}

function syncAiAnalysisPdfSelection() {
  const file = getCurrentAiAnalysisPdfFile();
  if (file && isPdfFile(file)) {
    if (aiAnalysisSourceTypeField) {
      aiAnalysisSourceTypeField.value = "PDF";
    }
    if (aiAnalysisPdfFileName) {
      aiAnalysisPdfFileName.textContent = file.name;
    }
    if (aiAnalysisPdfFileStatus) {
      aiAnalysisPdfFileStatus.textContent = "PDF selected";
    }
    return file;
  }

  if (aiAnalysisPdfFileName) {
    aiAnalysisPdfFileName.textContent = "No PDF selected.";
  }
  if (aiAnalysisPdfFileStatus) {
    aiAnalysisPdfFileStatus.textContent = "No PDF selected";
  }
  return null;
}

function openAiUpdateAnalyzer() {
  if (!aiUpdateAnalyzerPanel) {
    return;
  }
  renderAiAnalysisInvestmentOptions();
  renderConfiguredEntitySelects();
  aiUpdateAnalyzerPanel.classList.remove("hidden");
  clearLatestAiAnalysisResult();
  syncAiAnalysisPdfSelection();
  if (aiUpdateInboxMessage) {
    aiUpdateInboxMessage.textContent = "";
  }
}

function closeAiUpdateAnalyzer() {
  if (aiUpdateAnalysisForm) {
    aiUpdateAnalysisForm.reset();
  }
  syncAiAnalysisPdfSelection();
  if (aiUpdateAnalyzerPanel) {
    aiUpdateAnalyzerPanel.classList.add("hidden");
  }
  clearLatestAiAnalysisResult();
}

function buildProposalPayloadFromAnalysis() {
  if (!latestAiUpdateAnalysis) {
    return null;
  }

  const analysis = getAiUpdateSafety().sanitizeForActionableView(latestAiUpdateAnalysis.analysis || {});
  const source = latestAiUpdateAnalysis.source || {};
  const selectedInvestment = aiAnalysisInvestmentField && aiAnalysisInvestmentField.value
    ? allInvestments.find((investment) => investment.id === aiAnalysisInvestmentField.value)
    : null;
  const investmentId = selectedInvestment
    ? selectedInvestment.id
    : (analysis.investmentMatch && analysis.investmentMatch.investmentId) || "";
  const selectedEntity = aiAnalysisEntityField && aiAnalysisEntityField.value
    ? aiAnalysisEntityField.value
    : "";
  const entityId = selectedEntity || (analysis.entityMatch && (analysis.entityMatch.entityId || analysis.entityMatch.entityName)) || "";

  if (!investmentId) {
    throw new Error("Choose an investment before creating the proposal.");
  }

  return {
    investmentId,
    entityId,
    sourceType: source.sourceType,
    sourceIdentifier: source.sourceIdentifier || [source.sender, source.subject, source.sourceDate].filter(Boolean).join(" | "),
    sourceDate: source.sourceDate,
    sender: source.sender,
    subject: source.subject,
    confidenceScore: analysis.investmentMatch ? analysis.investmentMatch.confidence : 0,
    matchReason: [
      analysis.investmentMatch && analysis.investmentMatch.reason,
      analysis.entityMatch && analysis.entityMatch.reason,
      selectedInvestment ? "Investment manually selected in the review form." : "",
      selectedEntity ? "Entity manually selected in the review form." : ""
    ]
      .filter(Boolean)
      .join(" "),
    summary: Array.isArray(analysis.whatChanged) && analysis.whatChanged.length
      ? analysis.whatChanged.map((item) => `• ${item}`).join("\n")
      : "AI analysis completed; review extracted facts and proposed changes.",
    extractedData: {
      facts: analysis.extractedFacts || [],
      warnings: analysis.warnings || [],
      unresolved: analysis.unresolved || [],
      candidates: analysis.candidates || [],
      materialDevelopments: analysis.materialDevelopments || [],
      unverifiedClaims: analysis.unverifiedClaims || [],
      source: {
        filename: source.filename || "",
        pageCount: source.pageCount || 0,
        diagnostics: latestAiUpdateAnalysis.diagnostics || source.diagnostics || {},
        originalText: source.sourceType === "PDF" ? "" : source.sourceText
      },
      analyzedAt: latestAiUpdateAnalysis.analyzedAt
    },
    proposedChanges: analysis.proposedChanges || [],
    documents: latestAiUpdateAnalysis.document ? [latestAiUpdateAnalysis.document] : [],
    status: "pending"
  };
}

function renderAiEmailIntakeResult(result) {
  if (!aiEmailIntakeResult) {
    return;
  }
  if (!result) {
    aiEmailIntakeResult.classList.add("hidden");
    aiEmailIntakeResult.innerHTML = "";
    return;
  }

  const allRows = Array.isArray(result.results) ? result.results : [];
  const rows = allRows.slice(0, 50);
  aiEmailIntakeResult.classList.remove("hidden");
  aiEmailIntakeResult.innerHTML = `
    <div class="update-head">
      <div>
        <p class="dashboard-label">Microsoft 365 intake</p>
        <h3>${result.error ? "Microsoft 365 check failed" : `${escapeHtml(String(result.proposalsCreated || 0))} proposal${Number(result.proposalsCreated || 0) === 1 ? "" : "s"} created`}</h3>
        <p class="update-meta">
          Checked ${escapeHtml(String(result.checked || 0))} • Processed ${escapeHtml(String(result.processed || 0))} • Skipped ${escapeHtml(String(result.skipped || 0))} • Failed ${escapeHtml(String(result.failed || 0))}
        </p>
      </div>
      <span class="status-chip">${escapeHtml(result.folderName || aiEmailIntakeConfig.folderName || "Microsoft 365")}</span>
    </div>
    ${Number.isInteger(result.scannedMessages) ? `<p class="update-meta">Scanned routing metadata for ${escapeHtml(String(result.scannedMessages))} messages.${result.scanLimitReached ? " The scan limit was reached; older messages may remain." : ""}</p>` : ""}
    ${
      rows.length
        ? `<div class="digest-preview-list">${rows
            .map(
              (row) => `
                <article class="digest-preview-item">
                  <p class="highlight-value">${escapeHtml(row.subject || "Subject not available")}</p>
                  <p class="update-meta">${escapeHtml([row.sender, row.receivedDateTime ? `Received ${formatDiagnosticDateTime(row.receivedDateTime)}` : "", row.status, row.reason].filter(Boolean).join(" • "))}</p>
                  ${row.attention?.label ? `<p class="highlight-value">${escapeHtml(row.attention.label)}. No proposal was staged; see preserved source review.</p>` : ""}
                  ${isMasterEditor() && row.recoveryGraphMessageId ? `<button type="button" class="secondary-button" data-recover-skipped-id="${escapeHtml(row.recoveryGraphMessageId)}">Reanalyze skipped source</button> <button type="button" class="secondary-button" data-inspect-skipped-id="${escapeHtml(row.recoveryGraphMessageId)}">Inspect source (read only)</button>` : ""}
                </article>
              `
            )
            .join("")}</div>`
        : ""
    }
    ${allRows.length > rows.length ? `<p class="update-meta">Showing ${rows.length} of ${allRows.length} source outcomes.</p>` : ""}
    ${result.error ? `<p class="update-meta">${escapeHtml(result.error)}</p>` : ""}
  `;
}

function formatDiagnosticBytes(value) {
  const bytes = Number(value) || 0;
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function formatDiagnosticDateTime(value) {
  return getAiUpdateSafety().formatReportDateTime(value) || "Not available";
}

function renderAiEmailIntakePreview(result) {
  if (!aiEmailIntakePreviewResult) return;
  if (!result) {
    aiEmailIntakePreviewResult.classList.add("hidden");
    aiEmailIntakePreviewResult.innerHTML = "";
    return;
  }
  const messages = Array.isArray(result.messages) ? result.messages : [];
  const limits = result.limits || {};
  aiEmailIntakePreviewResult.classList.remove("hidden");
  aiEmailIntakePreviewResult.innerHTML = `
    <div class="update-head">
      <div>
        <p class="dashboard-label">Read-only Microsoft 365 preview</p>
        <h3>${result.error ? "Unable to load intake preview" : `${escapeHtml(String(messages.length))} message${messages.length === 1 ? "" : "s"} in the intake window`}</h3>
        <p class="update-meta">${escapeHtml(result.mailbox || aiEmailIntakeConfig.mailboxUser || "Configured mailbox")} • ${escapeHtml(result.folderName || aiEmailIntakeConfig.folderName || "AI Investment Updates")} • up to ${escapeHtml(String(result.maxMessagesPerRun || aiEmailIntakeConfig.maxMessagesPerRun || 0))} eligible messages</p>
      </div>
      <span class="status-chip">No state changes</span>
    </div>
    ${Number.isInteger(result.scannedMessages) ? `<p class="update-meta">Scanned routing metadata for ${escapeHtml(String(result.scannedMessages))} messages. Only eligible messages are shown.${result.scanLimitReached ? " The scan limit was reached; older messages may remain." : ""}</p>` : ""}
    ${result.error ? "" : `<p class="update-meta">Projected attachment budget: ${escapeHtml(formatDiagnosticBytes(limits.maxMessageBytes))} per message, ${escapeHtml(formatDiagnosticBytes(limits.maxRunBytes))} per run. Actual decoded bytes are validated only during intake.</p>`}
    ${messages.map((message, index) => {
      const state = message.state || {};
      const allowlist = message.allowlist || {};
      const attachments = Array.isArray(message.attachments) ? message.attachments : [];
      return `
        <article class="intake-preview-message">
          <div class="update-head">
            <div>
              <p class="dashboard-label">${escapeHtml(`Window ${index + 1}`)}</p>
              <h4>${escapeHtml(message.subject || "No subject")}</h4>
              <p class="update-meta">${escapeHtml(message.sender || "Unknown sender")} • ${escapeHtml(formatDiagnosticDateTime(message.receivedDateTime))}</p>
            </div>
            <span class="status-chip">${escapeHtml(message.eligibilityStatus || "unknown")}</span>
          </div>
          <p>${escapeHtml(message.eligibilityReason || "")}</p>
          ${isMasterEditor() && allowlist.allowed && state.status === "skipped" && !(state.proposalIds || []).length && message.graphMessageId ? `<button type="button" class="secondary-button" data-inspect-skipped-id="${escapeHtml(message.graphMessageId)}">Inspect source (read only)</button>` : ""}
          <dl class="intake-preview-metadata">
            <div><dt>Graph ID</dt><dd>${escapeHtml(message.graphMessageId || "Missing")}</dd></div>
            <div><dt>Internet Message ID</dt><dd>${escapeHtml(message.internetMessageId || "Missing")}</dd></div>
            <div><dt>State</dt><dd>${escapeHtml(state.found ? state.status || "unknown" : "No entry")}</dd></div>
            <div><dt>Allowlist</dt><dd>${escapeHtml(allowlist.allowed ? "Allowed" : "Blocked")} · sender ${escapeHtml(allowlist.senderRuleConfigured ? allowlist.senderMatch ? "matched" : "not matched" : "rule not configured")} · domain ${escapeHtml(allowlist.domainRuleConfigured ? allowlist.domainMatch ? "matched" : "not matched" : "rule not configured")}</dd></div>
            <div><dt>Attachments</dt><dd>${escapeHtml(String(message.attachmentCount || 0))}${message.attachmentCountTruncated ? "+ (window truncated)" : ""}</dd></div>
            <div><dt>Projected budget</dt><dd>${escapeHtml(formatDiagnosticBytes(message.projectedMessageAttachmentBytes))} message · ${escapeHtml(formatDiagnosticBytes(message.projectedRunAttachmentBytesAfterMessage))} cumulative run</dd></div>
          </dl>
          ${attachments.length ? `<div class="intake-preview-attachments">${attachments.map((attachment) => `
            <div>
              <strong>${escapeHtml(attachment.name || "Unnamed attachment")}</strong>
              <span>${escapeHtml(attachment.contentType || "Unknown type")} · ${escapeHtml(formatDiagnosticBytes(attachment.size))} · ${escapeHtml(attachment.status || "unknown")}</span>
              <small>${escapeHtml(attachment.reason || "")}</small>
            </div>
          `).join("")}</div>` : ""}
        </article>
      `;
    }).join("")}
    ${result.error ? `<p class="form-message">${escapeHtml(result.error)}</p>` : ""}
  `;
}

function renderBvIntelligenceStatus() {
  if (!bvIntelligenceStatus) return;
  const build = getAiUpdateSafety().buildBvIntelligenceStatus;
  if (typeof build !== "function") { bvIntelligenceStatus.textContent = "Intelligence status unavailable. Refresh the app."; return; }
  const status = build(aiEmailIntakeConfig, latestBvManualRun);
  const metric = key => status.counts[key] === null ? "—" : String(status.counts[key]);
  bvIntelligenceStatus.innerHTML = `
    <div class="update-head">
      <div><h3>BV Intelligence</h3><p class="update-meta">${escapeHtml(status.scope)} • Human approval required</p></div>
      <span class="status-chip">${escapeHtml(status.mode)}</span>
    </div>
    <p class="update-meta">${escapeHtml(status.recorded ? status.kind + " • " + status.status : status.status)}${status.timestamp ? " • " + escapeHtml(formatDiagnosticDateTime(status.timestamp)) : ""}</p>
    ${status.recorded ? `<p class="update-meta">Checked ${metric("checked")} • Processed ${metric("processed")} • Skipped ${metric("skipped")} • Failed ${metric("failed")} • Proposals ${metric("proposalsCreated")}</p>` : ""}
    ${status.scanLimitReached ? '<p class="update-meta">Scan limit reached; older messages may remain. This is not full portfolio coverage.</p>' : ""}
    ${status.recorded && status.kind === "Single-source recovery" ? '<p class="update-meta">This recovery covers one selected source, not the entire inbox.</p>' : ""}
    ${status.status === "Failed" || status.status === "Interrupted" ? '<p class="update-meta">Review the previous run before starting another check.</p>' : ""}

    ${isMasterEditor() ? '<button type="button" class="secondary-button" id="bvMonitorCheck">Check automatic monitoring status</button><p class="update-meta" id="bvMonitorHealth" aria-live="polite"></p>' : ""}
  `;
  const button = document.getElementById("bvMonitorCheck");
  const output = document.getElementById("bvMonitorHealth");
  if (button && output) addListener(button, "click", async () => {
    const scope = bvTaskScopeKey();
    if (!scope || !isMasterEditor() || button.disabled) return;
    const current = () => scope === bvTaskScopeKey() && isMasterEditor() && document.getElementById("bvMonitorHealth") === output;
    button.disabled = true;
    output.textContent = "Reading monitoring status…";
    try {
      const result = await fetchJson("/api/ai-email-intake/monitor-status");
      if (!current()) return;
      const health = result.health;
      if (!health) { output.textContent = "Monitoring status unavailable."; return; }
      const parts = [health.enabled ? (health.configured ? "Automatic monitoring enabled — every 15 minutes" : "Automatic monitoring needs configuration") : "Automatic monitoring disabled"];
      const labels = { idle: "Idle", running: "Running", "catching-up": "Catching up", error: "Failed", unknown: "Unknown" };
      parts.push("Last poll state: " + (labels[health.status] || "Unknown"));
      if (Number.isSafeInteger(health.configuredSenderCount) && health.configuredSenderCount >= 0) {
        parts.push("Configured exact senders: " + health.configuredSenderCount);
        if (health.lastCompletedAt && Number.isSafeInteger(health.lastFinishedSenderCount) && health.lastFinishedSenderCount >= 0) {
          parts.push("Last finished run sender count: " + health.lastFinishedSenderCount);
          if (health.configuredSenderCount !== health.lastFinishedSenderCount) parts.push("Sender count changed since the last finished run");
        } else parts.push("Last finished run sender count unavailable");
      }
      if (health.lastAttemptAt) parts.push("Attempt: " + formatDiagnosticDateTime(health.lastAttemptAt));
      if (health.lastCompletedAt) parts.push("Last finished: " + formatDiagnosticDateTime(health.lastCompletedAt));
      if (health.checkpointAt) parts.push("Checkpoint: " + formatDiagnosticDateTime(health.checkpointAt));
      if (health.lastCompletedAt && health.status !== "running" && !health.lockActive) {
        const n = k => Number.isSafeInteger(health.counts?.[k]) && health.counts[k] >= 0 ? health.counts[k] : "—";
        parts.push("Last run counts: checked " + n("checked") + ", processed " + n("processed") + ", skipped " + n("skipped") + ", failed " + n("failed") + ", proposals " + n("proposalsCreated"));
      }
      if (health.backlogRemaining) parts.push("Backlog remains");
      if (health.nextRetryAt) parts.push("Retry eligible: " + formatDiagnosticDateTime(health.nextRetryAt));
      const discovery=result.discoveryHealth;
      if(discovery) parts.push("Business Inbox discovery: "+(discovery.enabled&&discovery.configured?"enabled — all senders, 15 minutes; initial seven-day catch-up":"disabled or needs configuration")+
        "; state "+discovery.status+"; checkpoint "+(discovery.checkpointAt?formatDiagnosticDateTime(discovery.checkpointAt):"not established")+
        "; last run checked "+(discovery.counts?.checked??"—")+", candidates "+(discovery.counts?.proposalsCreated??"—")+(discovery.backlogRemaining?"; backlog remains":""));
      const portfolio=result.portfolioCorrespondenceHealth;
      if(portfolio) parts.push("Existing investment correspondence: "+(portfolio.enabled&&portfolio.configured?"enabled — all senders, 15 minutes; review only":"disabled or needs configuration")+
        "; state "+portfolio.status+"; checkpoint "+(portfolio.checkpointAt?formatDiagnosticDateTime(portfolio.checkpointAt):"not established")+(portfolio.backlogRemaining?"; backlog remains":""));
      output.textContent = parts.join(" • ");
    } catch {
      if (current()) output.textContent = "Monitoring status unavailable. No intake was started.";
    } finally { if (current()) button.disabled = false; }
  });
}


function mountReportReview(host) {
  const owner = currentUser.email;
  const records = new Map();
  const panel = document.createElement("details");
  panel.id = "bvInspectedReports";
  host.append(panel);
  function draw() {
    panel.replaceChildren();
    panel.hidden = !records.size;
    if (!records.size) return;
    const rows = getAiUpdateSafety().reviewInspections([...records.values()]);
    const summary = getAiUpdateSafety().sessionInspectionSummary([...records.values()]);
    const held = rows.filter(row=>row.hold).length;
    const heading = document.createElement("summary");
    heading.textContent = "Inspected historical sources • "+summary.total+" inspected • "+summary.ready+" unheld controlled previews • "+held+" held";
    panel.append(heading);
    const note = document.createElement("p");
    note.textContent = "Session-only source snapshots across date windows. Reinspecting the same exact source replaces its row while the server instance remains the same. No approved coverage or saved marks change. Reinspect the original before staging.";
    panel.append(note);
    const tally=document.createElement("p");
    tally.textContent=summary.groups.map(g=>g.label+": "+g.count).join(" • ");
    panel.append(tally);
    const copy=document.createElement("button"),copyStatus=document.createElement("p");
    copy.type="button";copy.className="secondary-button";copy.textContent="Copy session review summary";
    copy.disabled=!navigator.clipboard?.writeText;
    copyStatus.setAttribute("role","status");
    copyStatus.textContent="Metadata only; excludes subjects, senders, filenames, IDs, tokens and financial excerpts. No email is sent.";
    copy.onclick=async()=>{
      if(!panel.isConnected||!isMasterEditor()||currentUser.email!==owner||!navigator.clipboard?.writeText)return;
      try{
        await navigator.clipboard.writeText(getAiUpdateSafety().formatSessionInspectionSummary([...records.values()]));
        if(copyStatus.isConnected)copyStatus.textContent="Session review summary copied. No records were saved or email sent.";
      }catch{if(copyStatus.isConnected)copyStatus.textContent="Clipboard unavailable. Review the list below.";}
    };
    panel.append(copy,copyStatus);
    const fallback=document.createElement("details"),fallbackTitle=document.createElement("summary"),safeText=document.createElement("pre");
    fallbackTitle.textContent="View metadata-only summary";
    safeText.className="update-meta";safeText.style && (safeText.style.whiteSpace="pre-wrap");
    safeText.textContent=getAiUpdateSafety().formatSessionInspectionSummary([...records.values()]);
    fallback.append(fallbackTitle,safeText);
    panel.append(fallback);
    const portals=rows.filter(row=>row.category==="portal").length;
    const ambiguous=rows.filter(row=>row.guide?.clues.length>1).length;
    if(portals||ambiguous) {
      const summary=document.createElement("p");
      summary.textContent=portals+" portal notices on hold • "+ambiguous+" with multiple possible positions. Possible matches never count toward coverage.";
      panel.append(summary);
    }
    const plan = typeof getBvVisibleCoverage==="function" ?
      getAiUpdateSafety().recoveryPlan([...records.values()],getBvVisibleCoverage()) : null;
    if(plan) {
      const overview=document.createElement("section");
      const line=(node,tag,value)=>{
        const el=document.createElement(tag);
        el.textContent=value;
        node.append(el);
        return el;
      };
      line(overview,"h4","Historical review by holding");
      line(overview,"p","Quarter lists show unheld previews only, not approved reports. Gaps refer only to this session. "+plan.unmatched+" review entries without a unique visible private-position link.");
      for(const group of plan.reviewed) {
        const item=line(overview,"article","");
        item.className="digest-preview-item";
        line(item,"strong",group.company+" • "+group.entity);
        line(item,"p",(group.date?"Latest saved report: "+group.date:"No dated report saved")+" • "+group.held+" held");
        line(item,"p","For review: "+(group.periods.join(", ")||"None"));
        if(group.gaps.length)line(item,"p","Between previews, check: "+group.gaps.join(", "));
      }
      const remaining=line(overview,"details","");
      line(remaining,"summary",plan.outstanding.length+" missing or overdue positions without an unheld quarterly preview");
      for(const p of plan.outstanding)line(remaining,"p",p.company+" • "+p.entity+" • "+(p.date||"No dated report"));
      panel.append(overview);
    }
    for (const row of rows) {
      const item = document.createElement("article");
      item.className = "digest-preview-item";
      const title = document.createElement("strong");
      title.textContent = [row.company,row.entity,row.period].filter(Boolean).join(" • ") || (row.shared ? "Shared issuer report" : "Unresolved holding");
      const source = document.createElement("p");
      source.textContent = [row.date,row.subject].filter(Boolean).join(" • ");
      const decision = document.createElement("p");
      decision.textContent = row.hold ? "Held: "+row.hold : "Review original passages";
      item.append(title,source,decision);
      if(row.documentCues?.types.length||row.documentCues?.owners.length){
        const cues=document.createElement("p");
        cues.textContent="Document heading cues only: "+(row.documentCues.types.join("; ")||"Type unconfirmed")+
          " • Unverified owner-name cues: "+(row.documentCues.owners.join("; ")||"None found");
        item.append(cues);
      }
      if (row.shared) {
        for(const position of row.shared) {
          const owner=document.createElement("p");
          owner.textContent="Shared issuer report: "+position.company+" • "+position.entity;
          item.append(owner);
        }
      }
      if (row.guide) {
        const detail=document.createElement("p");
        detail.textContent=row.guide.guidance;
        item.append(detail);
        for(const clue of row.guide.clues) {
          const hint=document.createElement("p");
          hint.textContent="Possible match only: "+clue;
          item.append(hint);
        }
      }
      panel.append(item);
    }
    const clear = document.createElement("button");
    clear.type = "button";
    clear.textContent = "Clear session inspection list";
    clear.onclick = () => { records.clear(); draw(); };
    panel.append(clear);
  }
  const attempts = new Set();
  const groupOf = row => JSON.stringify([row.company,row.entity,row.period].map(s=>s.trim().toLowerCase().replace(/\s+/g," ")));
  const attemptNotice = "Staging attempted this session — check the pending inbox";
  const keyFor = result => /^[a-f0-9]{64}$/.test(result?.sourceReviewKey||"") ? result.sourceReviewKey : "";
  panel.reserveReport = (token,result) => {
    const key = keyFor(result);
    const row = records.get(key);
    if (!row || !panel.isConnected || !isMasterEditor() || currentUser.email !== owner ||
      row.selectionToken!==token || row.previewFingerprint!==result.recoveryPreview?.previewFingerprint ||
      row.category!=="controlled-report")
      return "Reinspect this source before staging.";
    const reviewed = getAiUpdateSafety().reviewInspections([...records].map(([id,r])=>({...r,id})));
    const current = reviewed.find(r=>r.id===key);
    if (!current || current.hold) return current?.hold || "Inspect the report again.";
    const group = groupOf(row);
    if (attempts.has(group)) return attemptNotice;
    attempts.add(group);
    row.hold = attemptNotice;
    draw();
    return "";
  };
  panel.recordInspection = (token,result) => {
    if (!panel.isConnected || !isMasterEditor() || currentUser.email !== owner || !token) return;
    const key=keyFor(result);
    if(!key)return;
    const row=getAiUpdateSafety().sessionInspectionRow(result,typeof getBvVisibleCoverage==="function"?getBvVisibleCoverage():null);
    if(row){
      if(!row.hold&&attempts.has(groupOf(row)))row.hold=attemptNotice;
      // Tokens/fingerprints stay in this live panel solely for the exact
      // staging reservation check; neither is shown or copied in the summary.
      records.set(key,{...row,selectionToken:token,previewFingerprint:result.recoveryPreview?.previewFingerprint});
    }
    draw();
  };
  draw();
}

function mountRecoveryBatch(host) {
  const owner = currentUser.email;
  const box = document.createElement("section");
  box.id = "bvRecoveryBatch";
  host.append(box);
  const rows = new Map();
  let busy = false;
  function draw() {
    box.replaceChildren();
    if (!rows.size) return;
    const title = document.createElement("h4");
    title.textContent = "Healing Innovations • read-only recovery review";
    box.append(title);
    const notes = getAiUpdateSafety().recoveryNotes([...rows.values()].map(r => r.metrics));
    [...rows.values()].forEach((row,i) => {
      const p = document.createElement("p");
      p.textContent = row.subject+" — "+notes[i];
      box.append(p);
    });
    const clear = document.createElement("button");
    clear.type = "button";
    clear.textContent = "Clear batch";
    clear.disabled = busy;
    clear.onclick = () => { rows.clear(); draw(); };
    box.append(clear);
  }
  const active = () => box.isConnected && isMasterEditor() && currentUser.email === owner;
  box.inspectQuarter = async (message,button) => {
    if (!active() || busy || manualIntakeRunning || manualIntakePolling) return;
    const token = message.recoveryToken;
    if (rows.has(token)) {button.textContent="Already in batch";return;}
    if (rows.size >= 12) {button.textContent="Clear batch first (12 sources)";return;}
    busy = true;
    button.disabled = true;
    draw();
    try {
      const result = await fetchJson("/api/bv-intelligence/historical-inspect", {
        method:"POST",headers:{"Content-Type":"application/json"},
        body:JSON.stringify({inspectionToken:token,source:"preview"})
      });
      if (!active()) return;
      if (result.subject !== message.subject || result.receivedDateTime !== message.receivedDateTime ||
          ["funding-action","portal-notice","inspection-hold"].includes(result.attention?.kind)) throw Error();
      const metrics = result.body?.truncated ? null :
        getAiUpdateSafety().recoveryQuarter(message.sender,result.subject,result.body?.text);
      rows.set(token,{subject:result.subject,metrics});
      button.textContent="In review batch";
    } catch (error) {
      if (!active()) return;
      if (error.status === 401) { setSignedInState(null); return; }
      button.textContent="Inspection unavailable — refresh preview";
    } finally {
      busy = false;
      if (active()) { button.disabled = false; draw(); }
    }
  };
}

function mountHistoricalWindowReview(host) {
  const owner=currentUser.email, windows=new Map();
  let targetFrom="",targetThrough="",latestSenderCount=null;
  const panel=document.createElement("details");
  panel.id="bvHistoricalWindowReview";
  host.append(panel);
  const active=()=>panel.isConnected&&isMasterEditor()&&currentUser.email===owner;
  function draw() {
    panel.replaceChildren();
    panel.hidden=!windows.size;
    if(!windows.size)return;
    const summary=getAiUpdateSafety().historicalWindowSummary([...windows.values()]);
    const heading=document.createElement("summary");
    heading.textContent="Historical date windows • "+summary.windows.length+" ranges • "+summary.finished+" finished • "+summary.partial+" partial";
    panel.append(heading);
    const add=(tag,value)=>{const el=document.createElement(tag);el.textContent=value;panel.append(el);return el;};
    add("p","Session-only window snapshots. Rescanning the same date range replaces its previous snapshot. No search runs from this list, no records are saved, and no coverage is approved.");
    add("p",summary.finishedDays+" distinct days in finished bounded scans • "+summary.partialOnlyDays+" partial-only days • "+summary.zeroCandidates+" finished ranges with zero candidates.");
    add("p","Finished scans are not proof of complete mailbox coverage. Overlapping message and candidate counts must not be summed. Narrow partial scans manually; zero candidates does not establish that no report exists.");
    // Preparing dates is deliberately separate from the existing preview action.
    const today=bvHistoricalThrough.max;
    const earliest=bvHistoricalThrough.min;
    if(today&&earliest&&latestSenderCount>0){
      const planner=document.createElement("section");
      panel.append(planner);
      const heading=document.createElement("h4");heading.textContent="Plan the next historical date range";
      planner.append(heading);
      if(!targetFrom||!targetThrough){
        targetThrough=today;
        targetFrom=new Date(Date.parse(today+"T00:00:00Z")-89*86400000).toISOString().slice(0,10);
      }
      const from=document.createElement("input"),through=document.createElement("input");
      for(const [label,input,value] of [["Review target from",from,targetFrom],["Review target through",through,targetThrough]]){
        const field=document.createElement("label");field.textContent=label+" ";
        input.type="date";input.min=earliest;input.max=today;input.value=value;
        field.append(input);planner.append(field);
      }
      const note=document.createElement("p"),status=document.createElement("p"),prepare=document.createElement("button");
      note.textContent="Planning only, for the current session and latest observed sender count. The same count does not verify identical sender identities. Finished bounded scans never establish complete mailbox or report coverage.";
      prepare.type="button";prepare.className="secondary-button";prepare.textContent="Prepare next date range (no search)";
      status.setAttribute("role","status");planner.append(note,status,prepare);
      function update(){
        targetFrom=from.value;targetThrough=through.value;
        const plan=getAiUpdateSafety().historicalRecoveryWindowPlan([...windows.values()],targetFrom,targetThrough,today,latestSenderCount);
        const next=plan?.suggestions[0];
        prepare.disabled=!next||!active();
        if(!plan){status.textContent="Choose a valid target within the permitted historical date range.";return;}
        const d=plan.days;
        status.textContent=plan.targetDays+" target days • "+d.finished+" finished bounded-scan days • "+d.partial+" partial-only days to narrow • "+d.unscanned+" not yet scanned under this observed sender count • "+d.limited+" single-day limits requiring separate manual review."+
          (plan.differentCount?" "+plan.differentCount+" range snapshot(s) with a different sender count excluded.":"")+
          (next?" Next "+(next.kind==="partial"?"narrow retry":"unscanned range")+": "+next.fromDate+" through "+next.throughDate+".":" No additional range suggested.")+
          (plan.limitedDates.length?" Single-day limited dates: "+plan.limitedDates.join(", ")+".":"");
      }
      from.onchange=through.onchange=update;
      prepare.onclick=()=>{
        if(!active()||!prepare.isConnected||bvHistoricalPreviewPending||manualIntakeRunning||manualIntakePolling)return;
        const plan=getAiUpdateSafety().historicalRecoveryWindowPlan([...windows.values()],from.value,through.value,bvHistoricalThrough.max,latestSenderCount);
        const next=plan?.suggestions[0];
        if(!next)return;
        bvHistoricalFrom.value=next.fromDate;bvHistoricalThrough.value=next.throughDate;
        bvHistoricalPreviewGeneration++;
        if(bvHistoricalPreviewOutput)bvHistoricalPreviewOutput.textContent="Dates prepared. Run the historical preview to see candidates.";
        status.textContent="Prepared "+next.fromDate+" through "+next.throughDate+". No search started. Use the existing historical preview button to inspect the range.";
      };
      update();
    }
    const pre=add("pre",getAiUpdateSafety().formatHistoricalWindowSummary([...windows.values()]));
    pre.className="update-meta";
    pre.style.whiteSpace="pre-wrap";
    const copy=add("button","Copy date-window summary");
    copy.type="button";copy.className="secondary-button";copy.disabled=!navigator.clipboard?.writeText;
    const status=add("p","Metadata only. No source text, senders, IDs, or financial details.");
    status.setAttribute("role","status");
    copy.onclick=async()=>{
      if(!active()||!copy.isConnected||!navigator.clipboard?.writeText)return;
      try {
        await navigator.clipboard.writeText(getAiUpdateSafety().formatHistoricalWindowSummary([...windows.values()]));
        if(status.isConnected)status.textContent="Date-window summary copied. No records saved or email sent.";
      } catch {if(status.isConnected)status.textContent="Clipboard unavailable; select and copy the visible summary above.";}
    };
  }
  panel.recordWindow=result=>{
    if(!active())return;
    const row=getAiUpdateSafety().historicalWindowRow(result);
    if(!row)return;
    latestSenderCount=row.senderCount;
    windows.set(row.fromDate+"|"+row.throughDate,row);
    draw();
  };
  draw();
}

function resetBvHistoricalPreview() {
  document.getElementById("bvManualQuarterReview")?.remove();
  bvHistoricalPreviewGeneration++;
  bvHistoricalPreviewPending=false;
  bvHistoricalAttentionGeneration++;
  bvHistoricalAttentionPending=false;
  if(bvHistoricalAttentionOutput)bvHistoricalAttentionOutput.textContent="";
  if(bvHistoricalAttentionButton)bvHistoricalAttentionButton.disabled=false;
  if (bvHistoricalPreviewPanel) bvHistoricalPreviewPanel.open=false;
  if (bvHistoricalPreviewOutput) bvHistoricalPreviewOutput.textContent="";
  if (bvHistoricalFrom) bvHistoricalFrom.value="";
  if (bvHistoricalThrough) bvHistoricalThrough.value="";
}
function syncBvHistoricalPreviewControls() {
  if (!bvHistoricalPreviewPanel || !bvHistoricalPreviewButton || !bvHistoricalFrom || !bvHistoricalThrough) return;
  const master=isMasterEditor();
  bvHistoricalPreviewPanel.classList.toggle("hidden",!master);
  if (!master) {resetBvHistoricalPreview();return;}
  const existingReview=document.getElementById("bvManualQuarterReview");
  if(!existingReview||existingReview.dataset.owner!==currentUser.email){
    existingReview?.remove();
    const host=document.createElement("section");
    host.id="bvManualQuarterReview";host.dataset.owner=currentUser.email;
    bvHistoricalPreviewPanel.append(host);
    statementReviewPanel(host);
    workbookScopeReviewPanel(host);
    mountRecoveryBatch(host);
    mountReportReview(host);
    mountHistoricalWindowReview(host);
  }
  const today=getAiUpdateSafety().reportCalendarDate?.(new Date().toISOString());
  if (today) {
    const minimum=new Date(Date.parse(today+"T00:00:00Z")-365*86400000).toISOString().slice(0,10);
    for (const input of [bvHistoricalFrom,bvHistoricalThrough]) {input.max=today;input.min=minimum;}
    if (!bvHistoricalThrough.value) bvHistoricalThrough.value=today;
    if (!bvHistoricalFrom.value) bvHistoricalFrom.value=new Date(Date.parse(today+"T00:00:00Z")-6*86400000).toISOString().slice(0,10);
  }
  const enabled=Boolean(aiEmailIntakeConfig.enabled && aiEmailIntakeConfig.configured);
  bvHistoricalFrom.disabled=bvHistoricalThrough.disabled=bvHistoricalPreviewPending;
  bvHistoricalPreviewButton.disabled=!enabled || bvHistoricalPreviewPending || manualIntakeRunning || manualIntakePolling;
  for (const button of bvHistoricalPreviewOutput?.querySelectorAll("[data-historical-recovery]")||[]) {
    button.disabled=!enabled || bvHistoricalPreviewPending || manualIntakeRunning || manualIntakePolling ||
      (button.dataset.inspectionRequired==="true"&&button.dataset.inspectionAllowed!=="true");
  }
  for(const container of [bvHistoricalPreviewOutput,bvHistoricalAttentionOutput]){
    for(const button of container?.querySelectorAll("[data-historical-inspection]")||[]){
      if(!button.dataset.inspecting)button.disabled=!enabled||bvHistoricalPreviewPending||manualIntakeRunning||manualIntakePolling;
    }
  }
  if(bvHistoricalAttentionButton)bvHistoricalAttentionButton.disabled=bvHistoricalAttentionPending;
}
function reportBatchControls(parent) {
  const generation = bvHistoricalPreviewGeneration;
  const scope = bvTaskScopeKey();
  const choices = new Map();
  const run = document.createElement("button");
  const status = document.createElement("p");
  run.type="button";
  run.className="secondary-button";
  run.hidden=true;
  status.setAttribute("role","status");
  parent.append(run,status);
  let busy=false;
  const selected=()=>[...choices.values()].filter(c=>c.check.checked && !c.row.hidden);
  function update() {
    const count=selected().length;
    run.textContent="Inspect selected visible reports ("+count+"/10) — read only";
    run.disabled=busy || count<1 || count>10;
    for(const {check} of choices.values()) check.disabled=busy;
  }
  parent.oninput=update;
  run.onclick=async()=>{
    const panel=document.getElementById("bvInspectedReports");
    const active=()=>panel?.isConnected && run.isConnected && isMasterEditor() &&
      scope===bvTaskScopeKey() && generation===bvHistoricalPreviewGeneration &&
      !manualIntakeRunning && !manualIntakePolling && !bvHistoricalPreviewPending;
    const queue=selected();
    if(busy || !active() || !queue.length || queue.length>10)return;
    busy=true;
    update();
    let done=0;
    try {
      for(const {message,check,row} of queue) {
        if(!active() || row.hidden)break;
        status.textContent="Inspecting "+(done+1)+" of "+queue.length+"…";
        const token=message.recoveryToken;
        const result=await fetchJson("/api/bv-intelligence/historical-inspect",{
          method:"POST",headers:{"Content-Type":"application/json"},
          body:JSON.stringify({inspectionToken:token,source:"preview"})
        });
        if(!active() || result.subject!==message.subject || result.receivedDateTime!==message.receivedDateTime ||
           result.attention?.kind!=="portfolio-report" || result.eligibilityStatus!==message.eligibilityStatus)break;
        panel.recordInspection(token,result);
        panel.open=true;
        check.checked=false;
        done++;
      }
    } catch(error) {
      if(error.status===401 && scope===bvTaskScopeKey())setSignedInState(null);
    } finally {
      busy=false;
      if(run.isConnected){
        status.textContent=done+" of "+queue.length+" inspected. No proposals staged. "+
          (done===queue.length?"See Inspected reports below.":"Stopped. Refresh the preview before retrying.");
        update();
      }
    }
  };
  update();
  return (row,message)=>{
    const token=message.recoveryToken;
    if(message.attention?.kind!=="portfolio-report" || !/^[a-f0-9]{64}$/.test(token) || choices.has(token) ||
       !["not-yet-ingested","previously-skipped","retry-eligible"].includes(message.eligibilityStatus))return;
    const label=document.createElement("label"),check=document.createElement("input");
    check.type="checkbox";
    check.setAttribute("aria-label","Include in inspection: "+message.subject);
    label.append(check," Include in read-only inspection");
    row.append(label);
    choices.set(token,{row,message,check});
    run.hidden=false;
  };
}

function renderBvHistoricalPreview(result) {
  if (!bvHistoricalPreviewOutput) return;
  bvHistoricalPreviewOutput.replaceChildren();
  const append=(parent,value,cls)=>{
    const p=document.createElement("p");p.className=cls||"update-meta";p.textContent=value;parent.append(p);
  };
  const messages=Array.isArray(result.messages)?result.messages:[];
  append(bvHistoricalPreviewOutput,messages.length+" potential sources • "+result.configuredSenderCount+" configured exact addresses","highlight-value");
  append(bvHistoricalPreviewOutput,result.window.fromDate+" through "+result.window.throughDate+" (Central) • "+result.folderName+" • "+result.pagesScanned+" routing pages, "+result.scannedMessages+" metadata rows examined.");
  append(bvHistoricalPreviewOutput,result.scanLimitReached
    ? "Partial scan: page or candidate limit reached. Narrow the date range for additional coverage."
    : "Bounded window scan finished. This is not proof of complete historical portfolio reporting.");
  append(bvHistoricalPreviewOutput,"Candidate metadata only; investment relevance and facts have not been verified. No message bodies or attachments were retrieved; no state, proposals, or portfolio records were changed. Inspect a selected source read-only before considering analysis. Selections expire after 20 minutes.");
  const includeReport=typeof reportBatchControls==="function" ? reportBatchControls(bvHistoricalPreviewOutput) : null;
  const trackPreview=typeof sourceSearch==="function" ? sourceSearch(bvHistoricalPreviewOutput,messages) : null;
  const labels={"not-yet-ingested":"Not yet ingested","previously-skipped":"Previously skipped — review","retry-eligible":"Review before retry"};
  for (const message of messages) {
    const row=document.createElement("article");row.className="digest-preview-item";
    trackPreview?.(row,message);
    includeReport?.(row,message);
    append(row,message.subject||"No subject","highlight-value");
    append(row,message.sender+" • "+formatDiagnosticDateTime(message.receivedDateTime)+" • "+(message.hasAttachments?"Attachment indicated":"No attachment indicated"));
    append(row,(labels[message.eligibilityStatus]||"Review required")+" • "+message.eligibilityReason);
    if(message.attention?.label)append(row,message.attention.label,"highlight-value");
    if (["not-yet-ingested","previously-skipped","retry-eligible"].includes(message.eligibilityStatus)) {
      addHistoricalInspectionButton(row,message.recoveryToken,"preview");
    }
    const fundingReadOnly = message.attention?.kind === "funding-action";
    const portalReadOnly = message.attention?.kind === "portal-notice";
    if (fundingReadOnly) append(row,"Funding notice — source inspection only. No proposal, payment, or transaction action is available.");
    if (portalReadOnly) append(row,"Document availability notice — source inspection only. Review the underlying statement separately.");
    const controlledReport=message.attention?.kind==="portfolio-report" &&
      (message.hasAttachments || /\b(?:Q[1-4]\s*[-']?\s*(?:20\d{2}|\d{2})|[1-4]Q\s*[-']?\s*(?:20\d{2}|\d{2})|20\d{2}\s*[- ]?\s*Q[1-4])\b/i.test(message.subject||""));
    if(controlledReport)append(row,"Quarterly or attached report — inspect the exact source before controlled staging.");
    const inspectionHold=message.attention?.kind==="inspection-hold";
    if (!inspectionHold && !fundingReadOnly && !portalReadOnly && labels[message.eligibilityStatus] &&
        /^[a-f0-9]{64}$/.test(message.recoveryToken) &&
        /^\S+@healinginnovations\.com$/i.test(message.sender) &&
        /^Healing Innovations \| Q[1-4] 20\d\d Update(?: \(Confidential\))?$/i.test(message.subject)) {
      const add=document.createElement("button");
      add.type="button";add.className="secondary-button";
      add.textContent="Compare patient counts across windows (read only)";
      add.onclick=()=>document.getElementById("bvRecoveryBatch")?.inspectQuarter(message,add);
      row.append(add);
    }
    if(inspectionHold) append(row,"Inspection only. No financial figures will be inferred from this notice.");
    if (!inspectionHold && !fundingReadOnly && !portalReadOnly && !controlledReport && typeof message.recoveryToken==="string" && /^[a-f0-9]{64}$/.test(message.recoveryToken)) {
      const button=document.createElement("button");
      button.type="button";button.className="secondary-button";button.dataset.historicalRecovery="";
      button.textContent="Analyze this source for review";
      button.dataset.inspectionRequired="true";
      button.disabled=true;
      append(row,"Inspect this source before generic historical analysis.");
      button.addEventListener("click",()=>{
        if (!row.isConnected || !isMasterEditor() || manualIntakeRunning || manualIntakePolling || bvHistoricalPreviewPending || button.disabled) return;
        if (!window.confirm("Analyze only this selected email and supported attachments? Any investment proposals will be pending your review. No portfolio records will be updated and no email sent.")) return;
        bvHistoricalPreviewOutput.textContent="Selected one source for analysis. Follow its status in the AI Update Inbox. Run a new preview before selecting another source.";
        monitorManualIntake({start:true,historicalRecoveryToken:message.recoveryToken});
      });
      row.append(button);
    }
    bvHistoricalPreviewOutput.append(row);
  }
}
function addHistoricalInspectionButton(row,token,source){
  if(typeof token!=="string"||!/^[a-f0-9]{64}$/.test(token))return;
  const button=document.createElement("button");
  button.type="button";button.className="secondary-button";button.dataset.historicalInspection="";
  button.textContent=source==="preview"?"Inspect selected source (read only)":"Inspect preserved source (read only)";
  button.addEventListener("click",event=>inspectSkippedSourceClick(event,{token,source}));
  row.append(button);
}
addListener(bvHistoricalAttentionButton,"click",async()=>{
  const scope=bvTaskScopeKey();
  if(!scope||!isMasterEditor()||bvHistoricalAttentionPending||!bvHistoricalAttentionOutput)return;
  const generation=++bvHistoricalAttentionGeneration;
  const current=()=>generation===bvHistoricalAttentionGeneration&&scope===bvTaskScopeKey()&&isMasterEditor();
  bvHistoricalAttentionPending=true;syncBvHistoricalPreviewControls();
  bvHistoricalAttentionOutput.textContent="Loading saved skipped-source metadata…";
  try{
    const result=await fetchJson("/api/bv-intelligence/historical-attention");
    if(!current())return;
    if(result.source!=="preserved-skipped-metadata"||!Array.isArray(result.messages))throw Error("Review list unavailable.");
    bvHistoricalAttentionOutput.replaceChildren();
    const add=(parent,text,highlight=false)=>{const p=document.createElement("p");p.className=highlight?"highlight-value":"update-meta";p.textContent=text;parent.append(p);};
    add(bvHistoricalAttentionOutput,result.messages.length+" potential review sources in saved intake state (last 30 days).",true);
    add(bvHistoricalAttentionOutput,result.partial?"List limit reached. Use the historical date preview for additional sources.":"No mailbox check or investment proposal was created. Subject cues require verification.");
    const trackSaved=sourceSearch(bvHistoricalAttentionOutput,result.messages);
    for(const message of result.messages){
      const row=document.createElement("article");row.className="digest-preview-item";
      trackSaved(row,message);
      add(row,message.attention?.label||"Review source",true);
      add(row,message.subject||"No subject",true);
      add(row,message.sender+" • "+formatDiagnosticDateTime(message.receivedDateTime));
      add(row,message.attention?.kind === "funding-action" ? "Preserved funding notice — source inspection only. No proposal or transaction action is available." : "Preserved skipped source; no prior proposal.");
      addHistoricalInspectionButton(row,message.inspectionToken,"attention");
      bvHistoricalAttentionOutput.append(row);
    }
  }catch(error){if(current())bvHistoricalAttentionOutput.textContent=error.message||"Review list unavailable.";}
  finally{if(current()){bvHistoricalAttentionPending=false;syncBvHistoricalPreviewControls();}}
});
addListener(bvHistoricalPreviewButton,"click",async()=>{
  const scope=bvTaskScopeKey();
  if (!scope || !isMasterEditor() || bvHistoricalPreviewPending || bvHistoricalPreviewButton.disabled) return;
  const from=bvHistoricalFrom.value, through=bvHistoricalThrough.value;
  if (!from || !through || from>through) {bvHistoricalPreviewOutput.textContent="Select a valid from and through date.";return;}
  const generation=++bvHistoricalPreviewGeneration;
  const current=()=>generation===bvHistoricalPreviewGeneration && scope===bvTaskScopeKey() && isMasterEditor();
  bvHistoricalPreviewPending=true;
  syncBvHistoricalPreviewControls();
  bvHistoricalPreviewOutput.textContent="Reading bounded historical routing metadata…";
  try {
    const result=await fetchJson("/api/bv-intelligence/historical-preview?"+new URLSearchParams({from,through}).toString());
    if (!current()) return;
    if (result.source!=="historical-metadata-only" || !Array.isArray(result.messages) || !result.window) throw new Error("Historical preview unavailable.");
    renderBvHistoricalPreview(result);
    document.getElementById("bvHistoricalWindowReview")?.recordWindow(result);
  } catch(error) {
    if (current()) bvHistoricalPreviewOutput.textContent=error.message||"Historical preview unavailable. No records changed.";
  } finally {
    if (current()) {bvHistoricalPreviewPending=false;syncBvHistoricalPreviewControls();}
  }
});
for (const input of [bvHistoricalFrom,bvHistoricalThrough]) addListener(input,"change",()=>{
  if (!bvHistoricalPreviewPending && bvHistoricalPreviewOutput) bvHistoricalPreviewOutput.textContent="";
});

function syncAiEmailIntakeControls(run) {
  if (arguments.length) latestBvManualRun = run;
  renderBvIntelligenceStatus();
  syncBvHistoricalPreviewControls();
  if (arguments.length) renderBvDailyBrief();
  if (!checkAiEmailIntakeButton) {
    return;
  }
  const available = canEditWorkspace() && aiEmailIntakeConfig.enabled && aiEmailIntakeConfig.configured;
  checkAiEmailIntakeButton.disabled = !available || manualIntakeRunning;
  checkAiEmailIntakeButton.title = available
    ? `Check ${aiEmailIntakeConfig.mailboxUser || "configured mailbox"} / ${aiEmailIntakeConfig.folderName || "AI Investment Updates"}`
    : aiEmailIntakeConfig.enabled
      ? "Microsoft 365 email intake needs Graph mailbox configuration."
      : "Microsoft 365 email intake is disabled.";
  if (previewAiEmailIntakeButton) {
    const previewAvailable = isMasterEditor() && aiEmailIntakeConfig.enabled && aiEmailIntakeConfig.configured;
    previewAiEmailIntakeButton.classList.toggle("hidden", !isMasterEditor());
    previewAiEmailIntakeButton.disabled = !previewAvailable || manualIntakeRunning;
    previewAiEmailIntakeButton.title = previewAvailable
      ? `Preview ${aiEmailIntakeConfig.mailboxUser || "configured mailbox"} / ${aiEmailIntakeConfig.folderName || "AI Investment Updates"}`
      : "Master Editor access and Microsoft 365 intake configuration are required.";
  }
}

function resetBvServerBrief() {
  bvServerBriefGeneration++;
  if (bvServerBriefPanel) bvServerBriefPanel.open = false;
  if (bvServerBriefButton) bvServerBriefButton.disabled = false;
  if (bvServerBriefMessage) bvServerBriefMessage.textContent = "";
  if (bvServerBriefContent) bvServerBriefContent.textContent = "";
}

addListener(bvServerBriefButton, "click", async () => {
  const scope = bvTaskScopeKey();
  if (!scope || !canEditWorkspace()) return;
  const generation = ++bvServerBriefGeneration;
  const isCurrent = () => generation === bvServerBriefGeneration && scope === bvTaskScopeKey();
  bvServerBriefButton.disabled = true;
  bvServerBriefContent.textContent = "";
  bvServerBriefMessage.textContent = "Generating saved-record snapshot...";
  try {
    const snapshot = await fetchJson("/api/bv-intelligence/brief");
    if (!isCurrent()) return;
    if (snapshot.source !== "saved-records" || !snapshot.brief?.ready || typeof snapshot.text !== "string" || !Number.isFinite(Date.parse(snapshot.generatedAt))) {
      throw new Error("The server could not return a complete briefing.");
    }
    bvServerBriefMessage.textContent = "Generated " + new Intl.DateTimeFormat("en-US",{timeZone:"America/Chicago",dateStyle:"medium",timeStyle:"short"}).format(new Date(snapshot.generatedAt)) + " Central time. Saved records only; no email sent.";
    for (const block of snapshot.text.split("\n\n")) {
      const section = document.createElement("section");
      section.className = "ai-detail-section";
      for (const line of block.split("\n")) {
        const paragraph = document.createElement("p");
        paragraph.className = "update-meta";
        paragraph.textContent = line;
        section.append(paragraph);
      }
      bvServerBriefContent.append(section);
    }
  } catch (error) {
    if (!isCurrent()) return;
    bvServerBriefMessage.textContent = error.status === 401 || error.status === 403 ? "Sign in with a current operating editor account to generate this briefing." : "Saved-record briefing unavailable. No email was sent and no records were changed.";
  } finally {
    if (isCurrent()) bvServerBriefButton.disabled = false;
  }
});

function resetBvDelivery() {
  bvDeliveryGeneration++;
  bvDeliveryPreview = null;
  bvDeliveryBusy = false;
  if (bvDeliveryPanel) bvDeliveryPanel.open = false;
  if (bvDeliveryPreviewButton) bvDeliveryPreviewButton.disabled = false;
  if (bvDeliverySendButton) bvDeliverySendButton.disabled = true;
  if (bvDeliveryContent) bvDeliveryContent.textContent = "";
  if (bvDeliveryMessage) bvDeliveryMessage.textContent = "";
}
function bvDeliveryStatusText(status) {
  return status === "accepted" ? "Today's briefing was accepted by the email provider. Check your mailbox." :
    status === "reserved-or-uncertain" ? "Today's delivery is reserved or uncertain. Check the mailbox; no retry is available." : "No delivery attempt recorded today.";
}
addListener(bvDeliveryPreviewButton,"click",async()=>{
  const scope=bvTaskScopeKey();
  if (!scope || !isMasterEditor() || bvDeliveryBusy) return;
  const generation=++bvDeliveryGeneration;
  const current=()=>generation===bvDeliveryGeneration && scope===bvTaskScopeKey();
  bvDeliveryBusy=true;
  bvDeliveryPreview=null;
  bvDeliveryPreviewButton.disabled=true;
  bvDeliverySendButton.disabled=true;
  bvDeliveryMessage.textContent="Checking delivery status...";
  bvDeliveryContent.textContent="";
  try {
    const preview=await fetchJson("/api/bv-intelligence/delivery");
    if (!current()) return;
    const schedule=preview.schedule;
    const scheduleText=!schedule?.enabled ? "Scheduled delivery disabled." :
      schedule.configured ? "Scheduled delivery at "+schedule.time+" Central time (15-minute window)." :
      "Scheduled delivery is enabled but not configured; no scheduled send can occur.";
    const readinessLabels={
      ready:"Mailbox monitoring is ready for automatic delivery.",
      "monitor-unavailable":"Automatic delivery will wait: mailbox monitoring is unavailable.",
      "monitor-running":"Automatic delivery will wait: mailbox monitoring is in progress.",
      "monitor-failed-or-unconfirmed":"Automatic delivery will wait: the last mailbox check failed or is unconfirmed.",
      "monitor-backlog":"Automatic delivery will wait: mailbox backlog remains.",
      "monitor-stale-or-unconfirmed":"Automatic delivery will wait: the mailbox checkpoint is stale or unconfirmed."
    };
    const readinessText=readinessLabels[schedule?.monitorReadiness] || "";
    const outcomeLabels={
      accepted:"email provider accepted the scheduled briefing",
      "already-accepted":"delivery was already accepted",
      "reserved-or-uncertain":"delivery is reserved or uncertain — check your mailbox",
      "preview-unavailable":"briefing preview was unavailable",
      "monitor-not-ready":"automatic delivery waited for mailbox monitoring",
      "check-status":"scheduler could not confirm delivery — check status"
    };
    const last=schedule?.lastOutcome;
    const outcomeText=last && outcomeLabels[last.outcome] ? "Last recorded scheduled check ("+last.day+"): "+outcomeLabels[last.outcome]+"." : "";
    const historicalReasons={
      "monitor-unavailable":"monitoring unavailable",
      "monitor-running":"monitoring still running",
      "monitor-failed-or-unconfirmed":"failed or unconfirmed mailbox check",
      "monitor-backlog":"mailbox backlog",
      "monitor-stale-or-unconfirmed":"stale or unconfirmed checkpoint"
    };
    const lastReason=last?.outcome==="monitor-not-ready" && historicalReasons[last.monitorReadiness] ?
      "Reason at that check: "+historicalReasons[last.monitorReadiness]+"." : "";
    const statusText=[bvDeliveryStatusText(preview.deliveryStatus),scheduleText,readinessText,outcomeText,lastReason].filter(Boolean).join(" ");
    if (!preview.enabled || !preview.configured) {
      bvDeliveryMessage.textContent="Delivery pilot disabled or not configured for this account. "+statusText;
      return;
    }
    bvDeliveryMessage.textContent=statusText;
    if (typeof preview.text!=="string" || typeof preview.fingerprint!=="string" || preview.recipient!==currentUser.email.toLowerCase()) return;
    const header=document.createElement("p");
    header.className="highlight-value";
    header.textContent="To: "+preview.recipient+" • Subject: "+preview.subject;
    bvDeliveryContent.append(header);
    for (const line of preview.text.split("\n")) {
      const paragraph=document.createElement("p");
      paragraph.className="update-meta";
      paragraph.textContent=line;
      bvDeliveryContent.append(paragraph);
    }
    if (preview.available) {
      bvDeliveryPreview=preview;
      bvDeliverySendButton.disabled=false;
    }
  } catch {
    if (current()) bvDeliveryMessage.textContent="Delivery preview unavailable. No send was requested.";
  } finally {
    if (current()) { bvDeliveryBusy=false; bvDeliveryPreviewButton.disabled=false; }
  }
});
addListener(bvDeliverySendButton,"click",async()=>{
  const scope=bvTaskScopeKey();
  const preview=bvDeliveryPreview;
  if (!scope || !isMasterEditor() || bvDeliveryBusy || !preview?.available) return;
  if (!window.confirm("Send the reviewed confidential internal briefing to "+preview.recipient+"? One delivery attempt is permitted today.")) return;
  const generation=++bvDeliveryGeneration;
  const current=()=>generation===bvDeliveryGeneration && scope===bvTaskScopeKey();
  bvDeliveryBusy=true;
  bvDeliveryPreview=null;
  bvDeliverySendButton.disabled=true;
  bvDeliveryPreviewButton.disabled=true;
  bvDeliveryMessage.textContent="Requesting reviewed delivery...";
  try {
    const result=await fetchJson("/api/bv-intelligence/delivery",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({fingerprint:preview.fingerprint})});
    if (current()) bvDeliveryMessage.textContent=bvDeliveryStatusText(result.deliveryStatus);
  } catch (error) {
    if (current()) bvDeliveryMessage.textContent=error.status===409 ? "Delivery is blocked or the preview has changed. Check status and regenerate before any further action." : "Delivery was not confirmed. Check the mailbox and delivery status. Do not retry blindly.";
  } finally {
    if (current()) {bvDeliveryBusy=false;bvDeliveryPreviewButton.disabled=false;}
  }
});

function getBvConsolidatedBrief(coverage = getBvVisibleCoverage()) {
  const safety = getAiUpdateSafety();
  if (!currentUser || typeof safety.buildBvConsolidatedBrief !== "function") return null;
  return safety.buildBvConsolidatedBrief({
    proposals: bvBriefLoadedFor === bvTaskScopeKey() ? allAiUpdateProposals : null,
    coverage, records: getBvCoverageRecords(), followUp: getBvFollowUpQueue(coverage),
    intakeConfig: aiEmailIntakeConfig, intakeRun: latestBvManualRun
  });
}

function renderBvDailyBrief(coverage = getBvVisibleCoverage()) {
  if (!bvDailyBriefContent) return;
  const safety = getAiUpdateSafety();
  const brief = getBvConsolidatedBrief(coverage);
  if (!brief || typeof safety.formatBvConsolidatedBriefText !== "function") {
    bvDailyBriefContent.textContent = "Brief unavailable until current records load.";
    return;
  }
  const sections = safety.formatBvConsolidatedBriefText(brief).split("\n\n");
  bvDailyBriefContent.replaceChildren();
  sections.forEach((block, index) => {
    const [heading, ...lines] = block.split("\n");
    const section = document.createElement("section");
    section.className = "ai-detail-section";
    const title = document.createElement("h4");
    title.textContent = heading;
    section.append(title);
    lines.forEach(line => {
      const paragraph = document.createElement("p");
      paragraph.className = line.startsWith("- ") ? "update-notes" : "update-meta";
      paragraph.textContent = line;
      section.append(paragraph);
    });
    bvDailyBriefContent.append(section);
  });
  const button = document.createElement("button");
  button.type = "button";
  button.className = "secondary-button";
  button.textContent = "Copy internal briefing";
  button.disabled = !brief.ready || !navigator.clipboard?.writeText;
  const message = document.createElement("p");
  message.className = "update-meta";
  message.setAttribute("aria-live", "polite");
  message.textContent = !brief.ready ? "Copy unavailable until current proposals, portfolio and tasks load." : "Copy for internal review only; this does not send an email.";
  button.addEventListener("click", async () => {
    const current = getBvConsolidatedBrief();
    if (!current?.ready || !navigator.clipboard?.writeText) {
      message.textContent = "Current briefing is unavailable.";
      return;
    }
    try {
      await navigator.clipboard.writeText(safety.formatBvConsolidatedBriefText(current));
      message.textContent = "Internal briefing copied. No email was sent.";
    } catch {
      message.textContent = "Clipboard access unavailable. Select the briefing text to copy manually.";
    }
  });
  bvDailyBriefContent.prepend(button, message);
}

function getBvCoverageRecords() {
  if (!currentUser || bvCoverageLoadedFor !== bvTaskScopeKey()) return null;
  return getCompanyCollections(allInvestments).map(record => ({...record,
    latest: {...record.latest, entity: normalizeEntityName(record.latest.entity), status: normalizeStatusName(record.latest.status)},
    reportUpdates: (record.reportUpdates || []).map(report => ({...report, entity: normalizeEntityName(report.entity)}))
  }));
}
function getBvVisibleCoverage() {
  const safety = getAiUpdateSafety(),records=getBvCoverageRecords();
  return records&&typeof safety.buildBvPortfolioCoverage==="function"?safety.buildBvPortfolioCoverage(records):null;
}
function getBvPendingEvidenceReview(coverage=getBvVisibleCoverage()) {
  const safety=getAiUpdateSafety();
  if(!currentUser||bvBriefLoadedFor!==bvTaskScopeKey()||typeof safety.buildBvPendingEvidenceReview!=="function")return null;
  return safety.buildBvPendingEvidenceReview(coverage,getBvCoverageRecords(),allAiUpdateProposals);
}
function bvGapHasLinkedEvidence(evidence,row) {
  return evidence?.rows.some(item=>item.company===row.company&&item.entity===row.entity)===true;
}

function publicIssuerCik(row) {
  const name = String(row.company || "").trim().toLowerCase();
  if (row.ticker === "AAPL" && ["apple","apple inc","apple inc."].includes(name)) return "320193";
  if (row.ticker === "MSFT" && ["microsoft","microsoft corporation","microsoft corp."].includes(name)) return "789019";
  return null;
}

function createPsqIssuerLookup() {
  const block = document.createElement("p");
  const link = document.createElement("a");
  link.href = "https://www.sec.gov/edgar/browse/?CIK=1847064";
  link.target = "_blank";
  link.rel = "noopener noreferrer";
  link.textContent = "Public Square — PSQ Holdings SEC filings";
  block.append(link, " · Issuer reference only. Use a brokerage statement to verify ownership and share class.");
  if (typeof currentUser !== "undefined" && currentUser?.role === "master-editor") {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = "Show recent filings";
    const result = document.createElement("span");
    result.setAttribute("aria-live","polite");
    block.append(" ",button,result);
    button.addEventListener("click",async () => {
      button.disabled = true;
      result.textContent = " Checking SEC…";
      try {
        const {rows,checkedAt} = await fetchJson("/api/bv-intelligence/psq-filings");
        result.textContent = rows.length ? " Checked "+new Date(checkedAt).toLocaleString() : " No recent 10-K, 10-Q or 8-K filings found.";
        for (const row of rows) {
          const filing = document.createElement("a");
          filing.href = row.url;
          filing.target = "_blank";
          filing.rel = "noopener noreferrer";
          filing.textContent = row.date+" · "+row.form;
          result.append(document.createElement("br"),filing);
          if (row.topics) result.append(row.topics);
          if (row.analysis) result.append(" — "+row.analysis);
        }
      } catch {
        result.textContent = " Preview unavailable. Use the SEC link above.";
      } finally {
        button.disabled = false;
      }
    });
  }
  return block;
}

function renderBvPublicStockReporting() {
  if (!bvPublicStockReportingContent) return;
  const build = getAiUpdateSafety().buildBvPublicStockReporting;
  if (!currentUser || bvCoverageLoadedFor !== bvTaskScopeKey() || typeof build !== "function") {
    bvPublicStockReportingContent.textContent = "Public stock reporting is unavailable until the current portfolio loads.";
    return;
  }
  const rows = build(allInvestments.map(row => ({ ...row, entity: normalizeEntityName(row.entity), status: normalizeStatusName(row.status) })));
  bvPublicStockReportingContent.replaceChildren();
  bvPublicStockReportingContent.append(createPsqIssuerLookup());
  if (!rows.length) {
    bvPublicStockReportingContent.append("No visible public stock positions in Beaman Ventures or Lee Beaman.");
    return;
  }
  const addText = (parent, className, text) => {
    const p = document.createElement("p");
    p.className = className;
    p.textContent = text;
    parent.append(p);
  };
  addText(bvPublicStockReportingContent, "update-meta", "Review public filings and issuer earnings releases instead of private-sender coverage. Issuer links are for manual review. They do not enable monitoring or confirm ownership.");
  const edgar = document.createElement("a");
  edgar.href = "https://www.sec.gov/search-filings";
  edgar.target = "_blank";
  edgar.rel = "noopener noreferrer";
  edgar.textContent = "Search SEC EDGAR by company or ticker";
  const entities = new Map();
  for (const row of rows) entities.set(row.entity,(entities.get(row.entity) || 0)+1);
  addText(bvPublicStockReportingContent,"update-meta","Saved positions: "+Array.from(entities,([name,count])=>name+" "+count).join(" • "));
  bvPublicStockReportingContent.append(edgar);
  const list = document.createElement("div");
  list.className = "digest-preview-list";
  for (const row of rows) {
    const item = document.createElement("article");
    item.className = "digest-preview-item";
    addText(item, "highlight-value", row.company + " • " + row.entity);
    const listing = row.ticker ? (row.exchange ? row.exchange + ": " : "") + row.ticker : "No valid ticker on file";
    addText(item, "update-meta", listing + " • " + (row.status === "Approved" ? "Funding approved" : row.status));
    const cik = publicIssuerCik(row);
    if (cik) {
      const link = document.createElement("a");
      link.href = "https://www.sec.gov/edgar/browse/?CIK="+cik;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      link.textContent = "View "+row.ticker+" issuer filings";
      item.append(link);
    }
    if (row.similarPrivateRecord) addText(item, "update-meta", "A similarly named private record exists in this entity. Verify the instrument before reclassifying it.");
    list.append(item);
  }
  bvPublicStockReportingContent.append(list);
}

function reviewMove(updates,day,threshold=10) {
  const marks=new Map();
  for(const r of updates){
    if(r.officialValue==null||String(r.officialValue).trim()==="")continue;
    const date=r.valuationDate;
    if(typeof date!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(date)||date>day||
      !Number.isFinite(Date.parse(date))||new Date(date).toISOString().slice(0,10)!==date||
      r.currency!=="USD"||!/^\d+(\.\d+)?$/.test(String(r.officialValue)))return null;
    const value=Number(r.officialValue);
    if(!Number.isFinite(value)||value>Number.MAX_SAFE_INTEGER||(marks.has(date)&&marks.get(date)!==value))return null;
    marks.set(date,value);
  }
  const [end,start]=[...marks.keys()].sort().reverse();
  if(!start||!marks.get(start))return null;
  const pct=100*(marks.get(end)-marks.get(start))/marks.get(start);
  return Number.isFinite(pct)&&Math.abs(pct)>=threshold?{start,end,pct}:null;
}

function reviewList(parent,title,lines){
  if(!lines.length)return;
  const group=document.createElement("details"),head=document.createElement("summary");
  head.textContent=title+" ("+lines.length+")";
  group.append(head);
  for(const line of lines){
    const p=document.createElement("p");
    p.className="update-meta";p.textContent=line;group.append(p);
  }
  parent.append(group);
}

function sourceSearch(parent,messages){
  const input=document.createElement("input"),count=document.createElement("p");
  input.type="search";input.placeholder="Filter by sender, subject or notice type";
  input.setAttribute("aria-label",input.placeholder);
  count.setAttribute("aria-live","polite");
  if(messages.length)parent.append(input,count);
  const entries=[];
  input.addEventListener("input",()=>{
    const term=input.value.trim().toLowerCase();
    let n=0;
    for(const [node,key] of entries){
      node.hidden=!key.includes(term);
      if(!node.hidden)n++;
    }
    count.textContent=n+" of "+entries.length+" sources shown";
  });
  return (node,m)=>entries.push([node,[m.sender,m.subject,m.attention?.label,m.eligibilityStatus].join(" ").toLowerCase()]);
}

function operatingComparisons(updates,day,history=null){
  const series=new Map(),lines=[],sources=new Map();
  for(const update of updates){
    for(const report of Array.isArray(update.reportUpdates)?update.reportUpdates:[]){
      if(!report?.aiProposalId||!Number.isFinite(Date.parse(report.aiApprovedAt))||!Array.isArray(report.aiMetrics))continue;
      if(report.entity&&update.entity&&report.entity!==update.entity)continue;
      for(const m of report.aiMetrics){
        if(m?.role!=="reported"||!String(m.sourceEvidence||"").trim())continue;
        const field=String(m.field||"").toLowerCase().trim().replace(/^quarterly /,"");
        if(!["revenue","net revenue","gross revenue","ebitda","adjusted ebitda","net income","operating income","net profit"].includes(field))continue;
        const match=/^Q([1-4]) (20\d\d)$/i.exec(m.period);
        if(!match||!/^USD$/i.test(m.unit)||/\b(?:forecast|projected|budget|annualized|run.rate|ytd|target)\b/i.test(m.sourceEvidence))continue;
        const [,q,y]=match;
        if(new Date(Date.UTC(+y,+q*3,0)).toISOString().slice(0,10)>day)continue;
        if(!series.has(field))series.set(field,new Map());
        const points=series.get(field),index=+y*4+(+q)-1;
        const sourceKey=field+":"+index;
        if(!sources.has(sourceKey))sources.set(sourceKey,new Set());
        sources.get(sourceKey).add(String(report.aiSourceFilename||report.title||"Approved report").slice(0,120)+
          (m.sourcePage?" p. "+String(m.sourcePage).slice(0,10):"")+" · approved "+String(report.aiApprovedAt).slice(0,10));
        const raw=String(m.value).trim();
        const cents=Math.round(Number(raw.replace(/[$,]/g,""))*100);
        if(!/^-?\$?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d{1,2})?$/.test(raw)||
          !Number.isSafeInteger(cents)||(points.has(index)&&points.get(index)!==cents))points.set(index,null);
        else points.set(index,cents);
      }
    }
  }
  const usd=c=>(c/100).toLocaleString("en-US",{style:"currency",currency:"USD"});
  const label=i=>"Q"+(i%4+1)+" "+Math.floor(i/4);
  for(const [field,points] of series){
    const end=Math.max(...points.keys()),start=points.has(end-4)?end-4:end-1;
    if(history){
      const ordered=[...points.keys()].sort((a,b)=>a-b);
      let previous=null;
      for(const i of ordered){
        const value=points.get(i),prior=points.get(i-1);
        const ref=[...sources.get(field+":"+i)].sort().join("; ");
        const prefix=field+" · "+label(i)+" · ";
        if(previous!==null&&i>previous+1)history.holds.push(field+" · missing "+(i-previous-1)+" quarter(s) between "+label(previous)+" and "+label(i));
        previous=i;
        if(value==null){history.holds.push(prefix+"conflicting or invalid amount · "+ref);continue;}
        const delta=prior!=null&&Number.isSafeInteger(value-prior)?value-prior:null;
        history.rows.push(prefix+usd(value)+(delta===null?"":" · quarter change "+usd(delta))+" · "+ref);
        if(i===end&&delta!==null&&delta<0){
          history.declines.push(prefix+usd(prior)+" → "+usd(value)+" · "+usd(delta)+(prior>=0&&value<0?" · turned negative":""));
        }
      }
    }
    const a=points.get(start),b=points.get(end);
    if(a==null||b==null||!Number.isSafeInteger(b-a))continue;
    lines.push(field+" · "+label(start)+" "+usd(a)+" → "+label(end)+" "+usd(b)+" · change "+usd(b-a));
  }
  return lines;
}

function recoveryLane(row){
  const lane=row.reportingReviewLane||getAiUpdateSafety().bvReportingReviewLane?.(row);
  if(lane==="public-security-review")return "Check public filings and confirm security with custodian";
  if(lane==="parcel-statement-review")return "Separate parcel statements before attribution";
  if(lane==="custody-statement-review")return "Verify custody statements and asset classification";
  if(lane==="loan-statement-review")return "Verify note and loan statements before attribution";
  if(row.routingStatus==="report-review-only")return "Inspect approved original report subjects manually; no automatic analysis";
  if(row.routingStatus==="shared-advisor-only")return "Confirm holding and owner in each document";
  if(row.routingStatus!=="configured-route")return "Verify a reporting contact";
  return "Inspect prior correspondence";
}

function executiveReview(parent,coverage,companies){
  const review=getAiUpdateSafety().buildBvReportingReviewQueue(coverage);
  const gaps=review?.lanes[0].rows.filter(r=>["missing","older"].includes(r.coverage))
    .sort((a,b)=>(a.date||"").localeCompare(b.date||""))||[];
  const moves=[],operating=[],historyRows=[],holds=[],declines=[];
  let compared=0;
  for(const {latest:r,updates} of companies){
    if(r.isWatchlistOnly||!["Approved","Active","Funded","Partially Realized"].includes(normalizeStatusName(r.status))||
       !["Beaman Ventures","Lee Beaman"].includes(normalizeEntityName(r.entity))||
       !["Public Stock","Private Stock","Private Investment","Fund"].includes(r.assetType))continue;
    const history={rows:[],holds:[],declines:[]};
    const tag=line=>r.company+" · "+r.entity+" · "+line;
    for(const line of operatingComparisons(updates,coverage.day,history)){
      operating.push(r.company+" · "+r.entity+" · "+line);
    }
    historyRows.push(...history.rows.map(tag));
    holds.push(...history.holds.map(tag));
    declines.push(...history.declines.map(tag));
    const move=reviewMove(updates,coverage.day,0);
    if(move)compared++;
    if(move && Math.abs(move.pct)>=10)moves.push({...move,label:r.company+" · "+r.entity});
  }
  const intro=document.createElement("p");
  intro.textContent=gaps.length+" ordinary private-report gaps; "+(review?.classificationCount??0)+" positions need separate classification or statement review (saved classifications unchanged). "+(compared?
    moves.length+" official valuations moved at least 10% across "+compared+" comparable positions. Changes may include cash flows and are not returns.":
    "Valuation changes unavailable. No eligible position has two comparable dated USD marks.");
  parent.append(intro);
  reviewList(parent,"Private reports to review",gaps.map(r=>r.company+" · "+r.entity+" · "+(r.date?"Last report "+r.date:"No dated report")));
  for(const lane of (review?.lanes||[]).slice(1)) reviewList(parent,lane.label,lane.rows.map(r=>r.company+" · "+r.entity+" · Verify appropriate statement or security; no classification change."));
  reviewList(parent,"Valuation changes to verify",moves.sort((a,b)=>Math.abs(b.pct)-Math.abs(a.pct)).map(m=>m.label+" · "+(m.pct>0?"+":"")+m.pct.toFixed(1)+"% · "+m.start+" to "+m.end));
  const headline=document.createElement("p");
  headline.textContent="Mr. Beaman · "+coverage.day+" · "+operating.length+" operating comparisons from approved quarterly USD reports. "+(gaps.length?"Prioritize missing and overdue reports before drawing portfolio-wide conclusions.":"")+" Approval does not establish cash paid.";
  parent.append(headline);
  reviewList(parent,"Latest reported quarter · declines vs. previous quarter",declines.sort());
  reviewList(parent,"Quarterly reporting gaps and conflicting amounts",holds.sort());
  reviewList(parent,"Approved operating history · USD by position and quarter",historyRows);
  reviewList(parent,"Operating results · same quarter last year when available, otherwise previous quarter",operating.sort());

}

function entityOverview(privateRows,publicRows) {
  return ["Beaman Ventures","Lee Beaman"].map(entity=>{
    const priv=privateRows.filter(row=>row.entity===entity);
    const pub=publicRows.filter(row=>row.entity===entity);
    return {entity,privateCount:priv.length,publicCount:pub.length,
      approved:[...priv,...pub].filter(row=>row.status==="Approved").length,
      review:priv.filter(row=>getAiUpdateSafety().bvReportingReviewLane(row)==="private-report-review"&&(row.coverage==="older"||row.coverage==="missing")).length,
      separateReview:priv.filter(row=>getAiUpdateSafety().bvReportingReviewLane(row)!=="private-report-review").length,
      overlap:pub.filter(row=>row.similarPrivateRecord).length};
  });
}

function portfolioFigures(rows) {
  const sum=key=>rows.reduce((total,row)=>total+row[key],0);
  const gaps=rows.filter(r=>!Number.isFinite(r.value)||r.value<=0||!r.dated).length;
  const total=rows.length && !gaps ? sum("value") : null;
  const paid=sum("investedCapital"), returned=sum("distributions");
  return {total,gaps,paid,returned,calls:sum("recordedCalls"),
    multiple:total!==null && rows.every(r=>r.investedCapital>0) ? (total+returned)/paid : null,
    publicShare:total>0 ? rows.filter(r=>r.public).reduce((n,r)=>n+r.value,0)/total : null};
}

function appendFinancialOverview(summary) {
  const owners=["Beaman Ventures","Lee Beaman"];
  const positions=getCompanyCollections(allInvestments).filter(({latest:r})=>
    owners.includes(normalizeEntityName(r.entity)) && !r.isWatchlistOnly &&
    ["Approved","Active","Funded","Partially Realized"].includes(normalizeStatusName(r.status)) &&
    ["Public Stock","Private Investment","Private Stock","Fund"].includes(r.assetType));
  const rows=positions.map(({latest:r,updates})=>{
    const input=buildPerformanceInputs(updates);
    return {...input,approved:normalizeStatusName(r.status)==="Approved",entity:normalizeEntityName(r.entity),public:r.assetType==="Public Stock",
      value:toNumber(r.officialValue),dated:Boolean(r.valuationDate && parseDateValue(r.valuationDate,null)),currency:r.currency};
  });
  const note=document.createElement("p");
  note.className="update-meta";
  note.textContent="Funding approved, active, funded and partially realized stocks, private investments and funds only. Latest saved marks may have different dates. Recorded calls are not a balance due. Not a custody statement.";
  summary.append(note);
  if(!rows.length) {
    const unavailable=document.createElement("p");
    unavailable.textContent="Valuation, allocation and performance unavailable: no positions in scope.";
    summary.append(unavailable);
  }
  for(const owner of ["Combined",...owners]){
    const subset=rows.filter(r=>owner==="Combined"||r.entity===owner);
    if(!subset.length) continue;
    const card=document.createElement("article");
    card.className="digest-preview-item";
    const title=document.createElement("strong");
    title.textContent=owner+" · saved figures";
    card.append(title);
    const line=text=>{const p=document.createElement("p");p.textContent=text;card.append(p);};
    if(subset.some(r=>r.currency!=="USD")) line("Totals withheld: confirm USD currency for every position.");
    else {
      const f=portfolioFigures(subset);
      const pendingCash=subset.some(r=>r.approved);
      if(pendingCash) line("Capital activity and MOIC withheld: funding approval alone does not establish paid cash.");
      else line("Invested "+formatMoney(f.paid)+" · Recorded calls "+formatMoney(f.calls)+" · Distributions "+formatMoney(f.returned));
      if(f.total===null) line("Value and allocation withheld: "+f.gaps+" positions need a dated positive mark.");
      else {
        line("Official marks "+formatMoney(f.total)+" · Public "+(100*f.publicShare).toFixed(1)+"% · Private "+(100*(1-f.publicShare)).toFixed(1)+"%");
        if(!pendingCash) line(f.multiple===null?"MOIC unavailable: incomplete invested capital.":"Multiple on invested capital: "+f.multiple.toFixed(2)+"×");
      }
    }
    summary.append(card);
  }
}

function mountBvPortfolioCorrespondenceMonitor(parent) {
  if(!isMasterEditor()||currentUser?.email?.toLowerCase()!=="tyler@beamanventures.com")return;
  const scope=bvTaskScopeKey();
  const panel=document.createElement("section");
  panel.setAttribute("aria-label","Automatically monitored portfolio correspondence");
  const title=document.createElement("h3");title.textContent="Monitored portfolio correspondence";
  const intro=document.createElement("p");intro.className="update-meta";
  intro.textContent="Separate 15-minute review lane. It observes exact saved addresses and retains only investment-related correspondence cues, not attachments or email bodies.";
  const loadButton=document.createElement("button");loadButton.type="button";loadButton.className="secondary-button";
  loadButton.textContent="Load monitored correspondence";
  const result=document.createElement("div");result.setAttribute("aria-live","polite");
  panel.append(title,intro,loadButton,result);parent.append(panel);
  const current=()=>panel.isConnected&&scope===bvTaskScopeKey()&&isMasterEditor()&&currentUser?.email?.toLowerCase()==="tyler@beamanventures.com";
  const line=(target,value,cls="update-meta")=>{
    const p=document.createElement("p");p.className=cls;p.textContent=value;target.append(p);
  };
  const displayDate=value=>value?formatDiagnosticDateTime(value):"Not observed";
  addListener(loadButton,"click",async()=>{
    if(!current()||loadButton.disabled)return;
    loadButton.disabled=true;result.textContent="Loading the saved review feed…";
    try{
      const data=await fetchJson("/api/bv-intelligence/portfolio-correspondence-monitor");
      if(!current())return;
      if(!data.health)throw Error("Unavailable");
      const h=data.health,f=data.feed;
      result.replaceChildren();
      line(result,(h.enabled&&h.configured?"Enabled · every 15 minutes":"Disabled or not configured")+" · "+h.status,"highlight-value");
      line(result,"Checkpoint: "+(h.checkpointAt?displayDate(h.checkpointAt):"not established")+(h.backlogRemaining?" · catch-up backlog remains":"")+
        (h.lastAttemptAt?" · last attempt "+displayDate(h.lastAttemptAt):""));
      if(!f)return;
      if(!Array.isArray(f.rows)||!Array.isArray(f.contacts))throw Error("Unavailable");
      line(result,f.retainedCount+" retained review candidates · "+f.observedSavedContacts+"/"+f.uniqueSavedContacts+" distinct saved contact addresses observed · "+f.missingCurrentContact+" positions without a valid current email.");
      line(result,"Initial seven-day catch-up, then incremental. Rolling "+f.retentionDays+" days / maximum "+f.maxReviewRows+" review rows"+(f.capacityLimited?" — capacity was reached; older rows may be omitted":"")+". Observed From addresses are not authenticated, and retained candidates are not approved reports or confirmed owners.");
      if(!f.rows.length)line(result,"No retained candidates. A missing checkpoint or candidate does not establish complete mailbox or reporting coverage.");
      for(const row of f.rows){
        const card=document.createElement("article");card.className="digest-preview-item";
        line(card,row.subject,"highlight-value");
        line(card,row.sender+" · "+displayDate(row.receivedDateTime));
        const candidates=Array.isArray(row.candidates)?row.candidates:[];
        for(const c of candidates){
          const contact=c.contact==="current-saved"?"Current saved address at scan":c.contact==="historical-saved"?"Earlier saved address at scan":"Address not saved for this position at scan";
          line(card,c.company+" · "+c.entity+" · "+c.assetType+" · "+contact+(c.nameMatch?" · Holding-name cue":" · Name not established"));
        }
        if(row.candidateCount>candidates.length)line(card,(row.candidateCount-candidates.length)+" more possible matches not displayed.");
        if(row.candidateCount>1)line(card,"Multiple possible positions — no identity or owner established.");
        if(row.decisionDocument)line(card,"Possible decision document — inspect separately.");
        if(row.identityWarning)line(card,"Potential impersonation warning — independently verify.");
        if(row.attachmentsTruncated)line(card,"Attachment-name list incomplete; attachment contents were not opened.");
        line(card,"Association as of scan. Find the original in Outlook and review before taking action.");
        result.append(card);
      }
      const details=document.createElement("details"),summary=document.createElement("summary");
      summary.textContent="Saved contacts — "+f.contacts.length+" positions";
      details.append(summary);
      for(const c of f.contacts){
        line(details,c.company+" · "+c.entity+" · "+c.assetType,"highlight-value");
        if(!c.current?.length)line(details,"No valid current saved email.");
        for(const contact of c.current||[])line(details,contact.email+" · Current saved · Last observed: "+displayDate(contact.lastSeenAt));
        for(const contact of c.historical||[])line(details,contact.email+" · Earlier saved · Last observed: "+displayDate(contact.lastSeenAt));
      }
      result.append(details);
    }catch{
      if(current())result.textContent="Monitored correspondence unavailable. No records or settings changed.";
    }finally{if(current())loadButton.disabled=false;}
  });
}

// Sequential read-only history review. Each request is the existing bounded
// reviewer-only endpoint; do not change monitoring checkpoints or stage leads.
function mountBvInboxHistoryReview(parent,day,{current,from,through,previewButton,panelOutput}) {
  const safety=getAiUpdateSafety();
  const plan=safety.businessInboxHistoryPlan?.(day);
  if(!plan)return null;
  const section=document.createElement("section"),heading=document.createElement("h4"),intro=document.createElement("p");
  section.setAttribute("aria-label","90-day business Inbox review");
  heading.textContent="90-day business Inbox review";
  intro.className="update-meta";
  intro.textContent=plan.fromDate+" through "+plan.throughDate+" (Central), ending yesterday. Scan up to seven one-day windows at a time, sequentially. Partial days and failed requests remain unresolved. Counts are review cues, not unique deals or verified reports.";
  const controls=document.createElement("div");controls.className="card-actions";
  const run=document.createElement("button"),stop=document.createElement("button");
  for(const el of [run,stop]){el.type="button";el.className="secondary-button";controls.append(el);}
  run.textContent="Scan next 7 days";stop.textContent="Stop after current day";
  const status=document.createElement("p");status.setAttribute("role","status");status.className="update-meta";
  const details=document.createElement("details"),summary=document.createElement("summary"),results=document.createElement("div");
  summary.textContent="Date-by-date review results";details.append(summary,results);
  section.append(heading,intro,controls,status,details);parent.append(section);
  const rows=new Map();let busy=false,stopRequested=false,notice="";
  const active=()=>current()&&section.isConnected;
  const line=(root,value)=>{const p=document.createElement("p");p.className="update-meta";p.textContent=value;root.append(p);};
  function draw(){
    if(!active())return;
    const progress=safety.businessInboxHistoryProgress(plan,[...rows.values()]);
    if(!progress){run.disabled=stop.disabled=true;status.textContent="Review inventory unavailable.";return;}
    status.textContent=progress.finished+" of 90 dates finished under the page limit · "+progress.partial+" partial · "+progress.unscanned+" not yet scanned · "+progress.scanned+" mailbox rows checked · "+progress.matched+" correspondence cues · "+progress.cues+" opportunity cues ("+progress.unrecorded+" without a matching recorded source proposal). "+notice;
    run.disabled=busy||previewButton.disabled||!progress.nextDays.length;
    stop.disabled=!busy||stopRequested;
    results.replaceChildren();
    for(const row of progress.days){
      const article=document.createElement("div");article.className="digest-preview-item";
      line(article,row.day+" Central · "+(row.partial?"PARTIAL — additional messages may exist":"Bounded scan finished")+" · "+row.scanned+" mailbox rows · "+row.matched+" correspondence cues · "+row.cues+" opportunity cues ("+row.unrecorded+" without a recorded source)");
      const inspect=document.createElement("button");inspect.type="button";inspect.className="secondary-button";inspect.textContent="Prepare "+row.day+" for inspection";inspect.disabled=busy||previewButton.disabled;
      inspect.onclick=()=>{
        if(!active()||busy||previewButton.disabled)return;
        from.value=through.value=row.day;
        panelOutput.textContent="Date prepared; select Preview Inbox correspondence to inspect individual cues. No scan started.";
      };
      article.append(inspect);results.append(article);
    }
    line(results,"Session only. No subjects, senders, provider IDs, attachments, financial facts, or review decisions are stored. Reloading clears this inventory. A finished bounded scan is not proof of complete mailbox or portfolio coverage.");
  }
  // A manual preview contributes only if it was one full target calendar day.
  function record(result){
    if(!active())return false;
    const date=result?.window?.fromDate;
    if(!plan.days.includes(date))return false;
    const row=safety.businessInboxHistoryRow(result,date);
    if(!row)return false;
    if(!rows.has(date)||rows.get(date).partial||!row.partial)rows.set(date,row);
    draw();return true;
  }
  stop.onclick=()=>{if(active()&&busy){stopRequested=true;notice="Stopping after the current request.";draw();}};
  run.onclick=async()=>{
    if(!active()||busy||previewButton.disabled)return;
    const progress=safety.businessInboxHistoryProgress(plan,[...rows.values()]);
    if(!progress?.nextDays.length)return;
    busy=true;stopRequested=false;previewButton.disabled=from.disabled=through.disabled=true;draw();
    try{
      for(const date of progress.nextDays){
        if(!active()||stopRequested)break;
        notice="Scanning "+date+" Central…";draw();
        const params=new URLSearchParams({from:date,through:date});
        let result;
        try{result=await fetchJson("/api/bv-intelligence/portfolio-correspondence-preview?"+params.toString());}
        catch{if(active())notice="Paused on "+date+": preview unavailable. Retry the same day when the monitor is idle.";break;}
        if(!active())return;
        if(!record(result)){notice="Paused on "+date+": unexpected preview data. The date is not counted.";break;}
        notice=stopRequested?"Stopped after "+date+".":"Reviewed "+date+".";
      }
      if(active()&&!stopRequested&&!notice.startsWith("Paused")){
        const next=safety.businessInboxHistoryProgress(plan,[...rows.values()]);
        notice=next.nextDays.length?"Batch finished. Continue with the next seven dates.":next.partial?"All dates attempted; partial days remain unresolved.":"All 90 dates finished under the bounded page limit; review cues still require source verification.";
      }
    }finally{
      if(active()){
        busy=false;stopRequested=false;previewButton.disabled=from.disabled=through.disabled=false;draw();
      }
    }
  };
  draw();
  return {record,setManualBusy(){if(active())draw();}};
}

function mountBvPortfolioCorrespondencePreview(parent,day) {
  if(!isMasterEditor() || currentUser?.email?.toLowerCase()!=="tyler@beamanventures.com")return;
  const scope=bvTaskScopeKey();
  const panel=document.createElement("section");
  panel.setAttribute("aria-label","Business Inbox portfolio correspondence review");
  const title=document.createElement("h3");
  title.textContent="Business Inbox portfolio and opportunity review";
  const intro=document.createElement("p");
  intro.className="update-meta";
  intro.textContent="Read-only review of all senders in the business Inbox for saved Beaman Ventures and Lee Beaman investment correspondence and possible new opportunities. Current and earlier saved emails remain separate. No report, opportunity, owner, authenticity or trusted-sender status is confirmed; no proposal, checkpoint or record will be changed.";
  const fields=document.createElement("div");fields.className="card-actions";
  const dateInput=label=>{
    const wrapper=document.createElement("label");wrapper.textContent=label+" ";
    const input=document.createElement("input");input.type="date";input.value=day||"";input.max=day||"";
    wrapper.append(input);fields.append(wrapper);return input;
  };
  const from=dateInput("From (Central)"),through=dateInput("Through (Central)");
  const button=document.createElement("button");
  button.type="button";button.className="secondary-button";button.textContent="Preview Inbox correspondence";
  fields.append(button);
  const output=document.createElement("div");output.setAttribute("aria-live","polite");
  panel.append(title,intro,fields,output);parent.append(panel);
  const current=()=>panel.isConnected&&scope===bvTaskScopeKey()&&isMasterEditor()&&currentUser?.email?.toLowerCase()==="tyler@beamanventures.com";
  const line=(target,value,cls="update-meta")=>{
    const p=document.createElement("p");p.className=cls;p.textContent=value;target.append(p);
  };
  const history=mountBvInboxHistoryReview(panel,day,{current,from,through,previewButton:button,panelOutput:output});
  addListener(button,"click",async()=>{
    if(!current()||button.disabled||!from.value||!through.value)return;
    button.disabled=from.disabled=through.disabled=true;
    history?.setManualBusy();
    output.textContent="Reading a bounded Inbox date window…";
    try{
      const params=new URLSearchParams({from:from.value,through:through.value});
      const data=await fetchJson("/api/bv-intelligence/portfolio-correspondence-preview?"+params.toString());
      if(!current())return;
      if(!Array.isArray(data.rows)||!Array.isArray(data.contacts)||!Array.isArray(data.opportunityRows)||!data.opportunityCounts||!data.window)throw Error("Unavailable");
      history?.record(data);
      output.replaceChildren();
      line(output,data.window.fromDate+" through "+data.window.throughDate+" (Central) · "+data.scanned+" mailbox rows checked · "+data.matched+" correspondence candidates","highlight-value");
      line(output,data.partial?"Partial scan — bounded page limit reached. Narrow the date range; additional messages may exist.":"Selected Inbox window finished under the page limit. This is not evidence of complete correspondence, received reports or authenticated contacts.");
      line(output,data.uniqueSavedContacts+" distinct saved addresses (including earlier records) · "+data.observedSavedContacts+" observed as exact From addresses in inspected messages · "+data.missingCurrentContact+" saved positions without a valid current email.");
      line(output,"Name matches can be from forwarded or quoted text. Multiple candidates stay separate; all must be reconciled to the original in Outlook. An address not observed is not proof it is inactive.");
      const opportunitySection=document.createElement("section");
      opportunitySection.setAttribute("aria-label","Historical opportunity review");
      const opportunityTitle=document.createElement("h4");
      opportunityTitle.textContent="Possible investment opportunities — history only";
      opportunitySection.append(opportunityTitle);
      const counts=data.opportunityCounts;
      line(opportunitySection,counts.total+" opportunity cues · "+counts.unreviewed+" with no recorded source proposal · "+counts.priorSource+" matched to a prior source proposal · "+counts.repeated+" repeated thread/subject cues in this preview.","highlight-value");
      line(opportunitySection,"The same opportunity may already exist under a different source or title. These are unverified review cues, not saved leads. No historical proposal was created, no checkpoint was advanced, and no attachment contents were opened.");
      if(!data.opportunityRows.length)line(opportunitySection,"No opportunity cues in the inspected rows; this does not establish absence of opportunities.");
      for(const row of data.opportunityRows){
        const article=document.createElement("article");article.className="digest-preview-item";
        line(article,row.subject,"highlight-value");
        line(article,row.sender+" · "+formatDiagnosticDateTime(row.receivedDateTime));
        line(article,row.cue);
        const state=row.sourceReview==="prior-source"?"Prior recorded proposal source — check existing review":
          row.sourceReview==="repeated-in-preview"?"Repeated thread/subject cue — inspect the original once":
          "No recorded matching proposal source — verify existing pipeline and original mail";
        line(article,state);
        if(row.possibleHoldingCount){
          line(article,row.possibleHoldingCount+" possible saved-position association(s) — no holding or owner confirmed.");
          const holdings=Array.isArray(row.possibleHoldings)?row.possibleHoldings:[];
          for(const c of holdings){
            const evidence=c.contact==="current-saved"?"Exact current saved contact":c.contact==="historical-saved"?"Exact earlier saved contact":"Address not saved for this position";
            line(article,c.company+" · "+c.entity+" · "+c.assetType+" · "+c.status+" · "+evidence+(c.nameMatch?" · Holding-name cue":" · Holding name not established"));
          }
          if(row.possibleHoldingCount>holdings.length)line(article,(row.possibleHoldingCount-holdings.length)+" additional possible saved-position association(s); inspect correspondence separately.");
        }
        if(row.relatedProposalCount){
          line(article,row.relatedProposalCount+" possible related recorded proposal(s) — title evidence only; verify legal vehicle, owner and allocation.");
          const related=Array.isArray(row.relatedProposals)?row.relatedProposals:[];
          for(const p of related){
            const reviewStatus=p.status==="rejected"?"dismissed":p.status;
            line(article,p.title+" · "+reviewStatus+" · "+(p.sameSender?"Title/name cue and same observed From":"Title/name cue only"));
          }
          if(row.relatedProposalCount>related.length)line(article,(row.relatedProposalCount-related.length)+" additional related proposal cue(s); inspect the review history.");
        }
        if(row.attachmentsTruncated)line(article,"Attachment-name list incomplete.");
        opportunitySection.append(article);
      }
      output.append(opportunitySection);
      if(!data.rows.length)line(output,"No matching correspondence candidates in the inspected rows.");
      for(const row of data.rows){
        const article=document.createElement("article");article.className="digest-preview-item";
        line(article,row.subject,"highlight-value");
        line(article,row.sender+" · "+formatDiagnosticDateTime(row.receivedDateTime));
        const candidates=Array.isArray(row.candidates)?row.candidates:[];
        for(const c of candidates){
          const source=c.contact==="current-saved"?"Exact current saved contact":c.contact==="historical-saved"?"Exact earlier saved contact":"Address not saved for this position";
          line(article,c.company+" · "+c.entity+" · "+c.assetType+" · "+source+(c.nameMatch?" · Holding-name cue":" · Holding name not established"));
        }
        if(row.candidateCount>candidates.length)line(article,(row.candidateCount-candidates.length)+" more possible matches; narrow by inspecting the original.");
        if(row.candidateCount>1)line(article,"Multiple possible saved positions — no unique identity or owner established.");
        if(row.decisionDocument)line(article,"Possible decision document — inspect separately; not ordinary report evidence.");
        if(row.identityWarning)line(article,"Potential sender-impersonation warning — independently verify the original.");
        if(row.attachmentsTruncated)line(article,"Attachment-name list incomplete; attachment contents were not opened.");
        output.append(article);
      }
      const details=document.createElement("details"),summary=document.createElement("summary");
      summary.textContent="Saved contact inventory — "+data.contacts.length+" positions";
      details.append(summary);
      for(const row of data.contacts){
        line(details,row.company+" · "+row.entity+" · "+row.assetType+" · "+row.status,"highlight-value");
        if(!Array.isArray(row.current)||!row.current.length)line(details,"No valid current saved email.");
        for(const contact of (row.current||[]))line(details,contact.email+" · Current saved · "+contact.observed+" observed message(s)");
        for(const contact of (row.historical||[]))line(details,contact.email+" · Earlier saved · "+contact.observed+" observed message(s)");
      }
      output.append(details);
    }catch(error){
      if(current())output.textContent="Correspondence preview unavailable. Choose a valid Central date range or retry after the monitor finishes. No settings or records changed.";
    }finally{
      if(current()){button.disabled=from.disabled=through.disabled=false;history?.setManualBusy();}
    }
  });
}

function renderBvPortfolioCoverage(coverage = getBvVisibleCoverage()) {
  if (!bvCoverageContent) return;
  if (!coverage) {
    bvCoverageContent.textContent = "Coverage unavailable until the current portfolio loads.";
    return;
  }
  const labels = {missing:"No dated report recorded",older:"Older than 90 days",recent:"Within 90 days"};
  bvCoverageContent.innerHTML = `
    <p class="update-meta">${escapeHtml(coverage.day)} (Central time) • ${coverage.rows.length} visible saved private positions • ${coverage.recent} recent • ${coverage.older} older • ${coverage.missing} missing dated reports</p>
    <p class="update-meta">Recorded reports only, for approved, funded, active and partially realized private investments, private stock and funds in Beaman Ventures and Lee Beaman. Approved does not itself confirm funding. A missing report is not evidence of no change. The 90-day threshold is a review aid, not a contractual reporting deadline. Separate review lanes above are not changes to the saved classifications.</p>
    ${isMasterEditor() ? '<button type="button" class="secondary-button" id="bvSenderCoverageCheck">Review reporting contacts and sender coverage</button><div id="bvSenderCoverageResult" aria-live="polite"></div>' : ""}
    ${coverage.rows.length ? '<div class="digest-preview-list">' + coverage.rows.map(row => `<article class="digest-preview-item"><p class="highlight-value">${escapeHtml(row.company)} • ${escapeHtml(row.entity)}</p><p class="update-meta">${escapeHtml(row.status === "Approved" ? "Funding approved" : row.status)} • ${escapeHtml(labels[row.coverage])}${row.date ? " • " + escapeHtml(row.date) + " • " + row.ageDays + " days" : ""}</p></article>`).join("") + '</div>' : '<p class="update-meta">No visible positions meeting this scope.</p>'}
  `;
  const buildPublic=getAiUpdateSafety().buildBvPublicStockReporting;
  if (typeof buildPublic==="function" && currentUser && bvCoverageLoadedFor===bvTaskScopeKey()) {
    const publicRows=buildPublic(allInvestments.map(row=>({...row,entity:normalizeEntityName(row.entity),status:normalizeStatusName(row.status)})));
    const summary=document.createElement("section");
    summary.setAttribute("aria-label","Portfolio overview by entity");
    const title=document.createElement("h3");
    title.textContent="Portfolio by entity";
    summary.append(title);
    executiveReview(summary,coverage,getCompanyCollections(allInvestments));
    const evidence=getBvPendingEvidenceReview(coverage);
    const evidenceNote=document.createElement("p");
    evidenceNote.className="update-meta";
    evidenceNote.textContent=evidence?evidence.linkedGapCount+" ordinary report-gap positions have "+evidence.pendingCount+" exact-linked pending updates; "+evidence.withoutLinkedCount+" have no qualifying linked pending update in this view. Review pending evidence first; none counts as an approved report.":"Pending-evidence review unavailable until the current proposal inbox loads.";
    summary.append(evidenceNote);
    if(evidence)reviewList(summary,"Ordinary report gaps with linked pending evidence",evidence.rows.map(r=>r.company+" · "+r.entity+" · "+r.pendingCount+" pending update(s) · Latest correspondence "+r.latestSourceDate+(r.controlledPeriods.length?" · Controlled historical review: "+r.controlledPeriods.join(", "):" · Period unconfirmed")));
    for(const group of entityOverview(coverage.rows,publicRows)){
      const card=document.createElement("article");
      card.className="digest-preview-item";
      const name=document.createElement("strong");
      name.textContent=group.entity;
      const counts=document.createElement("p");
      counts.textContent=group.privateCount+" saved private positions · "+group.publicCount+" public positions";
      const review=document.createElement("p");
      review.className="update-meta";
      review.textContent=group.review+" ordinary private-report gaps · "+group.separateReview+" separate classification/statement review · "+group.approved+" funding approved · "+group.overlap+" possible public/private overlaps";
      card.append(name,counts,review);
      summary.append(card);
    }
    const pending=[...coverage.rows,...publicRows].filter(r=>r.status==="Approved");
    for(const entity of ["Beaman Ventures","Lee Beaman"]){
      const records=pending.filter(r=>r.entity===entity);
      reviewList(summary,entity+" · funding approved",records.map(r=>r.company+" · "+("ticker" in r? "Public · "+(r.ticker||"Ticker missing"):"Private")+""));
    }
    reviewList(summary,"Public issuers without a verified ticker",publicRows.filter(r=>!r.ticker).map(r=>r.company+" · "+r.entity));
    appendFinancialOverview(summary);
    bvCoverageContent.prepend(summary);
  }
  mountBvPortfolioCorrespondenceMonitor(bvCoverageContent);
  mountBvPortfolioCorrespondencePreview(bvCoverageContent,coverage.day);
  const button=document.getElementById("bvSenderCoverageCheck");
  const output=document.getElementById("bvSenderCoverageResult");
  if (button && output) addListener(button,"click",async()=>{
    const scope=bvTaskScopeKey();
    if (!scope || !isMasterEditor() || button.disabled) return;
    const current=()=>scope===bvTaskScopeKey() && isMasterEditor() && document.getElementById("bvSenderCoverageResult")===output;
    button.disabled=true;
    output.textContent="Comparing saved contacts with the existing sender rules…";
    try {
      const data=await fetchJson("/api/bv-intelligence/sender-coverage");
      if (!current()) return;
      if (!Array.isArray(data.rows) || !data.counts || !data.routingCounts) throw new Error("Coverage not available");
      output.replaceChildren();
      const appendText=(parent,text,cls)=>{
        const p=document.createElement("p"); p.className=cls||"update-meta"; p.textContent=text; parent.append(p);
      };
      appendText(output,data.total+" private positions • "+data.counts["approved-contact"]+" exact contact matches • "+data.counts["not-approved"]+" not approved • "+data.counts["domain-blocked"]+" blocked by domain rule • "+data.counts["missing-contact"]+" missing or invalid contacts","highlight-value");
      const routeLabels={"configured-route":"Configured automatic route","report-review-only":"Report review only — manual inspection","shared-advisor-only":"Shared advisor only","no-known-route":"No known sender route"};
      const policyLabels={"restricted-to-this-holding":"Saved contact restricted to this holding","restricted-elsewhere":"Saved contact restricted to other holdings","review-only-this-holding":"Saved report-review contact for this holding; no automatic analysis","review-only-elsewhere":"Saved report-review contact scoped elsewhere","shared-advisor":"Shared advisor — message must identify one holding"};
      appendText(output,data.routingCounts["configured-route"]+" configured automatic routes • "+(data.routingCounts["report-review-only"]||0)+" report-review-only routes • "+data.routingCounts["shared-advisor-only"]+" shared-advisor only • "+data.routingCounts["no-known-route"]+" no known route");
      appendText(output,"Based on "+data.approvedSenderCount+" approved exact addresses ("+(data.automaticSenderCount??data.approvedSenderCount)+" automatic, "+(data.reportReviewSenderCount||0)+" report-review only) and the latest saved record for each position. A configured route is not proof that a report was received or that a specific email will match. Review-only contacts are excluded from automatic analysis and staging.");
      appendText(output,"No mailbox check, email, or sender settings change occurred.");
      const credibility=data.contactCredibility;
      if(credibility&&Array.isArray(credibility.rows)){
        appendText(output,"Direct reporting contact review — "+credibility.total+" ordinary private holdings","highlight-value");
        appendText(output,credibility.counts.missing+" missing valid direct email • "+credibility.counts.verify+" need verification • "+credibility.counts.configured+" saved contacts align with approved routes. Route alignment is not authenticity verification. "+credibility.separateReviewCount+" separate classification/statement positions excluded.");
        for(const [key,label] of [["missing","Missing or invalid direct contact"],["verify","Credible reporting contact not yet established"]]){
          const rows=credibility.rows.filter(row=>row.status===key);
          if(!rows.length)appendText(output,label+" (0)");
          else reviewList(output,label,rows.map(row=>row.company+" · "+row.entity+" · "+row.reason));
        }
      }
      for(const [key,label] of [["missing-contact","Find reporting contact"],["not-approved","Verify contact before approval"]]){
        reviewList(output,label,data.rows.filter(r=>(!r.reportingReviewLane||r.reportingReviewLane==="private-report-review") && r.routingStatus==="no-known-route" && r.status===key).map(r=>r.company+" · "+r.entity));
      }
      // Re-read the current scoped snapshots after the route request returns.
      // The helper rejects stale, partial or contradictory snapshots.
      const visible=getBvVisibleCoverage(), safety=getAiUpdateSafety();
      const worklist=typeof safety.buildBvRecoveryWorklist==="function" ?
        safety.buildBvRecoveryWorklist(visible,getBvPendingEvidenceReview(visible),getBvFollowUpQueue(visible),data) : null;
      if(worklist){
        appendText(output,"Consolidated reporting recovery worklist — "+worklist.ordinaryGapCount+" ordinary gaps","highlight-value");
        appendText(output,"Each ordinary gap appears once. Pending evidence takes priority; a configured route or open task is not a received report. "+worklist.separateReviewCount+" separate classification/statement positions are not included. No task, email, proposal or sender setting is changed.");
        for(const group of worklist.groups){
          if(!group.count)appendText(output,group.label+" (0)");
          reviewList(output,group.label,group.rows.map(r=>r.company+" · "+r.entity+" · "+(r.lastReportDate?"Last recorded "+r.lastReportDate:"No dated report")+" · "+routeLabels[r.route]+(r.pendingCount?" · "+r.pendingCount+" linked pending update(s)":"")+" · "+(r.hasReportTask?"Report-related task already open":"No explicitly report-related open task")));
        }
      }else appendText(output,"Consolidated recovery worklist unavailable: reload the current portfolio, proposals and tasks before comparing sender routes.");
      const lanes=new Map();
      for(const row of data.rows){
        if(!row.reportingReviewLane||row.reportingReviewLane==="private-report-review")continue;
        const lane=recoveryLane(row);
        if(!lanes.has(lane))lanes.set(lane,[]);
        lanes.get(lane).push(row.company+" · "+row.entity+" · "+(row.lastReportDate||"No dated report"));
      }
      for(const [lane,items] of lanes)reviewList(output,lane,items.sort());
      reviewList(output,"All private positions without a configured automatic route",data.rows.filter(r=>r.routingStatus!=="configured-route").map(r=>r.company+" · "+r.entity+" · "+routeLabels[r.routingStatus]+" · "+(r.lastReportDate||"No dated report")+" · "+(r.reportingReviewLane && r.reportingReviewLane!=="private-report-review"?recoveryLane(r):r.routingStatus==="report-review-only"?"Inspect permitted direct subjects read-only":r.routingStatus==="shared-advisor-only"?"Verify identity in each report":"Verify a direct reporting contact")));
      const gaps=data.rows.filter(row=>(!row.reportingReviewLane||row.reportingReviewLane==="private-report-review") && row.routingStatus!=="configured-route" && ["missing","older"].includes(row.reportCoverage))
        .sort((a,b)=>(a.lastReportDate||"").localeCompare(b.lastReportDate||""));
      if (gaps.length) {
        const details=document.createElement("details"), summary=document.createElement("summary");
        summary.textContent="Reporting gaps that need manual source or contact review ("+gaps.length+")";
        details.append(summary);
        for (const row of gaps) appendText(details,row.company+" • "+row.entity+" • "+routeLabels[row.routingStatus]+" • "+labels[row.reportCoverage]);
        output.append(details);
      }
      const review=data.expansionReview;
      if (review && Array.isArray(review.candidates)) {
        const details=document.createElement("details"), summary=document.createElement("summary");
        summary.textContent="Review unique sender candidates ("+review.candidateCount+")";
        details.append(summary);
        appendText(details,"Ordered by missing and older recorded reports, not investment urgency. A candidate is a saved contact, not independently verified authorization. "+review.domainHeldCount+" unique unapproved contacts fail the existing domain rule; "+review.internalHeldCount+" internal contacts and "+review.consumerHeldCount+" consumer-email addresses are held for separate review. "+review.policyHeldCount+" already have a sender policy and need separate review. "+(review.reportingLaneHeldCount||0)+" contacts are held for security, custody, loan or parcel classification review. Verify shared contacts cover each linked position before approval.");
        const chosen=new Set(), copy=document.createElement("button"), packetCopy=document.createElement("button"), feedback=document.createElement("p"), projection=document.createElement("p");
        copy.type="button"; copy.className="secondary-button"; copy.disabled=true;
        copy.textContent="Copy selected addresses for review";
        packetCopy.type="button"; packetCopy.className="secondary-button"; packetCopy.disabled=true;
        packetCopy.textContent="Copy exact batch for approval";
        projection.className="update-meta"; projection.setAttribute("aria-live","polite");
        feedback.className="update-meta"; feedback.setAttribute("aria-live","polite");
        const packet=()=>{
          const builder=getAiUpdateSafety().buildBvSenderExpansionPacket;
          return typeof builder==="function" ? builder(data,[...chosen]) : {ready:false,reason:"Refresh this page to load the latest batch review."};
        };
        const updateSelection=()=>{
          const result=packet(), clipboard=Boolean(navigator.clipboard?.writeText);
          copy.disabled=packetCopy.disabled=!result.ready || !clipboard;
          feedback.textContent=chosen.size+" selected. Copying does not approve a sender.";
          projection.textContent=result.ready
            ? "If explicitly approved: "+result.currentSenders+" → "+result.projectedSenders+" exact monitored senders; "+result.currentMatches+" → "+result.projectedMatches+" of "+result.total+" saved contact matches. "+result.linkedCount+" linked positions; "+result.missing+" missing dated reports; "+result.older+" older than 90 days. "+(result.sharedCount?result.sharedCount+" shared contacts need scope verification. ":"")+"Projected contact matches, not reports received."
            : result.reason;
        };
        for (const candidate of review.candidates) {
          const row=document.createElement("div"); row.className="digest-preview-item";
          const label=document.createElement("label"), checkbox=document.createElement("input");
          checkbox.type="checkbox"; checkbox.checked=false;
          label.append(checkbox,document.createTextNode(" "+candidate.email));
          row.append(label);
          if (candidate.positions.length>1) appendText(row,"Shared saved contact — verify scope for all "+candidate.positions.length+" positions.");
          appendText(row,candidate.missing+" missing dated reports • "+candidate.older+" older than 90 days • "+candidate.recent+" recent");
          for (const position of candidate.positions) appendText(row,position.company+" • "+position.entity+" • "+(position.lastReportDate?"Last recorded report "+position.lastReportDate:"No dated report recorded")+(position.positionStatus==="Approved"?" • Funding not inferred":""));
          checkbox.addEventListener("change",()=>{
            if (!current()) return;
            if (checkbox.checked) chosen.add(candidate.email); else chosen.delete(candidate.email);
            updateSelection();
          });
          details.append(row);
        }
        copy.addEventListener("click",async()=>{
          if (!current() || copy.disabled) return;
          const result=packet(); if (!result.ready) return;
          try {
            await navigator.clipboard.writeText(result.emails.join("\n"));
            if (current()) feedback.textContent="Copied "+chosen.size+" addresses for manual review only. No sender rule changed.";
          } catch { if (current()) feedback.textContent="Clipboard unavailable; review the selected addresses manually."; }
        });
        packetCopy.addEventListener("click",async()=>{
          if (!current() || packetCopy.disabled) return;
          const result=packet(); if (!result.ready) return;
          try {
            await navigator.clipboard.writeText(result.text);
            if (current()) feedback.textContent="Copied the exact proposed batch for manual review. No sender rule changed.";
          } catch { if (current()) feedback.textContent="Clipboard unavailable; review the selected addresses manually."; }
        });
        details.append(projection,copy,packetCopy,feedback); updateSelection();
        output.append(details);
      }
      const groups=[
        ["not-approved","Saved contacts not yet approved"],
        ["domain-blocked","Exact matches blocked by a domain rule"],
        ["missing-contact","Missing or invalid saved contacts"],
        ["approved-contact","Exact contact matches"]
      ];
      for (const [status,label] of groups) {
        const rows=data.rows.filter(row=>row.status===status);
        const details=document.createElement("details"), summary=document.createElement("summary");
        summary.textContent=label+" ("+rows.length+")";
        details.append(summary);
        for (const row of rows) {
          appendText(details,row.company+" • "+row.entity+(row.contactEmail?" • "+row.contactEmail:"")+
            " • "+routeLabels[row.routingStatus]+(policyLabels[row.contactPolicy]?" • "+policyLabels[row.contactPolicy]:"")+
            (row.scopedSenderCount?" • "+row.scopedSenderCount+" approved automatic address"+(row.scopedSenderCount===1?"":"es")+" scoped to this holding":"")+(row.reviewOnlySenderCount?" • "+row.reviewOnlySenderCount+" review-only contact"+(row.reviewOnlySenderCount===1?"":"s")+" scoped to this holding":"")+
            (row.internalContact?" • Internal contact":"")+(row.consumerEmailContact?" • Consumer email — verify separately":""));
        }
        output.append(details);
      }
    } catch {
      if (current()) output.textContent="Sender coverage unavailable. No mailbox check or settings change occurred.";
    } finally { if (current()) button.disabled=false; }
  });
}

function bvTaskScopeKey(user = currentUser) {
  return user ? JSON.stringify([user.email,user.role]) : "";
}

function getBvFollowUpQueue(coverage = getBvVisibleCoverage()) {
  const safety = getAiUpdateSafety();
  if (!coverage || !currentUser || bvTasksLoadedFor !== bvTaskScopeKey() || typeof safety.buildBvFollowUpQueue !== "function") return null;
  return safety.buildBvFollowUpQueue(coverage, allTasks.map(task=>({...task,entity:normalizeEntityName(task.entity)})));
}

function renderBvFollowUp(coverage = getBvVisibleCoverage()) {
  if (!bvFollowUpContent) return;
  const queue = getBvFollowUpQueue(coverage);
  if (!queue) {
    bvFollowUpContent.textContent = "Follow-up review unavailable until the visible portfolio and tasks load.";
    return;
  }
  const labels = {overdue:"Overdue",today:"Due today",upcoming:"Upcoming",undated:"No valid due date"};
  const privateGap=row=>getAiUpdateSafety().bvReportingReviewLane(row)==="private-report-review";
  const ordinaryGaps=queue.gaps.filter(privateGap);
  const separateGaps=queue.gaps.filter(row=>!privateGap(row));
  const evidence=getBvPendingEvidenceReview(coverage);
  const edit = canEditWorkspace();
  bvFollowUpContent.innerHTML = `
    <p class="update-meta">${escapeHtml(queue.day)} (Central time) • ${queue.actions.length} open portfolio tasks • ${queue.overdue} overdue • ${queue.today} due today • ${queue.blocked} blocked</p>
    <p class="update-meta">Shows existing open tasks linked to visible private positions by company and entity. General or unassigned-entity tasks are not included. No task or email is created automatically.</p>
    ${queue.actions.length ? '<div class="digest-preview-list">' + queue.actions.map(task=>`<article class="digest-preview-item">
      <p class="highlight-value">${escapeHtml(task.title)}</p><p class="update-meta">${escapeHtml(task.company)} • ${escapeHtml(task.entity)} • ${escapeHtml(labels[task.timing])}${task.dueDate ? " • " + escapeHtml(task.dueDate) : ""} • ${escapeHtml(task.status)} • ${escapeHtml(task.priority || "Priority not set")} • ${escapeHtml(task.assignee || "Unassigned")}</p>
      ${edit ? `<button type="button" class="secondary-button" data-bv-edit-task="${escapeHtml(task.id)}">Open task</button>` : ""}
    </article>`).join("") + '</div>' : '<p class="update-meta">No linked open tasks recorded.</p>'}
    <details><summary>Ordinary private-report gaps (${ordinaryGaps.length})</summary>
      <p class="update-meta">${ordinaryGaps.filter(row=>!row.hasReportTask).length} gaps have no open linked task with an explicitly report-related title. This is a review suggestion, not proof that follow-up is required or a contractual due date.</p>
      ${ordinaryGaps.length ? '<div class="digest-preview-list">' + ordinaryGaps.map(row=>`<article class="digest-preview-item">
        <p class="highlight-value">${escapeHtml(row.company)} • ${escapeHtml(row.entity)}</p>
        <p class="update-meta">${escapeHtml(row.coverage === "missing" ? "No dated report recorded" : "Last recorded " + row.date)} • ${escapeHtml(row.status === "Approved" ? "Funding approved" : row.status)} • ${row.hasReportTask ? "Report-related task already open" : bvGapHasLinkedEvidence(evidence,row) ? "Review linked pending evidence first" : !evidence ? "Pending evidence unavailable; review inbox first" : "Review suggested"}</p>
        ${edit && !row.hasReportTask && evidence && !bvGapHasLinkedEvidence(evidence,row) ? `<button type="button" class="secondary-button" data-bv-gap-company="${escapeHtml(row.company)}" data-bv-gap-entity="${escapeHtml(row.entity)}">Draft follow-up task</button>` : ""}
      </article>`).join("") + '</div>' : '<p class="update-meta">No gaps in this scope.</p>'}
    </details>
    <details><summary>Separate classification or statement gaps (${separateGaps.length})</summary>
      <p class="update-meta">Verify the appropriate holding and statement type before pursuing an ordinary private report. Existing tasks remain visible above; no draft is suggested for these classification hints.</p>
      ${separateGaps.map(row=>`<p class="update-meta">${escapeHtml(row.company)} • ${escapeHtml(row.entity)} • ${escapeHtml(recoveryLane(row))}</p>`).join("")}
    </details>`;
}

function openBvTaskDraft({title,company="",entity="",description=""} = {}) {
  if (!currentUser || !canEditWorkspace() || !taskForm) return;
  showWorkspaceView("tasks");
  if (editingTaskId.value || ["title","company","description","assignee","dueDate","entity"].some(name=>String(taskForm.elements[name]?.value || "").trim())) {
    taskMessage.textContent = "Finish or clear the current task draft before opening another.";
    window.scrollTo({top:0,behavior:"smooth"});
    return;
  }
  resetTaskForm();
  taskForm.elements.title.value = title;
  taskForm.elements.company.value = company;
  taskForm.elements.entity.value = entity;
  taskForm.elements.category.value = "Follow-up";
  taskForm.elements.description.value = description;
  bvTaskDraftScope = bvTaskScopeKey();
  cancelTaskEditButton.textContent = "Discard draft";
  cancelTaskEditButton.classList.remove("hidden");
  taskMessage.textContent = "Draft only. Review company, entity, assignee and due date, then Save task.";
  window.scrollTo({top:0,behavior:"smooth"});
}

addListener(bvFollowUpContent,"click",event=>{
  if (!currentUser || !canEditWorkspace()) return;
  const editButton = event.target.closest("[data-bv-edit-task]");
  const gapButton = event.target.closest("[data-bv-gap-company]");
  const queue = getBvFollowUpQueue();
  if (!queue) return;
  if (editButton) {
    const action = queue.actions.find(row=>row.id === editButton.dataset.bvEditTask);
    if (!action) return;
    showWorkspaceView("tasks");
    if (editingTaskId.value || ["title","company","description","assignee","dueDate","entity"].some(name=>String(taskForm.elements[name]?.value || "").trim())) {
      taskMessage.textContent = "Finish or clear the current task draft before opening another.";
      return;
    }
    beginEditTask(action.id);
  } else if (gapButton) {
    const gap = queue.gaps.find(row=>row.company === gapButton.dataset.bvGapCompany && row.entity === gapButton.dataset.bvGapEntity && !row.hasReportTask && getAiUpdateSafety().bvReportingReviewLane(row)==="private-report-review");
    const evidence=getBvPendingEvidenceReview();
    if (!gap||!evidence||bvGapHasLinkedEvidence(evidence,gap)) return;
    openBvTaskDraft({title:"Review report coverage — " + gap.company,company:gap.company,entity:gap.entity,
      description:(gap.coverage === "missing" ? "No dated report is recorded in the app." : "Latest recorded report: " + gap.date + ".") +
      " Check whether a newer report exists and follow up if appropriate. " + (gap.status === "Approved" ? "Confirm current funding/holding status before outreach." : "")});
  }
});

function renderAiUpdateInbox() {
  if (!aiUpdateInboxSummary || !aiUpdateInboxList || !aiUpdateProposalDetail) {
    return;
  }
  syncAiEmailIntakeControls();
  const coverage = getBvVisibleCoverage();
  renderBvDailyBrief(coverage);
  renderBvPortfolioCoverage(coverage);
  renderBvPublicStockReporting();
  renderBvFollowUp(coverage);

  const pendingCount = Number(aiUpdateProposalCounts.pending || 0);
  const reviewedCount = ["approved", "rejected", "superseded"].reduce((total, status) => total + Number(aiUpdateProposalCounts[status] || 0), 0);
  const pipeline = getAiUpdateSafety().buildBvPipelineReview?.(bvBriefLoadedFor === bvTaskScopeKey() ? allAiUpdateProposals : null);
  const pipelineGroup = (title,group) => `<p class="update-meta">${escapeHtml(title)}: ${escapeHtml(String(group.count))}</p>${group.count ? `<details><summary>Review ${escapeHtml(title.toLowerCase())}</summary><ul>${group.items.map(item=>`<li><button class="link-button company-link" type="button" data-action="view-pipeline-candidate" data-id="${escapeHtml(item.id)}">${escapeHtml(item.name)}</button><p class="update-meta">${escapeHtml(item.date||"Source date unknown")} • ${escapeHtml(item.entity)}${item.caution?` • ${escapeHtml(item.caution)}`:""}</p></li>`).join("")}</ul>${group.omitted?`<p class="update-meta">+${escapeHtml(String(group.omitted))} more in the pending inbox.</p>`:""}</details>`:""}`;
  aiUpdateInboxSummary.innerHTML = `
    <article class="dashboard-card">
      <p class="dashboard-label">Pending review</p>
      <p class="dashboard-value">${escapeHtml(String(pendingCount))}</p>
    </article>
    <article class="dashboard-card">
      <p class="dashboard-label">New opportunity pipeline review</p>
      ${pipeline?`<p class="dashboard-value">${escapeHtml(String(pipeline.opportunities.count))}</p><p class="update-meta">Pending detections, not saved pipeline deals or funded investments.</p>${pipelineGroup("Potential new opportunities",pipeline.opportunities)}${pipeline.inboxDiscovery?pipelineGroup("Business Inbox discoveries — verify source",pipeline.inboxDiscovery):""}${pipeline.sourceTypeReview?pipelineGroup("Source-type caution — verify original (not dismissed)",pipeline.sourceTypeReview):""}${pipelineGroup("Identity or existing-match review",pipeline.identityReview)}${pipelineGroup("Separate decision-document review",pipeline.decisionReview)}`:`<p class="update-meta">Opportunity review unavailable until current proposals load.</p>`}
    </article>
    <article class="dashboard-card">
      <p class="dashboard-label">Review history</p>
      <button class="secondary-button" type="button" data-action="toggle-ai-review-history" aria-pressed="${aiUpdateInboxShowHistory}">
        ${aiUpdateInboxShowHistory ? "Back to pending inbox" : `View history (${escapeHtml(String(reviewedCount))})`}
      </button>
      ${aiUpdateInboxShowHistory ? `<p class="update-meta">${escapeHtml(String(aiUpdateProposalCounts.approved || 0))} approved • ${escapeHtml(String(aiUpdateProposalCounts.rejected || 0))} dismissed • ${escapeHtml(String(aiUpdateProposalCounts.superseded || 0))} superseded</p>` : ""}
    </article>`;

  const selectProposals = getAiUpdateSafety().selectAiUpdateInboxProposals || ((items, history) =>
    items.filter(item => item && (history ? ["approved", "rejected", "superseded"].includes(item.status) : item.status === "pending")));
  const proposals = selectProposals(allAiUpdateProposals, aiUpdateInboxShowHistory);
  if (selectedAiUpdateProposalId && !proposals.some(proposal => proposal.id === selectedAiUpdateProposalId)) {
    selectedAiUpdateProposalId = "";
  }

  aiUpdateInboxList.innerHTML = proposals.length
    ? proposals
        .map(
          (proposal) => `
            <article class="update-card ai-update-card ${proposal.id === selectedAiUpdateProposalId ? "is-selected" : ""}">
              <p class="feature-kicker">${escapeHtml(getAiProposalTypeLabel(proposal))}</p>
              <div class="update-head">
                <button class="link-button company-link" type="button" data-action="view-ai-proposal" data-id="${escapeHtml(proposal.id)}">
                  ${escapeHtml(getAiProposalInvestmentName(proposal))}
                </button>
                <span class="status-chip">${escapeHtml(proposal.status === "rejected" ? "Dismissed" : proposal.status)}</span>
              </div>
              <p class="update-meta">
                ${escapeHtml(getAiProposalEntity(proposal))} • Source ${escapeHtml(formatInvestorSourceDate(proposal.sourceDate))} • ${escapeHtml(formatConfidence(proposal.confidenceScore))}
              </p>
              <p class="update-meta">
                ${escapeHtml(proposal.sender || "Sender not set")} • ${escapeHtml(proposal.subject || "No subject")}
              </p>
              ${proposal.opportunityName ? `<p class="update-meta">Opportunity: ${escapeHtml(proposal.opportunityName)} • Same source email: ${escapeHtml(String(allAiUpdateProposals.filter((item) => item.status === "pending" && item.opportunityId && item.sourceMessageKey === proposal.sourceMessageKey).length))}</p>` : ""}
              <p class="update-notes">${escapeHtml(summarizeText(
                getAiUpdateSafety().formatAiUpdateProposalSummary
                  ? getAiUpdateSafety().formatAiUpdateProposalSummary(proposal)
                  : getAiUpdateSafety().periodSummary(proposal) || "No summary staged.",
                ""
              ))}</p>
              <p class="update-meta">Created ${escapeHtml(formatDisplayDate(proposal.createdAt))}</p>
              ${proposal.status === "pending" && currentUser && canEditWorkspace() ? `<div class="card-actions"><button class="secondary-button danger-button" type="button" data-action="reject-ai-proposal" data-id="${escapeHtml(proposal.id)}" ${dismissingAiUpdateProposalIds.has(proposal.id) ? "disabled" : ""}>Dismiss</button></div>` : ""}
            </article>
          `
        )
        .join("")
    : `<p class="update-meta">${aiUpdateInboxShowHistory ? "No reviewed proposals yet." : "You’re all caught up. No pending proposals."}</p>`;

  renderAiUpdateProposalDetail();
}

// Forwarded reports are explicitly matched existing-investment updates.
// Only the Master Editor can open the saved, bounded quoted material; this
// panel performs no mailbox read, reanalysis or portfolio mutation.
function isExplicitForwardedReport(proposal) {
  return proposal?.proposalType === "investment-update" &&
    Boolean(proposal.investmentId) &&
    /^forwarded-report-[a-f0-9]{24}$/.test(String(proposal.opportunityId || ""));
}

function renderForwardedReportSourceReview(proposal) {
  if (!isMasterEditor() || !isExplicitForwardedReport(proposal)) return "";
  const data = proposal.extractedData || {};
  const source = data.source || {};
  const original = typeof source.originalText === "string" ? source.originalText : "";
  const limit = 16000;
  const excerpt = original.slice(0, limit);
  const warnings = [...(Array.isArray(data.warnings) ? data.warnings : []),
    ...(Array.isArray(data.unresolved) ? data.unresolved : [])]
    .map(getAiWarningMessage).filter(Boolean);
  const distinctWarnings = [...new Set(warnings)];
  const claims = Array.isArray(data.unverifiedClaims) ? data.unverifiedClaims.filter(claim => claim && typeof claim === "object") : [];
  return `
    <section class="ai-detail-section">
      <h4>Review Preserved Source</h4>
      <p class="update-meta">This is an explicitly matched, forwarded report. Quoted sender and report claims are not independently authenticated. Match confidence is not proof of the issuer's claims.</p>
      ${data.analyzedAt ? `<p class="update-meta">Last analyzed: ${escapeHtml(formatDiagnosticDateTime(data.analyzedAt))}</p>` : ""}
      ${excerpt ? `<details><summary>Read saved report excerpt</summary>
        <p class="update-meta">Saved analysis evidence only; not the complete email or attachments.${original.length > limit ? " Display limited to 16,000 characters." : ""} No mailbox access occurs when opening this excerpt.</p>
        <pre class="ai-json-block" style="white-space:pre-wrap;overflow-wrap:anywhere;max-height:32rem;overflow:auto">${escapeHtml(excerpt)}</pre>
      </details>` : '<p class="update-meta">No saved report excerpt is available. Review the original correspondence before approval.</p>'}
      ${distinctWarnings.length ? `<details><summary>Analysis cautions (${distinctWarnings.length})</summary><ul>${distinctWarnings.slice(0, 20).map(warning => `<li>${escapeHtml(warning)}</li>`).join("")}</ul>${distinctWarnings.length > 20 ? '<p class="update-meta">Showing the first 20 cautions.</p>' : ""}</details>` : ""}
      ${claims.length ? `<details><summary>Unverified claims — not staged as facts (${claims.length})</summary>${renderUnverifiedClaims(claims.slice(0, 20))}${claims.length > 20 ? '<p class="update-meta">Showing the first 20 claims.</p>' : ""}</details>` : ""}
    </section>`;
}

function isControlledHistoricalReport(proposal){
  return /^historical-report-[a-f0-9]{24}$/.test(String(proposal?.opportunityId||""));
}
function renderControlledHistoricalReport(proposal){
  if(!isMasterEditor()||!isControlledHistoricalReport(proposal))return "";
  const report=proposal.extractedData?.historicalReport||{};
  const source=proposal.extractedData?.source||{};
  return `<section class="ai-detail-section"><h4>Historical source review</h4>
    <p class="update-meta">${escapeHtml(report.company||"")} • ${escapeHtml(report.entity||"")} • ${escapeHtml(report.period||"")} • ${escapeHtml(source.filename||"")}</p>
    <p>${String(source.filename||"").startsWith("Email body • ")?"Email excerpts for review only. Archival is disabled.":"Unverified extracted passages. Approval archives report evidence only; it does not verify figures, modify financial fields, or authorize funding."}</p>
    ${(Array.isArray(report.passages)?report.passages:[]).map(item=>`<article><p class="highlight-value">${escapeHtml(item.topic)} • ${item.page?"PDF page "+escapeHtml(String(item.page)):"Email excerpt"}</p><blockquote style="white-space:pre-wrap">${escapeHtml(item.text)}</blockquote></article>`).join("")}
    <details><summary>Read saved extracted PDF text</summary><pre class="ai-json-block" style="white-space:pre-wrap;overflow-wrap:anywhere;max-height:32rem;overflow:auto">${escapeHtml(String(source.originalText||"").slice(0,60000))}</pre></details>
    </section>`;
}

function renderAiUpdateProposalDetail() {
  if (!aiUpdateProposalDetail) {
    return;
  }

  const proposal = allAiUpdateProposals.find((item) => item.id === selectedAiUpdateProposalId);
  if (!proposal) {
    aiUpdateProposalDetail.classList.add("hidden");
    aiUpdateProposalDetail.innerHTML = "";
    return;
  }

  aiUpdateProposalDetail.classList.remove("hidden");
  if (proposal.proposalType === "new-deal") {
    aiUpdateProposalDetail.innerHTML = renderNewDealProposalDetail(proposal);
    return;
  }
  aiUpdateProposalDetail.innerHTML = `
    <div class="panel-header">
      <div>
        <p class="feature-kicker">Existing Investment Update</p>
        <h3>${escapeHtml(getAiProposalInvestmentName(proposal))}</h3>
        <p class="section-copy">Proposed update staged ${escapeHtml(formatDisplayDate(proposal.createdAt))}</p>
      </div>
      <button class="secondary-button" type="button" data-action="close-ai-proposal">Close</button>
    </div>

    <section class="ai-detail-section">
      <h4>Match</h4>
      <div class="company-summary-grid">
        <article class="company-summary-card"><p class="dashboard-label">Investment</p><p class="highlight-value">${escapeHtml(getAiProposalInvestmentName(proposal))}</p></article>
        <article class="company-summary-card"><p class="dashboard-label">Entity</p><p class="highlight-value">${escapeHtml(getAiProposalEntity(proposal))}</p></article>
        <article class="company-summary-card"><p class="dashboard-label">Confidence</p><p class="highlight-value">${escapeHtml(formatConfidence(proposal.confidenceScore))}</p></article>
      </div>
      <p class="update-meta">${escapeHtml(proposal.matchReason || "No match reason provided.")}</p>
    </section>

    <section class="ai-detail-section">
      <h4>Source</h4>
      <p class="update-meta">${escapeHtml(proposal.sender || "Sender not set")} • ${escapeHtml(proposal.subject || "No subject")}</p>
      <p class="update-meta">${escapeHtml(proposal.sourceType || "Source type not set")} • ${escapeHtml(getAiUpdateSafety().formatReportMetadata(proposal.sourceIdentifier) || "No source identifier")} • ${escapeHtml(formatInvestorSourceDate(proposal.sourceDate))}</p>
      ${
        Array.isArray(proposal.documents) && proposal.documents.length
          ? `<div class="document-pill-row">${proposal.documents
              .map((document) =>
                document.url
                  ? `<a class="document-pill" href="${escapeHtml(document.url)}" target="_blank" rel="noreferrer">${escapeHtml(document.name || document.url)}</a>`
                  : `<span class="document-pill">${escapeHtml(document.name || document.id || "Attachment")}</span>`
              )
              .join("")}</div>`
          : '<p class="update-meta">No attachment references.</p>'
      }
    </section>

    ${renderForwardedReportSourceReview(proposal)}
    ${renderControlledHistoricalReport(proposal)}

    <section class="ai-detail-section">
      <h4>What Changed</h4>
      <p class="update-notes ai-summary-note">${escapeHtml(getAiUpdateSafety().periodSummary(proposal) || "No summary staged.")}</p>
    </section>

    <section class="ai-detail-section">
      <h4>Extracted Information</h4>
      ${renderExtractedData(proposal.extractedData)}
    </section>

    <section class="ai-detail-section">
      <h4>Material Developments</h4>
      ${renderMaterialDevelopments(proposal.extractedData)}
    </section>

    <section class="ai-detail-section">
      <h4>Proposed Changes</h4>
      ${renderProposedChanges(proposal.proposedChanges)}
    </section>

    <section class="ai-detail-section">
      <h4>Review</h4>
      <p class="update-meta">Status: ${escapeHtml(proposal.status)}${
        proposal.reviewedBy
          ? ` • Reviewed by ${escapeHtml(proposal.reviewedBy)} on ${escapeHtml(formatDisplayDate(proposal.reviewedAt))}`
          : ""
      }</p>
      ${
        proposal.status === "pending" && canEditWorkspace()
          ? `<div class="card-actions">
              ${isMasterEditor() && proposal.sourceMessageKey && !isControlledHistoricalReport(proposal) ? `<button class="secondary-button" type="button" data-action="reanalyze-source-message" data-id="${escapeHtml(proposal.id)}">${isExplicitForwardedReport(proposal) ? "Refresh this pending report" : "Reanalyze full source email"}</button>` : ""}
              ${!isControlledHistoricalReport(proposal)||(isMasterEditor()&&!String(proposal.extractedData?.source?.filename||"").startsWith("Email body • "))? `<button type="button" data-action="approve-ai-proposal" data-id="${escapeHtml(proposal.id)}">${isControlledHistoricalReport(proposal)?"Approve report archive":"Approve"}</button>`:""}
              <button class="secondary-button danger-button" type="button" data-action="reject-ai-proposal" data-id="${escapeHtml(proposal.id)}">Dismiss</button>
              ${!isControlledHistoricalReport(proposal)?`<button class="secondary-button" type="button" data-action="edit-ai-proposal-source" data-investment-id="${escapeHtml(proposal.investmentId)}">Edit live record first</button>`:""}
            </div>`
          : ""
      }
    </section>
  `;
}

function renderResearchLibrary(investments) {
  const latestDecks = investments.filter((investment) => investment.deckSummary).slice(0, 6);
  const latestNotes = investments.filter((investment) => investment.notes).slice(0, 6);
  const latestDocuments = investments
    .filter((investment) => Array.isArray(investment.documents) && investment.documents.length)
    .slice(0, 6);
  const latestDecisions = investments
    .filter((investment) => investment.decisionType || investment.decisionSummary)
    .slice(0, 6);

  researchDeckFeed.innerHTML = latestDecks.length
    ? latestDecks
        .map(
          (investment) => `
            <article class="timeline-card timeline-card-compact">
              <p class="dashboard-label">${escapeHtml(investment.company)} • ${escapeHtml(formatDisplayDate(investment.createdAt))}</p>
              <p class="highlight-value">${escapeHtml(summarizeText(investment.deckSummary, ""))}</p>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No deck summaries yet.</p>';

  researchNotesFeed.innerHTML = latestNotes.length
    ? latestNotes
        .map(
          (investment) => `
            <article class="timeline-card timeline-card-compact">
              <p class="dashboard-label">${escapeHtml(investment.company)} • ${escapeHtml(normalizeStatusName(investment.status) || "Update")}</p>
              <p class="highlight-value">${escapeHtml(summarizeText(investment.notes, "No notes"))}</p>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No note entries yet.</p>';

  researchDocumentsFeed.innerHTML = latestDocuments.length
    ? latestDocuments
        .map(
          (investment) => `
            <article class="timeline-card timeline-card-compact">
              <p class="dashboard-label">${escapeHtml(investment.company)}</p>
              <div class="document-pill-row">${investment.documents
                .map(
                  (document) =>
                    `<a class="document-pill" href="${escapeHtml(document.url)}" target="_blank" rel="noreferrer">${escapeHtml(document.name)}</a>`
                )
                .join("")}</div>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No uploaded documents yet.</p>';

  researchDecisionFeed.innerHTML = latestDecisions.length
    ? latestDecisions
        .map(
          (investment) => `
            <article class="timeline-card timeline-card-compact">
              <p class="dashboard-label">${escapeHtml(investment.company)} • ${escapeHtml(
                formatDiagnosticDateTime(investment.decisionDate || investment.createdAt)
              )}</p>
              <p class="highlight-value">${escapeHtml(investment.decisionType || "Decision not set")}</p>
              <p class="update-meta">${escapeHtml(investment.decisionSummary || "No decision summary.")}</p>
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No decisions recorded yet.</p>';
}

function renderReconciliation() {
  dirtyReconciliationRows = new Set();
  if (reconciliationMessage && !savingAllReconciliation) {
    reconciliationMessage.textContent = canEditWorkspace()
      ? "No unsaved reconciliation changes."
      : "Review the rollup by entity.";
  }
  if (saveAllReconciliationButton) {
    saveAllReconciliationButton.disabled = true;
  }

  const companySummaries = getCompanyCollections(allInvestments);
  const entities = Array.from(
    new Set(
      configuredEntities
        .concat(companySummaries.map((company) => normalizeEntityName(company.latest.entity)).filter(Boolean))
        .map(normalizeEntityName)
    )
  ).filter(Boolean);

  if (!entities.length) {
    reconciliationList.innerHTML =
      '<p class="update-meta">No entity data is available yet.</p>';
    return;
  }

  const statusOptions = CANONICAL_STATUSES;
  const entityOptions = Array.from(
    new Set(configuredEntities.concat(allInvestments.map((investment) => normalizeEntityName(investment.entity)).filter(Boolean)))
  )
    .map(normalizeEntityName)
    .filter(Boolean)
    .sort((left, right) => left.localeCompare(right));

  reconciliationList.innerHTML = entities
    .map((entity) => {
      const entityRows = buildEntityRows(allInvestments, entity)
        .sort((left, right) =>
          String(left.latest.company || "").localeCompare(String(right.latest.company || ""), undefined, {
            sensitivity: "base"
          })
        );
      const entityPerformance = buildEntityRowTotals(entityRows);

      return `
        <section class="reconciliation-card">
          <div class="panel-header">
            <div>
              <h3>${escapeHtml(entity)}</h3>
              <p class="section-copy">${entityRows.length} investment${entityRows.length === 1 ? "" : "s"} included in this entity total.</p>
            </div>
          </div>
          <table class="reconciliation-table">
            <thead>
              <tr>
                <th>Company</th>
                <th>Entity</th>
                <th>Stage</th>
                <th>Status</th>
                <th>Owner</th>
                <th>Reported amount</th>
                <th>Included committed</th>
                <th>Called capital</th>
                <th>Official NAV</th>
                <th>Internal NAV</th>
                <th>Valuation date</th>
                <th>Next step reminder</th>
                ${canEditWorkspace() ? "<th>Edit</th>" : ""}
              </tr>
            </thead>
            <tbody>
              ${entityRows.length
                ? entityRows
                    .map(
                      ({ latest, performance, includedReportedAmount, includeReportedAmount }) => `
                        <tr data-reconciliation-row-id="${escapeHtml(latest.id)}">
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="text" value="${escapeHtml(
                                    latest.company || ""
                                  )}" data-edit-input="true" data-field="company" data-id="${escapeHtml(latest.id)}" aria-label="Company name for ${escapeHtml(latest.company)}" />
                                  <button class="link-button company-link" type="button" data-company="${escapeHtml(latest.company)}" data-entity="${escapeHtml(latest.entity || "")}">Open</button>`
                                : `<button class="link-button company-link" type="button" data-company="${escapeHtml(latest.company)}" data-entity="${escapeHtml(latest.entity || "")}">
                                    ${escapeHtml(latest.company)}
                                  </button>`
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<select class="reconciliation-amount-input" data-edit-input="true" data-field="entity" data-id="${escapeHtml(latest.id)}" aria-label="Entity for ${escapeHtml(latest.company)}">
                                    ${entityOptions
                                      .map(
                                        (entityOption) =>
                                          `<option value="${escapeHtml(entityOption)}" ${
                                            normalizeEntityName(entityOption) === normalizeEntityName(latest.entity || "")
                                              ? "selected"
                                              : ""
                                          }>${escapeHtml(entityOption)}</option>`
                                      )
                                      .join("")}
                                  </select>`
                                : escapeHtml(normalizeEntityName(latest.entity) || "Not set")
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="text" value="${escapeHtml(
                                    latest.stage || ""
                                  )}" data-edit-input="true" data-field="stage" data-id="${escapeHtml(latest.id)}" aria-label="Stage for ${escapeHtml(latest.company)}" />`
                                : escapeHtml(latest.stage || "Not set")
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<select class="reconciliation-amount-input" data-edit-input="true" data-field="status" data-id="${escapeHtml(latest.id)}" aria-label="Status for ${escapeHtml(latest.company)}">
                                    ${[""].concat(statusOptions)
                                      .map(
                                        (status) =>
                                          `<option value="${escapeHtml(status)}" ${
                                            statusEquals(status, latest.status || "") ? "selected" : ""
                                          }>${escapeHtml(status || "Select status")}</option>`
                                      )
                                      .join("")}
                                  </select>`
                                : escapeHtml(normalizeStatusName(latest.status) || "Not set")
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="text" value="${escapeHtml(
                                    latest.owner || ""
                                  )}" data-edit-input="true" data-field="owner" data-id="${escapeHtml(latest.id)}" aria-label="Owner for ${escapeHtml(latest.company)}" />`
                                : escapeHtml(latest.owner || "Not set")
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="text" inputmode="decimal" value="${escapeHtml(
                                    normalizeMoneyString(latest.amount || "")
                                  )}" data-edit-input="true" data-money-input="true" data-field="reportedAmount" data-id="${escapeHtml(latest.id)}" aria-label="Reported amount for ${escapeHtml(latest.company)}" />`
                                : escapeHtml(formatMoney(toNumber(latest.amount)))
                            }
                          </td>
                          <td>
                            <span class="dashboard-label">${escapeHtml(formatMoney(includedReportedAmount))}</span>
                            ${
                              includeReportedAmount
                                ? ""
                                : '<p class="update-meta">Excluded from committed total</p>'
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="text" inputmode="decimal" value="${escapeHtml(
                                    normalizeMoneyString(performance.investedCapital)
                                  )}" data-edit-input="true" data-money-input="true" data-field="investedCapital" data-id="${escapeHtml(latest.id)}" aria-label="Called capital for ${escapeHtml(latest.company)}" />`
                                : escapeHtml(formatMoney(performance.investedCapital))
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="text" inputmode="decimal" value="${escapeHtml(
                                    normalizeMoneyString(performance.officialValue)
                                  )}" data-edit-input="true" data-money-input="true" data-field="officialValue" data-id="${escapeHtml(latest.id)}" aria-label="Official NAV for ${escapeHtml(latest.company)}" />`
                                : escapeHtml(formatMoney(performance.officialValue))
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="text" inputmode="decimal" value="${escapeHtml(
                                    normalizeMoneyString(performance.internalValue)
                                  )}" data-edit-input="true" data-money-input="true" data-field="internalValue" data-id="${escapeHtml(latest.id)}" aria-label="Internal NAV for ${escapeHtml(latest.company)}" />`
                                : escapeHtml(formatMoney(performance.internalValue))
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="date" value="${escapeHtml(
                                    latest.valuationDate || ""
                                  )}" data-edit-input="true" data-field="valuationDate" data-id="${escapeHtml(latest.id)}" aria-label="Valuation date for ${escapeHtml(latest.company)}" />`
                                : escapeHtml(formatDisplayDateOrText(latest.valuationDate || ""))
                            }
                          </td>
                          <td>
                            ${
                              canEditWorkspace()
                                ? `<input class="reconciliation-amount-input" type="date" value="${escapeHtml(
                                    latest.nextStepDueDate || ""
                                  )}" data-edit-input="true" data-field="nextStepDueDate" data-id="${escapeHtml(latest.id)}" aria-label="Next step reminder date for ${escapeHtml(latest.company)}" />`
                                : escapeHtml(formatDisplayDateOrText(latest.nextStepDueDate || ""))
                            }
                          </td>
                          ${
                            canEditWorkspace()
                              ? `<td><button class="secondary-button card-action-button" type="button" data-action="save-reconciliation-amount" data-id="${escapeHtml(
                                  latest.id
                                )}">Save row</button></td>`
                              : ""
                          }
                        </tr>
                      `
                    )
                    .join("")
                : `<tr><td colspan="${canEditWorkspace() ? "13" : "12"}" class="update-meta">No investments are assigned to this entity.</td></tr>`}
            </tbody>
            <tfoot>
              <tr>
                <td colspan="5">Subtotal</td>
                <td></td>
                <td>${escapeHtml(formatMoney(entityPerformance.reportedAmount))}</td>
                <td>${escapeHtml(formatMoney(entityPerformance.investedCapital))}</td>
                <td>${escapeHtml(formatMoney(entityPerformance.officialValue))}</td>
                <td>${escapeHtml(formatMoney(entityPerformance.internalValue))}</td>
                <td></td>
                <td></td>
                ${canEditWorkspace() ? "<td></td>" : ""}
              </tr>
            </tfoot>
          </table>
        </section>
      `;
    })
    .join("");
}

function renderPublicStocks() {
  if (!publicStockSummary || !publicStockList) {
    return;
  }

  const stocks = getPublicStockRows(allInvestments).filter(isPublicStockRow);
  renderPublicStockFilterOptions(stocks);
  const filteredStocks = getFilteredPublicStockRows(stocks);
  const savedFilteredStocks = filteredStocks.filter((investment) => !investment.isWatchlistOnly);
  const totalMarketValue = savedFilteredStocks.reduce(
    (sum, investment) => sum + getStockMetrics(investment).marketValue,
    0
  );
  const totalCostBasis = savedFilteredStocks.reduce(
    (sum, investment) => sum + getStockMetrics(investment).totalCostBasis,
    0
  );
  const totalGainLoss = totalMarketValue - totalCostBasis;
  const totalGainLossPercent = totalCostBasis > 0 ? totalGainLoss / totalCostBasis : null;

  publicStockSummary.innerHTML = [
    { label: "Public equity market value", value: formatMoney(totalMarketValue) },
    { label: "Total cost basis", value: formatMoney(totalCostBasis) },
    { label: "Total unrealized gain/loss", value: formatSignedMoney(totalGainLoss) },
    { label: "Total unrealized gain/loss %", value: formatStockPercent(totalGainLossPercent) },
    { label: "Public equity positions", value: String(savedFilteredStocks.length) }
  ]
    .map(
      (card) => `
        <article class="dashboard-card ${card.label.includes("gain/loss") ? getStockPerformanceClass(totalGainLoss) : ""}">
          <p class="dashboard-label">${escapeHtml(card.label)}</p>
          <p class="dashboard-value">${escapeHtml(card.value)}</p>
        </article>
      `
    )
    .join("");

  if (publicStockSearchFilter && publicStockSearchFilter.value !== publicStockFilters.search) {
    publicStockSearchFilter.value = publicStockFilters.search;
  }

  publicStockList.innerHTML = filteredStocks.length
    ? filteredStocks
        .map((investment) => {
          const metrics = getStockMetrics(investment);
          const gainLossLabel = metrics.hasCostBasis
            ? formatSignedMoney(metrics.gainLoss)
            : "N/A";
          const gainLossPercentLabel = metrics.hasCostBasis
            ? formatStockPercent(metrics.gainLossPercent)
            : "N/A";
          return `
            <article class="update-card public-stock-card">
              <div class="update-head">
                ${
                  investment.isWatchlistOnly
                    ? `<h3>${escapeHtml(investment.company)}</h3>`
                    : `<button class="link-button company-link" type="button" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">
                        ${escapeHtml(investment.company)}
                      </button>`
                }
                <span class="status-chip">${escapeHtml(getStockTickerLabel(investment))}</span>
              </div>
              <p class="update-meta">
                ${escapeHtml(investment.entity || "Entity not specified")} • ${escapeHtml(investment.assetType || "Stock")} • ${escapeHtml(normalizeStatusName(investment.status) || "Status not set")}
              </p>
              <div class="stock-metric-grid">
                <div class="entity-metric-box">
                  <p class="dashboard-label">Shares</p>
                  <p class="highlight-value">${metrics.shares ? escapeHtml(metrics.shares.toLocaleString()) : "Not set"}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Average cost / share</p>
                  <p class="highlight-value">${metrics.costPerShare ? escapeHtml(formatMoney(metrics.costPerShare)) : "Not set"}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Total cost basis</p>
                  <p class="highlight-value">${metrics.totalCostBasis ? escapeHtml(formatMoney(metrics.totalCostBasis)) : "Not set"}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Current price</p>
                  <p class="highlight-value">${metrics.currentPrice ? escapeHtml(formatMoney(metrics.currentPrice)) : "Not set"}</p>
                  <p class="update-meta">${escapeHtml(investment.marketPriceDate || "No price date")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Market value</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.marketValue))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Unrealized gain/loss $</p>
                  <p class="highlight-value ${escapeHtml(getStockPerformanceClass(metrics.hasCostBasis ? metrics.gainLoss : null))}">${escapeHtml(gainLossLabel)}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Unrealized gain/loss %</p>
                  <p class="highlight-value ${escapeHtml(getStockPerformanceClass(metrics.gainLossPercent))}">${escapeHtml(gainLossPercentLabel)}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Price as of</p>
                  <p class="highlight-value">${escapeHtml(investment.marketPriceDate || "Not set")}</p>
                </div>
              </div>
              <p class="update-notes">${escapeHtml(investment.notes || "No notes provided.")}</p>
              <div class="card-actions">
                ${
                  investment.isWatchlistOnly
                    ? `<button class="secondary-button card-action-button" type="button" data-action="add-stock" data-ticker="${escapeHtml(investment.ticker)}">Add position</button>`
                    : `<button class="secondary-button card-action-button" type="button" data-action="view-company" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">View company</button>
                      <button class="secondary-button card-action-button" type="button" data-action="edit" data-id="${escapeHtml(investment.id)}">Edit</button>`
                }
              </div>
            </article>
          `;
        })
        .join("")
    : '<p class="update-meta">No public stock positions match those filters.</p>';
}

function renderCashFilterOptions(cashRows) {
  const assignOptions = (element, placeholder, values, selectedValue) => {
    if (!element) {
      return "";
    }
    element.innerHTML = [`<option value="">${placeholder}</option>`]
      .concat(values.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`))
      .join("");
    element.value = values.includes(selectedValue) ? selectedValue : "";
    return element.value;
  };

  const entities = Array.from(
    new Set(
      configuredEntities
        .concat(cashRows.map((investment) => normalizeEntityName(investment.entity)).filter(Boolean))
        .map(normalizeEntityName)
    )
  ).sort((left, right) => left.localeCompare(right));
  const institutions = Array.from(
    new Set(cashRows.map(getCashInstitution).filter(Boolean))
  ).sort((left, right) => left.localeCompare(right));

  cashFilters.entity = assignOptions(cashEntityFilter, "All entities", entities, cashFilters.entity);
  cashFilters.institution = assignOptions(
    cashInstitutionFilter,
    "All institutions",
    institutions,
    cashFilters.institution
  );
}

function getFilteredCashRows(cashRows) {
  return cashRows.filter((investment) => {
    const matchesEntity =
      !cashFilters.entity ||
      normalizeEntityName(investment.entity) === normalizeEntityName(cashFilters.entity);
    const matchesInstitution =
      !cashFilters.institution ||
      getCashInstitution(investment) === cashFilters.institution;
    return matchesEntity && matchesInstitution;
  });
}

function renderCash() {
  if (!cashSummary || !cashList) {
    return;
  }

  const cashRows = getCashRows(allInvestments);
  renderCashFilterOptions(cashRows);
  const filteredCashRows = getFilteredCashRows(cashRows);
  const totalBalance = filteredCashRows.reduce((sum, investment) => sum + getCashBalance(investment), 0);
  const entityCount = new Set(filteredCashRows.map((investment) => normalizeEntityName(investment.entity)).filter(Boolean)).size;
  const latestBalanceDate = filteredCashRows
    .map((investment) => investment.valuationDate)
    .filter(Boolean)
    .sort((left, right) => parseDateValue(right, new Date(0)) - parseDateValue(left, new Date(0)))[0] || "N/A";

  cashSummary.innerHTML = [
    { label: "Total cash balance", value: formatMoney(totalBalance) },
    { label: "Cash accounts", value: String(filteredCashRows.length) },
    { label: "Entities with cash", value: String(entityCount) },
    { label: "Latest balance date", value: latestBalanceDate }
  ]
    .map(
      (item) => `
        <article class="dashboard-card">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="dashboard-value">${escapeHtml(item.value)}</p>
        </article>
      `
    )
    .join("");

  cashList.innerHTML = filteredCashRows.length
    ? filteredCashRows
        .map(
          (investment) => `
            <article class="update-card cash-account-card">
              <div class="update-head">
                <button class="link-button company-link" type="button" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">
                  ${escapeHtml(investment.company || "Unnamed cash account")}
                </button>
                <span class="status-chip">${escapeHtml(getCashAccountType(investment))}</span>
              </div>
              <p class="update-meta">
                ${escapeHtml(getCashInstitution(investment) || "Institution not set")} • ${escapeHtml(normalizeEntityName(investment.entity) || "Entity not specified")} • ${escapeHtml(investment.currency || "USD")}
              </p>
              <div class="stock-metric-grid">
                <div class="entity-metric-box">
                  <p class="dashboard-label">Current balance</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(getCashBalance(investment)))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Balance date</p>
                  <p class="highlight-value">${escapeHtml(investment.valuationDate || "Not set")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Institution</p>
                  <p class="highlight-value">${escapeHtml(getCashInstitution(investment) || "Not set")}</p>
                </div>
              </div>
              <p class="update-notes">${escapeHtml(investment.notes || "No notes provided.")}</p>
              ${
                canEditWorkspace()
                  ? `<div class="card-actions">
                      <button class="secondary-button card-action-button" type="button" data-action="edit" data-id="${escapeHtml(investment.id)}">Edit</button>
                    </div>`
                  : ""
              }
            </article>
          `
        )
        .join("")
    : '<p class="update-meta">No cash accounts match those filters.</p>';
}

function renderFixedIncomeFilterOptions(bondRows) {
  const assignOptions = (element, placeholder, values, selectedValue) => {
    if (!element) {
      return "";
    }
    element.innerHTML = [`<option value="">${placeholder}</option>`]
      .concat(values.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`))
      .join("");
    element.value = values.includes(selectedValue) ? selectedValue : "";
    return element.value;
  };

  const entities = Array.from(
    new Set(
      configuredEntities
        .concat(bondRows.map((investment) => normalizeEntityName(investment.entity)).filter(Boolean))
        .map(normalizeEntityName)
    )
  ).sort((left, right) => left.localeCompare(right));
  const types = Array.from(new Set(bondRows.map(getBondType).filter(Boolean))).sort((left, right) =>
    left.localeCompare(right)
  );
  const maturityYears = Array.from(new Set(bondRows.map(getBondMaturityYear).filter(Boolean))).sort();

  fixedIncomeFilters.entity = assignOptions(
    fixedIncomeEntityFilter,
    "All entities",
    entities,
    fixedIncomeFilters.entity
  );
  fixedIncomeFilters.type = assignOptions(
    fixedIncomeTypeFilter,
    "All bond types",
    types,
    fixedIncomeFilters.type
  );
  fixedIncomeFilters.maturityYear = assignOptions(
    fixedIncomeMaturityFilter,
    "All maturities",
    maturityYears,
    fixedIncomeFilters.maturityYear
  );
}

function getFilteredFixedIncomeRows(bondRows) {
  const search = String(fixedIncomeFilters.search || "").trim().toLowerCase();
  return bondRows.filter((investment) => {
    const matchesEntity =
      !fixedIncomeFilters.entity ||
      normalizeEntityName(investment.entity) === normalizeEntityName(fixedIncomeFilters.entity);
    const matchesType = !fixedIncomeFilters.type || getBondType(investment) === fixedIncomeFilters.type;
    const matchesMaturity =
      !fixedIncomeFilters.maturityYear ||
      getBondMaturityYear(investment) === fixedIncomeFilters.maturityYear;
    const matchesSearch =
      !search ||
      getBondIssuer(investment).toLowerCase().includes(search) ||
      String(investment.bondCusip || "").toLowerCase().includes(search) ||
      getBondDescription(investment).toLowerCase().includes(search);
    return matchesEntity && matchesType && matchesMaturity && matchesSearch;
  });
}

function renderFixedIncome() {
  if (!fixedIncomeSummary || !fixedIncomeList || !fixedIncomeLadder) {
    return;
  }

  const bondRows = getBondRows(allInvestments);
  renderFixedIncomeFilterOptions(bondRows);
  if (fixedIncomeSearchFilter && fixedIncomeSearchFilter.value !== fixedIncomeFilters.search) {
    fixedIncomeSearchFilter.value = fixedIncomeFilters.search;
  }

  const filteredRows = getFilteredFixedIncomeRows(bondRows);
  const summary = buildFixedIncomeSummary(filteredRows);
  const ladderRows = buildMaturityLadder(filteredRows);

  fixedIncomeSummary.innerHTML = [
    { label: "Fixed income market value", value: formatMoney(summary.marketValue) },
    { label: "Total par value", value: formatMoney(summary.parValue) },
    { label: "Annual coupon income", value: formatMoney(summary.annualCouponIncome) },
    { label: "Weighted average coupon", value: formatPercent(summary.weightedCoupon) },
    { label: "Weighted average YTM", value: formatPercent(summary.weightedYtm) },
    { label: "Bond positions", value: String(summary.positions.length) },
    { label: "Next maturity date", value: summary.nextMaturity || "N/A" }
  ]
    .map(
      (item) => `
        <article class="dashboard-card">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="dashboard-value">${escapeHtml(item.value)}</p>
        </article>
      `
    )
    .join("");

  fixedIncomeLadder.innerHTML = ladderRows.length
    ? `
      <section class="fixed-income-ladder-card">
        <div class="update-head">
          <h3>Maturity ladder</h3>
          <span class="status-chip">Par value</span>
        </div>
        <div class="maturity-ladder-list">
          ${ladderRows
            .map(
              ([year, parValue]) => `
                <div class="maturity-ladder-row">
                  <span>${escapeHtml(year)}</span>
                  <strong>${escapeHtml(formatMoney(parValue))}</strong>
                </div>
              `
            )
            .join("")}
        </div>
      </section>
    `
    : '<p class="update-meta">No maturity dates are available for the selected bonds.</p>';

  fixedIncomeList.innerHTML = filteredRows.length
    ? filteredRows
        .map((investment) => {
          const metrics = getBondMetrics(investment);
          return `
            <article class="update-card fixed-income-card">
              <div class="update-head">
                <button class="link-button company-link" type="button" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">
                  ${escapeHtml(getBondIssuer(investment) || "Unnamed issuer")}
                </button>
                <span class="status-chip">${escapeHtml(getBondType(investment))}</span>
              </div>
              <p class="update-meta">
                ${escapeHtml(getBondDescription(investment) || "Description not set")} • ${escapeHtml(investment.bondCusip || "CUSIP not set")} • ${escapeHtml(normalizeEntityName(investment.entity) || "Entity not specified")}
              </p>
              <div class="stock-metric-grid">
                <div class="entity-metric-box">
                  <p class="dashboard-label">Par value</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.parValue))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Market value</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.marketValue))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Coupon</p>
                  <p class="highlight-value">${escapeHtml(formatPercent(metrics.couponRate))}</p>
                  <p class="update-meta">${escapeHtml(investment.bondCouponFrequency || "Frequency not set")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Annual coupon income</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.annualCouponIncome))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Maturity</p>
                  <p class="highlight-value">${escapeHtml(investment.bondMaturityDate || "Not set")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Call date</p>
                  <p class="highlight-value">${escapeHtml(investment.bondCallDate || "N/A")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Current price</p>
                  <p class="highlight-value">${metrics.currentPrice ? escapeHtml(metrics.currentPrice.toLocaleString()) : "Not set"}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Yield to maturity</p>
                  <p class="highlight-value">${escapeHtml(formatPercent(metrics.ytm))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Yield to call</p>
                  <p class="highlight-value">${escapeHtml(formatPercent(metrics.ytc))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Credit rating</p>
                  <p class="highlight-value">${escapeHtml(investment.bondCreditRating || "Not set")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Insurer</p>
                  <p class="highlight-value">${escapeHtml(investment.bondInsurer || "N/A")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Tax status</p>
                  <p class="highlight-value">${escapeHtml(investment.bondTaxStatus || "Not set")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Price as of</p>
                  <p class="highlight-value">${escapeHtml(investment.bondMarketPriceDate || "Not set")}</p>
                </div>
              </div>
              <p class="update-notes">${escapeHtml(investment.notes || "No notes provided.")}</p>
              ${
                canEditWorkspace()
                  ? `<div class="card-actions">
                      <button class="secondary-button card-action-button" type="button" data-action="edit" data-id="${escapeHtml(investment.id)}">Edit</button>
                    </div>`
                  : ""
              }
            </article>
          `;
        })
        .join("")
    : '<p class="update-meta">No fixed income positions match those filters.</p>';
}

function renderRealEstateFilterOptions(realEstateRows) {
  const assignOptions = (element, placeholder, values, selectedValue) => {
    if (!element) {
      return "";
    }
    element.innerHTML = [`<option value="">${placeholder}</option>`]
      .concat(values.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`))
      .join("");
    element.value = values.includes(selectedValue) ? selectedValue : "";
    return element.value;
  };

  const entities = Array.from(
    new Set(
      configuredEntities
        .concat(realEstateRows.map((investment) => normalizeEntityName(investment.entity)).filter(Boolean))
        .map(normalizeEntityName)
    )
  ).sort((left, right) => left.localeCompare(right));
  const types = Array.from(new Set(realEstateRows.map(getRealEstatePropertyType).filter(Boolean))).sort(
    (left, right) => left.localeCompare(right)
  );

  realEstateFilters.entity = assignOptions(
    realEstateEntityFilter,
    "All entities",
    entities,
    realEstateFilters.entity
  );
  realEstateFilters.type = assignOptions(
    realEstateTypeFilter,
    "All property types",
    types,
    realEstateFilters.type
  );
}

function getFilteredRealEstateRows(realEstateRows) {
  const search = String(realEstateFilters.search || "").trim().toLowerCase();
  return realEstateRows.filter((investment) => {
    const matchesEntity =
      !realEstateFilters.entity ||
      normalizeEntityName(investment.entity) === normalizeEntityName(realEstateFilters.entity);
    const matchesType =
      !realEstateFilters.type || getRealEstatePropertyType(investment) === realEstateFilters.type;
    const matchesSearch =
      !search ||
      getRealEstatePropertyName(investment).toLowerCase().includes(search) ||
      getRealEstateAddress(investment).toLowerCase().includes(search);
    return matchesEntity && matchesType && matchesSearch;
  });
}

function renderRealEstate() {
  if (!realEstateSummary || !realEstateList) {
    return;
  }

  const realEstateRows = getRealEstateRows(allInvestments);
  renderRealEstateFilterOptions(realEstateRows);
  if (realEstateSearchFilter && realEstateSearchFilter.value !== realEstateFilters.search) {
    realEstateSearchFilter.value = realEstateFilters.search;
  }

  const filteredRows = getFilteredRealEstateRows(realEstateRows);
  const summary = buildRealEstateSummary(filteredRows);

  realEstateSummary.innerHTML = [
    { label: "Total appraised value", value: formatMoney(summary.appraisedValue) },
    { label: "Total debt", value: formatMoney(summary.debt) },
    { label: "Total net equity", value: formatMoney(summary.netEquity) },
    { label: "Annual NOI", value: formatMoney(summary.noi) },
    { label: "Weighted average cap rate", value: formatPercent(summary.weightedCapRate) },
    { label: "Weighted average LTV", value: formatPercent(summary.weightedLtv) },
    { label: "Properties", value: String(summary.positions.length) },
    { label: "Latest appraisal date", value: summary.latestAppraisalDate || "N/A" }
  ]
    .map(
      (item) => `
        <article class="dashboard-card">
          <p class="dashboard-label">${escapeHtml(item.label)}</p>
          <p class="dashboard-value">${escapeHtml(item.value)}</p>
        </article>
      `
    )
    .join("");

  realEstateList.innerHTML = filteredRows.length
    ? filteredRows
        .map((investment) => {
          const metrics = getRealEstateMetrics(investment);
          const address = getRealEstateAddress(investment);
          const sizeParts = [
            investment.realEstateSquareFootage ? `${investment.realEstateSquareFootage} sf` : "",
            investment.realEstateAcreage ? `${investment.realEstateAcreage} acres` : "",
            investment.realEstateUnits ? `${investment.realEstateUnits} units` : ""
          ].filter(Boolean);
          return `
            <article class="update-card real-estate-card">
              <div class="update-head">
                <button class="link-button company-link" type="button" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">
                  ${escapeHtml(getRealEstatePropertyName(investment) || "Unnamed property")}
                </button>
                <span class="status-chip">${escapeHtml(getRealEstatePropertyType(investment))}</span>
              </div>
              <p class="update-meta">
                ${escapeHtml(address || "Address not set")} • ${escapeHtml(normalizeEntityName(investment.entity) || "Entity not specified")}
              </p>
              <div class="stock-metric-grid">
                <div class="entity-metric-box">
                  <p class="dashboard-label">Gross appraised value</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.appraisedValue))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Appraisal date</p>
                  <p class="highlight-value">${escapeHtml(investment.realEstateAppraisalDate || investment.valuationDate || "Not set")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Ownership %</p>
                  <p class="highlight-value">${escapeHtml(formatPercent(metrics.ownershipRate))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Entity share gross</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.entityValue))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Entity share debt</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.entityDebt))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Net equity</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.netEquity))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Debt</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.debt))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">LTV</p>
                  <p class="highlight-value">${escapeHtml(formatPercent(metrics.ltv))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">NOI</p>
                  <p class="highlight-value">${escapeHtml(formatMoney(metrics.noi))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Cap rate</p>
                  <p class="highlight-value">${escapeHtml(formatPercent(metrics.capRate))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">NOI margin</p>
                  <p class="highlight-value">${escapeHtml(formatPercent(metrics.noiMargin))}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Occupancy</p>
                  <p class="highlight-value">${escapeHtml(investment.realEstateOccupancy ? `${investment.realEstateOccupancy}%` : "N/A")}</p>
                </div>
                <div class="entity-metric-box">
                  <p class="dashboard-label">Size</p>
                  <p class="highlight-value">${escapeHtml(sizeParts.join(" / ") || "Not set")}</p>
                </div>
              </div>
              ${
                metrics.hasInternalValueOverride
                  ? `<p class="update-meta">Internal value override: ${escapeHtml(formatMoney(metrics.internalValueOverride))}${investment.realEstateInternalValueDate ? ` as of ${escapeHtml(investment.realEstateInternalValueDate)}` : ""}</p>`
                  : ""
              }
              <p class="update-notes">${escapeHtml(investment.notes || "No notes provided.")}</p>
              <div class="card-actions">
                <button class="secondary-button card-action-button" type="button" data-action="view" data-company="${escapeHtml(investment.company)}" data-entity="${escapeHtml(investment.entity || "")}">View Property</button>
                ${
                  canEditWorkspace()
                    ? `
                      <button class="secondary-button card-action-button" type="button" data-action="edit" data-id="${escapeHtml(investment.id)}">Edit</button>
                    `
                    : ""
                }
              </div>
            </article>
          `;
        })
        .join("")
    : '<p class="update-meta">No real estate positions match those filters.</p>';
}

async function refreshPublicStockPrices(options = {}) {
  if (!refreshPublicStockPricesButton) {
    return;
  }

  const automatic = Boolean(options.automatic);
  const force = Boolean(options.force);
  const positions = getFilteredPublicStockRows(getPublicStockRows(allInvestments).filter(isPublicStockRow)).filter(
    (investment) =>
      !investment.isWatchlistOnly &&
      isPublicStockInvestment(investment) &&
      investment.id &&
      investment.ticker &&
      (force || !publicStockQuoteRequestKeys.has(getPublicStockQuoteRequestKey(investment)))
  );
  const positionGroups = groupPublicStockPositionsByTicker(positions);
  const tickerGroups = Array.from(positionGroups.entries());
  if (!tickerGroups.length) {
    if (!automatic && publicStockPriceMessage) {
      publicStockPriceMessage.textContent = "No saved public stock positions with tickers are visible.";
    }
    return;
  }

  if (automaticPublicStockRefreshInFlight && automatic) {
    return;
  }
  automaticPublicStockRefreshInFlight = automatic;
  if (!automatic) {
    refreshPublicStockPricesButton.disabled = true;
    refreshPublicStockPricesButton.textContent = "Refreshing...";
  }
  if (publicStockPriceMessage) {
    publicStockPriceMessage.textContent = automatic
      ? `Refreshing latest public stock prices...`
      : `Refreshing ${tickerGroups.length} ticker${tickerGroups.length === 1 ? "" : "s"} across ${positions.length} position${positions.length === 1 ? "" : "s"}...`;
  }

  const updated = [];
  const checked = [];
  const failed = [];
  try {
    for (let groupIndex = 0; groupIndex < tickerGroups.length; groupIndex += 1) {
      const [ticker, tickerPositions] = tickerGroups[groupIndex];
      publicStockQuoteRequestKeys.add(ticker);
      if (groupIndex > 0) {
        await waitForPublicStockQuoteSlot();
      }
      try {
        const quote = await fetchJson(`/api/stock-quote?ticker=${encodeURIComponent(ticker)}`);
        let tickerUpdated = 0;
        tickerPositions.forEach((investment) => {
          if (publicStockValuationNeedsPatch(investment, quote)) {
            tickerUpdated += 1;
          }
        });
        if (!tickerUpdated) {
          checked.push(`${quote.symbol || ticker}${quote.priceDate ? ` (${quote.priceDate})` : ""}`);
          continue;
        }

        for (const investment of tickerPositions) {
          if (!publicStockValuationNeedsPatch(investment, quote)) {
            continue;
          }
          await fetchJson(`/api/investments/${investment.id}`, {
            method: "PATCH",
            headers: {
              "Content-Type": "application/json"
            },
            body: JSON.stringify(getQuotePatchPayload(investment, quote))
          });
        }
        updated.push(
          `${quote.symbol || ticker}${quote.priceDate ? ` (${quote.priceDate})` : ""} for ${tickerUpdated} position${tickerUpdated === 1 ? "" : "s"}`
        );
      } catch (error) {
        if (error.status === 401) {
          setSignedInState(null);
          throw error;
        }
        failed.push(`${ticker}: Price update temporarily unavailable — previous price retained`);
      }
    }

    if (updated.length) {
      await loadUpdates();
    } else {
      renderPublicStocks();
    }
    if (publicStockPriceMessage) {
      const successMessage = updated.length
        ? `Updated ${updated.length} position${updated.length === 1 ? "" : "s"}: ${updated.join(", ")}.`
        : checked.length
          ? `Prices already current for ${checked.length} position${checked.length === 1 ? "" : "s"}: ${checked.join(", ")}.`
          : "No prices were updated.";
      publicStockPriceMessage.textContent = failed.length
        ? `${successMessage} ${failed.length} quote warning${failed.length === 1 ? "" : "s"}: ${failed.join("; ")}. Last saved prices were kept.`
        : successMessage;
    }
  } finally {
    automaticPublicStockRefreshInFlight = false;
    if (!automatic) {
      refreshPublicStockPricesButton.disabled = false;
      refreshPublicStockPricesButton.textContent = "Refresh prices";
    }
  }
}

function renderAll() {
  companyPerformanceMap = buildCompanyPerformanceMap(allInvestments);
  entityPerformanceMap = buildEntityPerformanceMap(allInvestments);
  renderRoleState();
  renderCompanySuggestions();
  renderAiAnalysisInvestmentOptions();
  renderFilterOptions();
  const filteredInvestments = filterInvestments(allInvestments);
  renderDashboard(allInvestments);
  renderDataQuality();
  renderPublicStocks();
  renderFixedIncome();
  renderRealEstate();
  renderCash();
  renderResearchLibrary(allInvestments);
  renderUpdates(filteredInvestments);
  renderTasks();
  renderAiUpdateInbox();
  renderReconciliation();
  renderXirrAudit();
  renderCompanyPanel();
  renderEntityDetail();
}

function renderDataLoadError(message) {
  const text = message || "Investment data could not be loaded. Refresh or sign in again.";
  const errorCard = `
    <article class="dashboard-card quality-alert-card quality-alert-high">
      <p class="dashboard-label">Investment data did not load</p>
      <p class="update-meta">${escapeHtml(text)}</p>
    </article>
  `;

  if (dashboardCards) {
    dashboardCards.innerHTML = errorCard;
  }
  if (entityPerformanceCards) {
    entityPerformanceCards.innerHTML = errorCard;
  }
  if (updatesList) {
    updatesList.innerHTML = `<p class="update-meta">${escapeHtml(text)}</p>`;
  }
}

function renderDataLoadingState() {
  const loadingCard = `
    <article class="dashboard-card">
      <p class="dashboard-label">Loading</p>
      <p class="update-meta">Loading investment data...</p>
    </article>
  `;

  if (dashboardCards) {
    dashboardCards.innerHTML = loadingCard;
  }
  if (entityPerformanceCards) {
    entityPerformanceCards.innerHTML = loadingCard;
  }
}

async function loadConfig() {
  const config = await fetchJson("/api/config");
  setSignedInState(config.user || null);
  dismissedDataAlerts = normalizeDismissedAlertMap(config.dismissedDataAlerts);

  emailStatus.textContent = config.emailConfigured
    ? "Email sending is configured"
    : "Email sending is not configured yet";

  recipientStatus.textContent = config.defaultRecipients.length
    ? `Default team emails: ${config.defaultRecipients.join(", ")}`
    : "No default team emails set";
  digestStatus = {
    lastDigestSentAt: config.lastDigestSentAt || "",
    nextDigestDueAt: config.nextDigestDueAt || "",
    openReminderCount: Number(config.openReminderCount || 0)
  };
  if (digestStatus.lastDigestSentAt) {
    recipientStatus.textContent += ` • Last digest sent ${formatDisplayDate(digestStatus.lastDigestSentAt)}`;
  }
  configuredEntities = Array.isArray(config.entities) ? config.entities : [];
  aiEmailIntakeConfig = config.aiEmailIntake && typeof config.aiEmailIntake === "object"
      ? {
        enabled: Boolean(config.aiEmailIntake.enabled),
        configured: Boolean(config.aiEmailIntake.configured),
        mailboxUser: String(config.aiEmailIntake.mailboxUser || "").trim(),
        folderName: String(config.aiEmailIntake.folderName || "").trim(),
        maxMessagesPerRun: Number(config.aiEmailIntake.maxMessagesPerRun) || 0,
        automaticMonitoring: config.aiEmailIntake.automaticMonitoring,
        allowedSendersConfigured: Boolean(config.aiEmailIntake.allowedSendersConfigured),
        allowedDomainsConfigured: Boolean(config.aiEmailIntake.allowedDomainsConfigured),
        houseDomains: Array.isArray(config.aiEmailIntake.houseDomains) ? config.aiEmailIntake.houseDomains : []
      }
    : {
        enabled: false,
        configured: false,
        mailboxUser: "",
        folderName: "",
        maxMessagesPerRun: 0,
        houseDomains: []
      };
  renderConfiguredEntitySelects();

  loginCopy.textContent =
    config.authMode === "individual"
      ? `Use your email and your personal workspace password to sign in. ${config.teamUserCount} team login${config.teamUserCount === 1 ? "" : "s"} configured. TEAM_USERS roles: master-editor, editor, or dashboard-viewer.`
      : "Use your email and the shared workspace password to unlock updates.";

  if (!config.aiConfigured) {
    deckMessage.textContent =
      "Add OPENAI_API_KEY in Render to turn on deck summarization.";
  }

  if (!config.familyOfficeWorkbookAvailable) {
    importWorkbookMessage.textContent =
      "The family office workbook template is not on the server yet.";
  }

  if (!config.authConfigured) {
    loginMessage.textContent =
      "The server still needs SESSION_SECRET plus TEAM_PASSWORD or TEAM_USERS in Render.";
  }

  roleNotice.textContent = config.canEdit
    ? `Role: ${config.user && config.user.roleLabel ? config.user.roleLabel : getRoleLabel(config.user && config.user.role)}.`
    : "Your account is view-only. You can review investments, research, and tasks, but editing is disabled.";

  if (investmentsLoaded || !currentUser) {
    renderAll();
  } else if (currentUser) {
    renderDataLoadingState();
  }
}

async function dismissDataQualityAlert(alertKey) {
  const normalizedKey = String(alertKey || "").trim();
  if (!normalizedKey) {
    return;
  }

  try {
    const result = await fetchJson("/api/data-alerts/dismiss", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ alertKey: normalizedKey })
    });
    dismissedDataAlerts = normalizeDismissedAlertMap(
      (result && result.dismissedDataAlerts) || {
        ...dismissedDataAlerts,
        [normalizedKey]: result.dismissedUntil
      }
    );
    renderDataQuality();
    renderDashboard(allInvestments);
  } catch (error) {
    reconciliationMessage.textContent =
      error.message || "Could not dismiss the data alert right now.";
  }
}

async function loadTasks() {
  const scope = bvTaskScopeKey();
  try {
    const data = await fetchJson("/api/tasks");
    if (!scope || bvTaskScopeKey() !== scope) return;
    allTasks = Array.isArray(data.tasks) ? data.tasks : [];
    bvTasksLoadedFor = Array.isArray(data.tasks) ? scope : "";
    if (investmentsLoaded) renderAll();
  } catch (error) {
    if (!scope || bvTaskScopeKey() !== scope) return;
    bvTasksLoadedFor = "";
    renderBvFollowUp();
    renderBvDailyBrief();
    if (error.status === 401) {
      setSignedInState(null);
      tasksList.innerHTML = "";
      return;
    }
    if (error.status === 403 && isDashboardViewer()) {
      allTasks = [];
      if (investmentsLoaded) renderAll();
      return;
    }
    taskMessage.textContent = error.message || "Tasks could not load.";
  }
}

async function loadAiUpdateProposals() {
  const requestEmail = bvTaskScopeKey();
  try {
    const data = await fetchJson("/api/ai-update-proposals");
    if (!requestEmail || bvTaskScopeKey() !== requestEmail) return;
    allAiUpdateProposals = Array.isArray(data.proposals) ? data.proposals : [];
    bvBriefLoadedFor = Array.isArray(data.proposals) ? requestEmail : "";
    const safety = getAiUpdateSafety();
    aiUpdateProposalCounts = safety.normalizeAiUpdateProposalCounts
      ? safety.normalizeAiUpdateProposalCounts(data)
      : {
          pending: Number((data.counts && data.counts.pending) || 0),
          approved: Number((data.counts && data.counts.approved) || 0),
          rejected: Number((data.counts && data.counts.rejected) || 0),
          superseded: Number((data.counts && data.counts.superseded) || 0)
        };
    if (
      selectedAiUpdateProposalId &&
      !allAiUpdateProposals.some((proposal) => proposal.id === selectedAiUpdateProposalId)
    ) {
      selectedAiUpdateProposalId = "";
    }
    renderAiUpdateInbox();
    void monitorManualIntake();
  } catch (error) {
    if (bvTaskScopeKey() !== requestEmail) return;
    bvBriefLoadedFor = "";
    renderBvDailyBrief();
    if (error.status === 401) {
      setSignedInState(null);
      allAiUpdateProposals = [];
      renderAiUpdateInbox();
      return;
    }

    if (error.status === 403 && isDashboardViewer()) {
      allAiUpdateProposals = [];
      renderAiUpdateInbox();
      return;
    }

    if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = error.message || "AI Update Inbox could not load.";
    }
  }
}

function renderDigestPreview(digest) {
  if (!digest) {
    digestPreview.classList.add("hidden");
    digestPreview.innerHTML = "";
    return;
  }

  const changedInvestments = Array.isArray(digest.changedInvestments)
    ? digest.changedInvestments
    : [];
  const changedByEntity = Array.isArray(digest.changedByEntity) ? digest.changedByEntity : [];
  const overdueTasks = Array.isArray(digest.overdueTasks) ? digest.overdueTasks : [];
  const upcomingTasks = Array.isArray(digest.upcomingTasks) ? digest.upcomingTasks : [];
  const dataAlerts = buildDataQualityAlerts(allInvestments);

  digestPreview.classList.remove("hidden");
  digestPreview.innerHTML = `
    <div class="digest-preview-grid">
      <div>
        <p class="dashboard-label">Window ${escapeHtml(formatDisplayDate(digest.windowStart))} to ${escapeHtml(formatDisplayDate(digest.generatedAt))}</p>
        <p class="highlight-value">${escapeHtml(digest.subject)}</p>
        <p class="update-meta">Biweekly briefing for the family office team, with portfolio changes, reminder pressure, and data hygiene checks in one place.</p>
      </div>

      <div class="digest-preview-summary">
        ${[
          { label: "Changed investments", value: digest.counts.changedInvestments },
          { label: "Open reminders", value: digest.counts.openNextStepTasks },
          { label: "Overdue reminders", value: digest.counts.overdueTasks },
          { label: "Upcoming reminders", value: digest.counts.upcomingTasks || 0 },
          { label: "Data alerts", value: dataAlerts.length }
        ]
          .map(
            (item) => `
              <article class="digest-preview-kpi">
                <p class="dashboard-label">${escapeHtml(item.label)}</p>
                <p class="dashboard-value">${escapeHtml(String(item.value))}</p>
              </article>
            `
          )
          .join("")}
      </div>

      <section class="digest-preview-section">
        <div>
          <p class="dashboard-label">Activity by entity</p>
          <p class="update-meta">A quick scan of where the latest motion happened.</p>
        </div>
        ${
          changedByEntity.length
            ? `<div class="digest-preview-list">${changedByEntity
                .map(
                  (group) => `
                    <article class="digest-preview-item">
                      <p class="highlight-value">${escapeHtml(group.entity)}</p>
                      <p class="update-meta">${escapeHtml(String(group.count))} update${group.count === 1 ? "" : "s"} • ${escapeHtml(
                        group.companies.slice(0, 4).join(", ") || "No companies listed"
                      )}${group.companies.length > 4 ? "..." : ""}</p>
                    </article>
                  `
                )
                .join("")}</div>`
            : '<div class="digest-preview-empty">No entity activity landed in this digest window.</div>'
        }
      </section>

      <div class="digest-preview-columns">
        <section class="digest-preview-section">
          <div>
            <p class="dashboard-label">Portfolio changes</p>
            <p class="update-meta">Recent investment records that were added or materially updated.</p>
          </div>
          ${
            changedInvestments.length
              ? `<div class="digest-preview-list">${changedInvestments
                  .slice(0, 8)
                  .map(
                    (investment) => `
                      <article class="digest-preview-item">
                        <p class="highlight-value">${escapeHtml(investment.company || "Unnamed investment")}</p>
                        <p class="update-meta">${escapeHtml(normalizeEntityName(investment.entity) || "No entity")} • ${escapeHtml(
                          normalizeStatusName(investment.status) || "Not set"
                        )} • ${escapeHtml(formatAmount(investment))}</p>
                        <p class="update-meta">Next step: ${escapeHtml(investment.nextStep || "None recorded")}</p>
                      </article>
                    `
                  )
                  .join("")}</div>`
              : '<div class="digest-preview-empty">No investment updates were entered in this period.</div>'
          }
        </section>

        <section class="digest-preview-section">
          <div>
            <p class="dashboard-label">Reminder pressure</p>
            <p class="update-meta">Items that need attention now, plus what is coming due soon.</p>
          </div>
          ${
            overdueTasks.length
              ? `<div class="digest-preview-list">${overdueTasks
                  .slice(0, 6)
                  .map(
                    (task) => `
                      <article class="digest-preview-item">
                        <p class="highlight-value">${escapeHtml(task.company || "General")}</p>
                        <p class="update-meta">${escapeHtml(task.title)} • overdue since ${escapeHtml(task.dueDate || "no due date")}</p>
                      </article>
                    `
                  )
                  .join("")}</div>`
              : '<div class="digest-preview-empty">No overdue next-step reminders.</div>'
          }
          ${
            upcomingTasks.length
              ? `<div class="digest-preview-list">${upcomingTasks
                  .slice(0, 6)
                  .map(
                    (task) => `
                      <article class="digest-preview-item">
                        <p class="highlight-value">${escapeHtml(task.company || "General")}</p>
                        <p class="update-meta">${escapeHtml(task.title)} • due ${escapeHtml(task.dueDate || "not set")}</p>
                      </article>
                    `
                  )
                  .join("")}</div>`
              : '<div class="digest-preview-empty">No upcoming reminders due in the next two weeks.</div>'
          }
        </section>
      </div>

      <section class="digest-preview-section">
        <div>
          <p class="dashboard-label">Email body preview</p>
          <p class="update-meta">The exact text that will go out if you send the digest now.</p>
        </div>
        <pre class="digest-preview-text">${escapeHtml(digest.text)}</pre>
      </section>
    </div>
  `;
}

function readFileAsBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = String(reader.result || "");
      const [, base64 = ""] = result.split(",");
      resolve(base64);
    };
    reader.onerror = () => reject(new Error("Could not read the selected file."));
    reader.readAsDataURL(file);
  });
}

async function uploadSupportingDocuments(files) {
  if (!files || !files.length) {
    return;
  }

  documentMessage.textContent = `Uploading ${files.length} document${files.length === 1 ? "" : "s"}...`;
  const uploaded = [];

  for (const file of Array.from(files)) {
    const fileData = await readFileAsBase64(file);
    const result = await fetchJson("/api/upload-document", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        filename: file.name,
        fileData
      })
    });
    uploaded.push(result.document);
  }

  uploadedDocuments = uploadedDocuments.concat(uploaded);
  renderUploadedDocuments();
  documentMessage.textContent = `Uploaded ${uploaded.length} document${uploaded.length === 1 ? "" : "s"}.`;
}

async function uploadCompanyDocuments(files) {
  if (!selectedCompany || !files || !files.length) {
    return;
  }

  const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
  const entity = (companyRecord && companyRecord.profile && companyRecord.profile.entity) || "";
  companyDocumentMessage.textContent = `Uploading ${files.length} investment file${files.length === 1 ? "" : "s"}...`;

  for (const file of Array.from(files)) {
    const fileData = await readFileAsBase64(file);
    await fetchJson("/api/company-documents", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        company: selectedCompany,
        entity,
        filename: file.name,
        fileData
      })
    });
  }

  companyDocumentMessage.textContent = `Uploaded ${files.length} investment file${files.length === 1 ? "" : "s"}.`;
  await loadUpdates();
}

async function deleteCompanyDocumentById(documentId) {
  if (!window.confirm("Delete this investment file?")) {
    return;
  }

  companyDocumentMessage.textContent = "Deleting investment file...";

  try {
    await fetchJson(`/api/company-documents/${documentId}`, { method: "DELETE" });
    companyDocumentMessage.textContent = "Investment file deleted.";
    await loadUpdates();
  } catch (error) {
    companyDocumentMessage.textContent = error.message;
  }
}

addListener(deckFile, "change", () => {
  updateDeckFileLabel(selectedDeckFile());
});

["dragenter", "dragover"].forEach((eventName) => {
  addListener(deckDropZone, eventName, (event) => {
    event.preventDefault();
    deckDropZone.classList.add("deck-drop-zone-active");
  });
});

["dragleave", "drop"].forEach((eventName) => {
  addListener(deckDropZone, eventName, (event) => {
    event.preventDefault();
    deckDropZone.classList.remove("deck-drop-zone-active");
  });
});

addListener(deckDropZone, "drop", (event) => {
  const files = event.dataTransfer && event.dataTransfer.files;
  if (!files || !files.length) {
    return;
  }

  const transferredFile = files[0];
  const transfer = new DataTransfer();
  transfer.items.add(transferredFile);
  deckFile.files = transfer.files;
  updateDeckFileLabel(transferredFile);
});

["dragenter", "dragover"].forEach((eventName) => {
  addListener(documentDropZone, eventName, (event) => {
    event.preventDefault();
    documentDropZone.classList.add("deck-drop-zone-active");
  });
});

["dragleave", "drop"].forEach((eventName) => {
  addListener(documentDropZone, eventName, (event) => {
    event.preventDefault();
    documentDropZone.classList.remove("deck-drop-zone-active");
  });
});

addListener(documentDropZone, "drop", async (event) => {
  const files = event.dataTransfer && event.dataTransfer.files;
  if (!files || !files.length) {
    return;
  }

  try {
    await uploadSupportingDocuments(files);
  } catch (error) {
    documentMessage.textContent = error.message;
  }
});

addListener(documentFile, "change", async () => {
  const files = documentFile.files;
  if (!files || !files.length) {
    return;
  }

  try {
    await uploadSupportingDocuments(files);
    documentFile.value = "";
  } catch (error) {
    documentMessage.textContent = error.message;
  }
});

["dragenter", "dragover"].forEach((eventName) => {
  addListener(companyDocumentDropZone, eventName, (event) => {
    event.preventDefault();
    companyDocumentDropZone.classList.add("deck-drop-zone-active");
  });
});

["dragleave", "drop"].forEach((eventName) => {
  addListener(companyDocumentDropZone, eventName, (event) => {
    event.preventDefault();
    companyDocumentDropZone.classList.remove("deck-drop-zone-active");
  });
});

addListener(companyDocumentDropZone, "drop", async (event) => {
  const files = event.dataTransfer && event.dataTransfer.files;
  if (!files || !files.length) {
    return;
  }

  try {
    await uploadCompanyDocuments(files);
  } catch (error) {
    companyDocumentMessage.textContent = error.message;
  }
});

addListener(companyDocumentFile, "change", async () => {
  const files = companyDocumentFile.files;
  if (!files || !files.length) {
    return;
  }

  try {
    await uploadCompanyDocuments(files);
    companyDocumentFile.value = "";
  } catch (error) {
    companyDocumentMessage.textContent = error.message;
  }
});

["dragenter", "dragover"].forEach((eventName) => {
  addListener(reportUpdateFileDropZone, eventName, (event) => {
    event.preventDefault();
    reportUpdateFileDropZone.classList.add("deck-drop-zone-active");
  });
});

["dragleave", "drop"].forEach((eventName) => {
  addListener(reportUpdateFileDropZone, eventName, (event) => {
    event.preventDefault();
    reportUpdateFileDropZone.classList.remove("deck-drop-zone-active");
  });
});

addListener(reportUpdateFileDropZone, "drop", async (event) => {
  const files = event.dataTransfer && event.dataTransfer.files;
  const file = files && files[0] ? files[0] : null;
  await summarizeReportUpdateFile(file);
});

addListener(reportUpdateFileInput, "change", async () => {
  const file = reportUpdateFileInput.files && reportUpdateFileInput.files[0]
    ? reportUpdateFileInput.files[0]
    : null;
  await summarizeReportUpdateFile(file);
  if (reportUpdateFileInput) {
    reportUpdateFileInput.value = "";
  }
});

addListener(menuToggleButton, "click", () => {
  if (!workspaceMenu) {
    return;
  }

  workspaceMenu.classList.toggle("hidden");
});

addListener(workspaceMenu, "click", (event) => {
  const target = event.target.closest("[data-view]");
  if (!target) {
    return;
  }

  resetEntityCardFilterForMenuView(target.dataset.view);
  showWorkspaceView(target.dataset.view);
  window.scrollTo({ top: 0, behavior: "smooth" });
  workspaceMenu.classList.add("hidden");
});

async function loadUpdates() {
  const requestEmail = bvTaskScopeKey();
  try {
    const data = await fetchJson("/api/investments");
    if (bvTaskScopeKey() !== requestEmail) return;
    allInvestments = Array.isArray(data.investments) ? data.investments : [];
    allCompanies = data.companies || [];
    setSignedInState(data.user || currentUser);
    bvCoverageLoadedFor = Array.isArray(data.investments) && Array.isArray(data.companies) ? bvTaskScopeKey() : "";
    investmentsLoaded = true;
    investmentsLoadError = "";
    renderAll();
    maybeAutoRefreshPublicStockPrices();
  } catch (error) {
    if (bvTaskScopeKey() !== requestEmail) return;
    bvCoverageLoadedFor = "";
    renderBvPortfolioCoverage();
    renderBvPublicStockReporting();
    renderBvFollowUp();
    renderBvDailyBrief();
    if (error.status === 401) {
      setSignedInState(null);
      investmentsLoaded = false;
      investmentsLoadError = "";
      updatesList.innerHTML = "";
      return;
    }

    investmentsLoaded = false;
    investmentsLoadError = error.message || "Investment data could not be loaded.";
    renderDataLoadError(investmentsLoadError);
  }
}

addListener(loginForm, "submit", async (event) => {
  event.preventDefault();
  if (loginMessage) {
    loginMessage.textContent = "Signing in...";
  }
  if (loginButton) {
    loginButton.disabled = true;
  }

  const formData = new FormData(loginForm);
  const payload = {
    email: formData.get("email"),
    password: formData.get("password")
  };

  try {
    const result = await fetchJson("/api/session", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify(payload)
    });

    setSignedInState(result.user);
    loginForm.reset();
    if (loginMessage) {
      loginMessage.textContent = "Signed in. Your workspace is ready.";
    }
    await loadConfig();
    await loadUpdates();
    if (investmentsLoaded) {
      await loadTasks();
      await loadAiUpdateProposals();
    }
  } catch (error) {
    if (loginMessage) {
      loginMessage.textContent = error.message;
    }
  } finally {
    if (loginButton) {
      loginButton.disabled = false;
    }
  }
});

addListener(taskForm, "submit", async (event) => {
  event.preventDefault();
  taskMessage.textContent = "Saving task...";
  saveTaskButton.disabled = true;

  const formData = new FormData(taskForm);
  const payload = {
    title: formData.get("title"),
    company: formData.get("company"),
    entity: formData.get("entity"),
    dueDate: formData.get("dueDate"),
    priority: formData.get("priority"),
    category: formData.get("category"),
    assignee: formData.get("assignee"),
    status: formData.get("status"),
    description: formData.get("description")
  };

  try {
    const editingId = editingTaskId.value;
    await fetchJson(editingId ? `/api/tasks/${editingId}` : "/api/tasks", {
      method: editingId ? "PATCH" : "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify(payload)
    });

    taskMessage.textContent = editingId ? "Task updated." : "Task saved.";
    resetTaskForm();
    await loadTasks();
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      taskMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    taskMessage.textContent = error.message;
  } finally {
    saveTaskButton.disabled = false;
  }
});

addListener(logoutButton, "click", async () => {
  logoutButton.disabled = true;

  try {
    await fetchJson("/api/session", { method: "DELETE" });
    setSignedInState(null);
    updatesList.innerHTML = "";
    formMessage.textContent = "";
    loginMessage.textContent = "Signed out.";
  } catch (error) {
    loginMessage.textContent = error.message;
  } finally {
    logoutButton.disabled = false;
  }
});

addListener(summarizeDeckButton, "click", async () => {
  const selectedFile = selectedDeckFile();
  if (!selectedFile) {
    deckMessage.textContent = "Choose a PDF deck first.";
    return;
  }

  if (!selectedFile.name.toLowerCase().endsWith(".pdf")) {
    deckMessage.textContent = "Please choose a PDF file.";
    return;
  }

  summarizeDeckButton.disabled = true;
  deckMessage.textContent = "Reading deck and generating summary...";

  try {
    const fileData = await readFileAsBase64(selectedFile);
    const companyValue = form.elements.company.value;
    const stageValue = form.elements.stage.value;
    const result = await fetchJson("/api/summarize-deck", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        filename: selectedFile.name,
        fileData,
        company: companyValue,
        stage: stageValue
      })
    });

    deckSummaryField.value = result.summary;
    deckMessage.textContent = "Deck summary added to the deck summary section.";
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      deckMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    deckMessage.textContent = error.message;
  } finally {
    summarizeDeckButton.disabled = false;
  }
});

addListener(summarizeEmailButton, "click", async () => {
  const emailText = emailSummaryInput.value.trim();
  if (!emailText) {
    emailMessage.textContent = "Paste an email or thread first.";
    return;
  }

  summarizeEmailButton.disabled = true;
  emailMessage.textContent = "Summarizing email into notes...";

  try {
    const companyValue = form.elements.company.value;
    const stageValue = form.elements.stage.value;
    const result = await fetchJson("/api/summarize-email", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        emailText,
        company: companyValue,
        stage: stageValue
      })
    });

    notesField.value = result.summary;
    emailMessage.textContent = "Email summary added to notes.";
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      emailMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    emailMessage.textContent = error.message;
  } finally {
    summarizeEmailButton.disabled = false;
  }
});

if (openAiAnalystButton) {
  openAiAnalystButton.addEventListener("click", () => {
    openAiAnalystForSelectedCompany();
  });
}

if (aiAnalystWidgetToggleButton) {
  aiAnalystWidgetToggleButton.addEventListener("click", () => {
    const shouldOpen = aiAnalystSection ? aiAnalystSection.classList.contains("hidden") : true;
    setAiAnalystWidgetOpen(shouldOpen, { focusInput: shouldOpen });
  });
}

if (aiAnalystWidgetMinimizeButton) {
  aiAnalystWidgetMinimizeButton.addEventListener("click", () => {
    setAiAnalystWidgetMinimized(!aiAnalystWidgetMinimized);
  });
}

if (aiAnalystWidgetCloseButton) {
  aiAnalystWidgetCloseButton.addEventListener("click", () => {
    setAiAnalystWidgetOpen(false);
  });
}

if (aiAnalystSection) {
  aiAnalystSection.addEventListener("click", (event) => {
    const templateButton = event.target.closest("[data-analyst-template]");
    if (!templateButton) {
      return;
    }

    applyAiAnalystTemplate(templateButton.dataset.analystTemplate || "");
  });
}

if (askAiAnalystButton) {
  askAiAnalystButton.addEventListener("click", async () => {
    const question = String((aiAnalystPromptField && aiAnalystPromptField.value) || "").trim();
    const company = String((aiAnalystCompanyField && aiAnalystCompanyField.value) || "").trim();
    const entity = normalizeEntityName(
      String((aiAnalystEntityField && aiAnalystEntityField.value) || "").trim()
    );

    if (!question) {
      if (aiAnalystMessage) {
        aiAnalystMessage.textContent = "Ask the AI Analyst a question first.";
      }
      if (aiAnalystPromptField) {
        aiAnalystPromptField.focus();
      }
      return;
    }

    askAiAnalystButton.disabled = true;
    clearAiAnalystState(false);
    if (aiAnalystMessage) {
      aiAnalystMessage.textContent = "Analyzing portfolio context...";
    }

    try {
      const result = await fetchJson("/api/ai-agent", {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          question,
          company,
          entity
        })
      });

      renderAiAnalystResponse(result);
      if (aiAnalystMessage) {
        aiAnalystMessage.textContent = "AI Analyst response ready.";
      }
    } catch (error) {
      if (error.status === 401) {
        setSignedInState(null);
        if (aiAnalystMessage) {
          aiAnalystMessage.textContent = "Your session expired. Please sign in again.";
        }
        return;
      }

      if (aiAnalystMessage) {
        aiAnalystMessage.textContent = error.message;
      }
    } finally {
      askAiAnalystButton.disabled = false;
    }
  });
}

if (clearAiAnalystButton) {
  clearAiAnalystButton.addEventListener("click", () => {
    clearAiAnalystState(true);
  });
}

if (useAiAnalystInSummaryButton) {
  useAiAnalystInSummaryButton.addEventListener("click", () => {
    if (!latestAiAnalystResult) {
      return;
    }

    investmentSummaryAiNotes = {
      company: latestAiAnalystResult.company || selectedCompany,
      entity: normalizeEntityName(latestAiAnalystResult.entity || selectedCompanyEntity),
      answer: latestAiAnalystResult.answer || ""
    };

    if (investmentSummaryAiNotes.company) {
      selectedCompany = investmentSummaryAiNotes.company;
    }
    selectedCompanyEntity = investmentSummaryAiNotes.entity || "";
    renderCompanyPanel();
    showWorkspaceView("portfolio");
    openInvestmentSummary();

    if (aiAnalystMessage) {
      aiAnalystMessage.textContent = "AI Analyst notes added to the investment summary.";
    }
  });
}

addListener(form, "submit", async (event) => {
  event.preventDefault();
  formMessage.textContent = "Saving your update...";
  submitButton.disabled = true;

  syncCashFormFields();
  syncBondFormFields();
  syncRealEstateFormFields();
  const formData = new FormData(form);
  const recipients = String(formData.get("recipients") || "")
    .split(",")
    .map((email) => email.trim())
    .filter(Boolean);

  const payload = applyAssetValuationSync({
    company: formData.get("company"),
    entity: formData.get("entity"),
    assetType: formData.get("assetType"),
    ticker: formData.get("ticker"),
    exchange: formData.get("exchange"),
    shareCount: formData.get("shareCount"),
    costBasisPerShare: formData.get("costBasisPerShare"),
    marketPrice: formData.get("marketPrice"),
    marketPriceDate: formData.get("marketPriceDate"),
    bondIssuer: formData.get("bondIssuer"),
    bondDescription: formData.get("bondDescription"),
    bondType: formData.get("bondType"),
    bondCusip: formData.get("bondCusip"),
    bondEntityOwner: formData.get("bondEntityOwner"),
    bondParValue: formData.get("bondParValue"),
    bondPurchasePrice: formData.get("bondPurchasePrice"),
    bondPurchaseDate: formData.get("bondPurchaseDate"),
    bondCostBasis: formData.get("bondCostBasis"),
    bondCouponRate: formData.get("bondCouponRate"),
    bondCouponFrequency: formData.get("bondCouponFrequency"),
    bondMaturityDate: formData.get("bondMaturityDate"),
    bondCallDate: formData.get("bondCallDate"),
    bondCallPrice: formData.get("bondCallPrice"),
    bondCurrentPrice: formData.get("bondCurrentPrice"),
    bondMarketPriceDate: formData.get("bondMarketPriceDate"),
    bondMarketValue: formData.get("bondMarketValue"),
    bondYieldToMaturity: formData.get("bondYieldToMaturity"),
    bondYieldToCall: formData.get("bondYieldToCall"),
    bondCurrentYield: formData.get("bondCurrentYield"),
    bondCreditRating: formData.get("bondCreditRating"),
    bondInsurer: formData.get("bondInsurer"),
    bondTaxStatus: formData.get("bondTaxStatus"),
    bondAccruedInterest: formData.get("bondAccruedInterest"),
    realEstatePropertyName: formData.get("realEstatePropertyName"),
    realEstateAddress: formData.get("realEstateAddress"),
    realEstateCity: formData.get("realEstateCity"),
    realEstateState: formData.get("realEstateState"),
    realEstateZip: formData.get("realEstateZip"),
    realEstateEntityOwner: formData.get("realEstateEntityOwner"),
    realEstatePropertyType: formData.get("realEstatePropertyType"),
    realEstateOwnershipPercent: formData.get("realEstateOwnershipPercent"),
    realEstateOwnershipNotes: formData.get("realEstateOwnershipNotes"),
    realEstateAcquisitionDate: formData.get("realEstateAcquisitionDate"),
    realEstatePurchasePrice: formData.get("realEstatePurchasePrice"),
    realEstateCostBasis: formData.get("realEstateCostBasis"),
    realEstateAppraisedValue: formData.get("realEstateAppraisedValue"),
    realEstateAppraisalDate: formData.get("realEstateAppraisalDate"),
    realEstateAppraiser: formData.get("realEstateAppraiser"),
    realEstateAppraisalDocument: formData.get("realEstateAppraisalDocument"),
    realEstateInternalValueOverride: formData.get("realEstateInternalValueOverride"),
    realEstateInternalValueDate: formData.get("realEstateInternalValueDate"),
    realEstateDebt: formData.get("realEstateDebt"),
    realEstateLoanLender: formData.get("realEstateLoanLender"),
    realEstateDebtInterestRate: formData.get("realEstateDebtInterestRate"),
    realEstateDebtMaturityDate: formData.get("realEstateDebtMaturityDate"),
    realEstateDebtService: formData.get("realEstateDebtService"),
    realEstateLoanNotes: formData.get("realEstateLoanNotes"),
    realEstateNoi: formData.get("realEstateNoi"),
    realEstateRevenue: formData.get("realEstateRevenue"),
    realEstateCapRate: formData.get("realEstateCapRate"),
    realEstateOccupancy: formData.get("realEstateOccupancy"),
    realEstateSquareFootage: formData.get("realEstateSquareFootage"),
    realEstateAcreage: formData.get("realEstateAcreage"),
    realEstateUnits: formData.get("realEstateUnits"),
    realEstatePropertyTaxes: formData.get("realEstatePropertyTaxes"),
    realEstateInsurance: formData.get("realEstateInsurance"),
    realEstateOtherExpenses: formData.get("realEstateOtherExpenses"),
    realEstateOperatingNotes: formData.get("realEstateOperatingNotes"),
    amount: formData.get("amount"),
    currency: formData.get("currency"),
    stage: formData.get("stage"),
    status: formData.get("status"),
    owner: formData.get("owner"),
    nextStep: formData.get("nextStep"),
    nextStepDueDate: formData.get("nextStepDueDate"),
    contactName: formData.get("contactName"),
    contactPosition: formData.get("contactPosition"),
    contactEmail: formData.get("contactEmail"),
    contactPhone: formData.get("contactPhone"),
    reportingCadence: formData.get("reportingCadence"),
    updateRequestStatus: formData.get("updateRequestStatus"),
    recipients,
    notes: formData.get("notes"),
    deckSummary: formData.get("deckSummary"),
    investmentAliases: formData.get("investmentAliases"),
    capitalActivity: collectCapitalActivityRows(),
    valuationDate: formData.get("valuationDate"),
    officialValue: formData.get("officialValue"),
    internalValue: formData.get("internalValue"),
    exitValue: formData.get("exitValue"),
    ownershipPercent: formData.get("ownershipPercent"),
    entityOwnershipPercent: formData.get("entityOwnershipPercent"),
    ownershipNotes: formData.get("ownershipNotes"),
    followOnCapitalAmount: formData.get("followOnCapitalAmount"),
    followOnCapitalStatus: formData.get("followOnCapitalStatus"),
    followOnCapitalNotes: formData.get("followOnCapitalNotes"),
    documentLinks: formData.get("documentLinks"),
    documents: uploadedDocuments,
    decisionDate: formData.get("decisionDate"),
    decisionType: formData.get("decisionType"),
    decisionSummary: formData.get("decisionSummary")
  });

  try {
    const editingId = editingInvestmentId.value;
    const result = await fetchJson(editingId ? `/api/investments/${editingId}` : "/api/investments", {
      method: editingId ? "PATCH" : "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify(payload)
    });

    formMessage.textContent = editingId
      ? "Investment update saved."
      : result.email.sent
        ? "Update saved and email sent to your team."
        : "Update saved. Email is not configured yet, so the team email preview is available on the server.";

    resetFormToCreateMode();
    await loadUpdates();
    await loadConfig();
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      formMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    formMessage.textContent = error.message;
  } finally {
    submitButton.disabled = false;
  }
});

addListener(refreshButton, "click", () => {
  Promise.all([loadUpdates(), loadTasks()]).catch((error) => {
    formMessage.textContent = error.message;
  });
});

if (addReportUpdateButton) {
  addReportUpdateButton.addEventListener("click", () => {
    if (!selectedCompany) {
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Open an investment detail page first.";
      }
      return;
    }

    reportUpdateMessage.textContent = "";
    openReportUpdateComposer();
  });
}

if (cancelReportUpdateButton) {
  cancelReportUpdateButton.addEventListener("click", () => {
    resetReportUpdateComposer();
  });
}

if (closeReportUpdateInsightButton) {
  closeReportUpdateInsightButton.addEventListener("click", () => {
    closeReportInsightPanel();
  });
}

if (useReportInsightInSummaryButton) {
  useReportInsightInSummaryButton.addEventListener("click", () => {
    if (!latestReportInsight || !latestReportInsight.body) {
      return;
    }

    investmentSummaryAiNotes = {
      company: latestReportInsight.company || selectedCompany,
      entity: normalizeEntityName(latestReportInsight.entity || selectedCompanyEntity),
      answer: latestReportInsight.body
    };

    if (investmentSummaryAiNotes.company) {
      selectedCompany = investmentSummaryAiNotes.company;
    }
    selectedCompanyEntity = investmentSummaryAiNotes.entity || "";
    renderCompanyPanel();
    openInvestmentSummary();

    if (reportUpdateMessage) {
      reportUpdateMessage.textContent = "Lee-ready notes added to the investment summary.";
    }
  });
}

[reportUpdateTypeFilter, reportUpdatePeriodFilter].forEach((element) => {
  if (!element) {
    return;
  }

  element.addEventListener("change", () => {
    reportUpdateFilters = getReportUpdateFilters();
    renderReportUpdatesSection(findCompanyRecord(selectedCompany, selectedCompanyEntity));
  });
});

if (summarizeReportUpdateDraftButton) {
  summarizeReportUpdateDraftButton.addEventListener("click", async () => {
    const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
    const draft = collectReportUpdateFormData();
    if (!draft.title && !draft.originalNotes && !draft.keyWins && !draft.keyRisks && !draft.keyMetrics) {
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Add a title, pasted text, or key update details first.";
      }
      return;
    }

    summarizeReportUpdateDraftButton.disabled = true;

    try {
      const result = await runReportAnalystPrompt("single", [draft], companyRecord, {
        loadingMessage: "Summarizing draft update..."
      });
      if (reportUpdateAiSummaryField) {
        reportUpdateAiSummaryField.value = result.answer || "";
      }
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "AI summary added to the draft update.";
      }
    } catch (error) {
      if (error.status === 401) {
        setSignedInState(null);
        if (reportUpdateMessage) {
          reportUpdateMessage.textContent = "Your session expired. Please sign in again.";
        }
        return;
      }

      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = formatReportSummaryError(error);
      }
    } finally {
      summarizeReportUpdateDraftButton.disabled = false;
    }
  });
}

if (saveReportUpdateButton) {
  saveReportUpdateButton.addEventListener("click", async () => {
    const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
    const currentRows = companyRecord ? normalizeReportUpdateRows(companyRecord.reportUpdates) : [];
    const draft = collectReportUpdateFormData();
    if (!draft.date) {
      draft.date = getAiUpdateSafety().reportCalendarDate(new Date().toISOString());
    }

    if (!draft.title && !draft.originalNotes && !draft.aiSummary) {
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Add a title, notes, or AI summary before saving.";
      }
      return;
    }

    saveReportUpdateButton.disabled = true;

    try {
      await saveCompanyReportUpdates(
        [
          {
            ...draft,
            sourceUpdateId:
              (companyRecord && companyRecord.latest && companyRecord.latest.id) || ""
          },
          ...currentRows
        ],
        "Report update saved."
      );
      resetReportUpdateComposer();
      closeReportInsightPanel();
    } catch (error) {
      if (error.status === 401) {
        setSignedInState(null);
        if (reportUpdateMessage) {
          reportUpdateMessage.textContent = "Your session expired. Please sign in again.";
        }
        return;
      }

      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = formatReportSummaryError(error);
      }
    } finally {
      saveReportUpdateButton.disabled = false;
    }
  });
}

if (compareLatestReportUpdatesButton) {
  compareLatestReportUpdatesButton.addEventListener("click", async () => {
    const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
    const rows = companyRecord ? normalizeReportUpdateRows(companyRecord.reportUpdates) : [];
    if (rows.length < 2) {
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Add at least two updates before comparing changes.";
      }
      return;
    }

    compareLatestReportUpdatesButton.disabled = true;

    try {
      const result = await runReportAnalystPrompt("compare", rows.slice(0, 2), companyRecord, {
        loadingMessage: "Comparing the latest two updates..."
      });
      renderReportInsight("What changed since last update?", result.answer, result.company, result.entity);
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Comparison ready.";
      }
    } catch (error) {
      if (error.status === 401) {
        setSignedInState(null);
        if (reportUpdateMessage) {
          reportUpdateMessage.textContent = "Your session expired. Please sign in again.";
        }
        return;
      }

      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = formatReportSummaryError(error);
      }
    } finally {
      compareLatestReportUpdatesButton.disabled = false;
    }
  });
}

if (generateAllReportSummaryButton) {
  generateAllReportSummaryButton.addEventListener("click", async () => {
    const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
    const rows = companyRecord ? normalizeReportUpdateRows(companyRecord.reportUpdates) : [];
    if (!rows.length) {
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Add at least one update before generating a summary.";
      }
      return;
    }

    generateAllReportSummaryButton.disabled = true;

    try {
      const result = await runReportAnalystPrompt("lee-all", rows, companyRecord, {
        loadingMessage: "Generating Lee-ready summary across all updates..."
      });
      renderReportInsight(
        "Lee-ready summary across all updates",
        result.answer,
        result.company,
        result.entity
      );
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Lee-ready summary is ready.";
      }
    } catch (error) {
      if (error.status === 401) {
        setSignedInState(null);
        if (reportUpdateMessage) {
          reportUpdateMessage.textContent = "Your session expired. Please sign in again.";
        }
        return;
      }

      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = formatReportSummaryError(error);
      }
    } finally {
      generateAllReportSummaryButton.disabled = false;
    }
  });
}

if (generateInvestmentHistorySummaryButton) {
  generateInvestmentHistorySummaryButton.addEventListener("click", async () => {
    const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
    const rows = companyRecord ? normalizeReportUpdateRows(companyRecord.reportUpdates) : [];
    if (!rows.length) {
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent =
          "Add at least one update before generating an investment history summary.";
      }
      return;
    }

    generateInvestmentHistorySummaryButton.disabled = true;

    try {
      const result = await runReportAnalystPrompt("history-summary", rows, companyRecord, {
        loadingMessage: "Building investment history summary..."
      });
      renderReportInsight(
        "Investment history summary",
        result.answer,
        result.company,
        result.entity
      );
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Investment history summary is ready.";
      }
    } catch (error) {
      if (error.status === 401) {
        setSignedInState(null);
        if (reportUpdateMessage) {
          reportUpdateMessage.textContent = "Your session expired. Please sign in again.";
        }
        return;
      }

      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = formatReportSummaryError(error);
      }
    } finally {
      generateInvestmentHistorySummaryButton.disabled = false;
    }
  });
}

addListener(addCapitalActivityButton, "click", () => {
  const rows = collectCapitalActivityRows();
  rows.push({ date: "", type: "Investment Amount", amount: "", notes: "" });
  renderCapitalActivityRows(rows);
});

addListener(capitalActivityList, "click", (event) => {
  const target = event.target.closest("[data-action='remove-capital-activity']");
  if (!target) {
    return;
  }

  const index = Number(target.dataset.index);
  const rows = collectCapitalActivityRows().filter((_, rowIndex) => rowIndex !== index);
  renderCapitalActivityRows(rows);
});

addListener(capitalActivityList, "input", (event) => {
  const amountField = event.target.closest('[data-capital-field="amount"]');
  if (amountField) {
    updateStockValuePreview();
  }
});

addListener(capitalActivityList, "blur", (event) => {
  const amountField = event.target.closest('[data-capital-field="amount"]');
  if (amountField) {
    amountField.value = normalizeMoneyString(amountField.value);
  }
}, true);

addListener(capitalActivityList, "change", (event) => {
  const amountField = event.target.closest('[data-capital-field="amount"]');
  if (amountField) {
    amountField.value = normalizeMoneyString(amountField.value);
  }
});

attachFormattedInputHandlers();
applyFormInputFormatting();
updateStockDetailsVisibility();

["shareCount", "costBasisPerShare", "marketPrice", "marketPriceDate", "amount"].forEach((fieldName) => {
  if (form && form.elements && form.elements[fieldName]) {
    form.elements[fieldName].addEventListener("input", updateStockValuePreview);
    form.elements[fieldName].addEventListener("change", updateStockValuePreview);
  }
});

[cashAccountNameField, cashInstitutionField, cashAccountTypeField, cashBalanceField, cashBalanceDateField].forEach(
  (field) => {
    if (field) {
      field.addEventListener("input", syncCashFormFields);
      field.addEventListener("change", syncCashFormFields);
    }
  }
);

if (cashBalanceField) {
  cashBalanceField.addEventListener("blur", () => {
    cashBalanceField.value = normalizeMoneyString(cashBalanceField.value);
    syncCashFormFields();
  });
}

[
  bondIssuerField,
  bondDescriptionField,
  bondTypeField,
  bondEntityOwnerField,
  bondParValueField,
  bondPurchasePriceField,
  bondPurchaseDateField,
  bondCostBasisField,
  bondCouponRateField,
  bondCouponFrequencyField,
  bondMaturityDateField,
  bondCallDateField,
  bondCallPriceField,
  bondCurrentPriceField,
  bondMarketPriceDateField,
  bondYieldToMaturityField,
  bondYieldToCallField,
  bondCreditRatingField,
  bondInsurerField,
  bondTaxStatusField,
  bondAccruedInterestField
].forEach((field) => {
  if (field) {
    field.addEventListener("input", () => {
      syncBondFormFields();
      updateBondValuePreview();
    });
    field.addEventListener("change", () => {
      syncBondFormFields();
      updateBondValuePreview();
    });
  }
});

[
  bondParValueField,
  bondPurchasePriceField,
  bondCostBasisField,
  bondCallPriceField,
  bondCurrentPriceField,
  bondAccruedInterestField
].forEach((field) => {
  if (field) {
    field.addEventListener("blur", () => {
      field.value = normalizeMoneyString(field.value, moneyFieldDecimalPlaces[field.name] || 2);
      syncBondFormFields();
      updateBondValuePreview();
    });
  }
});

[
  realEstatePropertyNameField,
  realEstateAddressField,
  realEstateCityField,
  realEstateStateField,
  realEstateZipField,
  realEstateEntityOwnerField,
  realEstatePropertyTypeField,
  realEstateOwnershipPercentField,
  realEstateOwnershipNotesField,
  realEstateAcquisitionDateField,
  realEstatePurchasePriceField,
  realEstateCostBasisField,
  realEstateAppraisedValueField,
  realEstateAppraisalDateField,
  realEstateAppraiserField,
  realEstateAppraisalDocumentField,
  realEstateInternalValueOverrideField,
  realEstateInternalValueDateField,
  realEstateDebtField,
  realEstateLoanLenderField,
  realEstateDebtInterestRateField,
  realEstateDebtMaturityDateField,
  realEstateDebtServiceField,
  realEstateLoanNotesField,
  realEstateNoiField,
  realEstateRevenueField,
  realEstateOccupancyField,
  realEstateSquareFootageField,
  realEstateAcreageField,
  realEstateUnitsField,
  realEstatePropertyTaxesField,
  realEstateInsuranceField,
  realEstateOtherExpensesField,
  realEstateOperatingNotesField
].forEach((field) => {
  if (field) {
    field.addEventListener("input", () => {
      syncRealEstateFormFields();
      updateRealEstateValuePreview();
    });
    field.addEventListener("change", () => {
      syncRealEstateFormFields();
      updateRealEstateValuePreview();
    });
  }
});

[
  realEstatePurchasePriceField,
  realEstateCostBasisField,
  realEstateAppraisedValueField,
  realEstateInternalValueOverrideField,
  realEstateDebtField,
  realEstateDebtServiceField,
  realEstateNoiField,
  realEstateRevenueField,
  realEstateSquareFootageField,
  realEstateAcreageField,
  realEstatePropertyTaxesField,
  realEstateInsuranceField,
  realEstateOtherExpensesField
].forEach((field) => {
  if (field) {
    field.addEventListener("blur", () => {
      field.value = normalizeMoneyString(field.value);
      syncRealEstateFormFields();
      updateRealEstateValuePreview();
    });
  }
});

if (form && form.elements && form.elements.assetType) {
  form.elements.assetType.addEventListener("change", () => {
    updateStockDetailsVisibility({ clearHiddenFields: true });
  });
}

addListener(fetchStockQuoteButton, "click", () => {
  fetchStockQuoteForForm();
});

addListener(addPublicSquareStockButton, "click", () => {
  prefillStockPosition(PUBLIC_SQUARE_STOCK_PRESET);
});

addListener(addSpaceXStockButton, "click", () => {
  prefillStockPosition({
    company: "SpaceX",
    ticker: "SPCX",
    exchange: "NASDAQ",
    notes: "SpaceX public stock position."
  });
});

addListener(loadCompanyDetailsButton, "click", () => {
  const company = String(form.elements.company.value || "").trim();
  if (!company) {
    formMessage.textContent = "Enter a company name first, then load the latest saved details.";
    return;
  }

  const hydrated = hydrateFormFromCompanyRecord(company);
  formMessage.textContent = hydrated
    ? `Loaded the latest saved details for ${company}.`
    : "No saved company record was found to load.";
});

if (form && form.elements && form.elements.company) {
  form.elements.company.addEventListener("change", () => {
    if (editingInvestmentId.value) {
      return;
    }

    const company = String(form.elements.company.value || "").trim();
    if (!company) {
      return;
    }

    hydrateFormFromCompanyRecord(company);
  });
}

addListener(downloadCsvButton, "click", () => {
  window.location.href = "/api/investments.csv";
});

addListener(downloadExcelButton, "click", () => {
  window.location.href = "/api/investments.xlsx";
});

addListener(downloadFamilyOfficeWorkbookButton, "click", () => {
  window.location.href = "/api/family-office-workbook.xlsx";
});

addListener(downloadReconciliationButton, "click", () => {
  downloadTextFile("entity-reconciliation.csv", buildReconciliationCsv());
});

addListener(saveAllReconciliationButton, "click", async () => {
  try {
    await saveReconciliationRows(Array.from(dirtyReconciliationRows));
  } catch (error) {
    if (reconciliationMessage) {
      reconciliationMessage.textContent = error.message;
    }
  }
});

addListener(downloadBackupButton, "click", () => {
  window.location.href = "/api/backup-export";
});

addListener(previewDigestButton, "click", async () => {
  digestMessage.textContent = "Building biweekly digest preview...";
  previewDigestButton.disabled = true;

  try {
    const result = await fetchJson("/api/biweekly-digest");
    renderDigestPreview(result.digest);
    digestMessage.textContent = digestStatus.lastDigestSentAt
      ? `Preview ready. Last digest sent ${formatDisplayDate(digestStatus.lastDigestSentAt)}.`
      : "Preview ready.";
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      digestMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    digestMessage.textContent = error.message;
  } finally {
    previewDigestButton.disabled = false;
  }
});

addListener(sendDigestButton, "click", async () => {
  digestMessage.textContent = "Sending biweekly digest...";
  sendDigestButton.disabled = true;

  try {
    const result = await fetchJson("/api/biweekly-digest/send", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({})
    });
    digestMessage.textContent = result.message;
    await loadConfig();
    const preview = await fetchJson("/api/biweekly-digest");
    renderDigestPreview(preview.digest);
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      digestMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    digestMessage.textContent = error.message;
  } finally {
    sendDigestButton.disabled = false;
  }
});

addListener(importWorkbookFile, "change", async () => {
  const selectedFile = importWorkbookFile.files && importWorkbookFile.files[0];
  if (!selectedFile) {
    return;
  }

  importWorkbookMessage.textContent = "Reading workbook and importing updates...";

  try {
    const fileData = await readFileAsBase64(selectedFile);
    const result = await fetchJson("/api/import-workbook", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        filename: selectedFile.name,
        fileData
      })
    });

    importWorkbookMessage.textContent = `${result.message} Sheets used: ${result.sheets.join(", ")}.`;
    importWorkbookFile.value = "";
    await loadUpdates();
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      importWorkbookMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    importWorkbookMessage.textContent = error.message;
  }
});

addListener(restoreBackupFile, "change", async () => {
  const selectedFile = restoreBackupFile.files && restoreBackupFile.files[0];
  if (!selectedFile) {
    return;
  }

  if (!window.confirm("Restore this backup? This will replace the current app data, but a fresh backup will be created first.")) {
    restoreBackupFile.value = "";
    return;
  }

  importWorkbookMessage.textContent = "Reading backup and restoring data...";

  try {
    const rawText = await selectedFile.text();
    const payload = JSON.parse(rawText);
    const result = await fetchJson("/api/restore-backup", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify({ backup: payload })
    });

    importWorkbookMessage.textContent = result.message;
    restoreBackupFile.value = "";
    await Promise.all([loadUpdates(), loadTasks()]);
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      importWorkbookMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    importWorkbookMessage.textContent = error.message;
  }
});

addListener(cancelEditButton, "click", () => {
  resetFormToCreateMode();
  formMessage.textContent = "Edit canceled.";
});

addListener(cancelTaskEditButton, "click", () => {
  resetTaskForm();
  taskMessage.textContent = "Task edit canceled.";
});

[entityFilter, searchFilter, statusFilter, stageFilter, ownerFilter].forEach((element) => {
  const clearPresetAndRender = () => {
    activePortfolioPreset = "";
    renderAll();
  };
  addListener(element, "input", clearPresetAndRender);
  addListener(element, "change", clearPresetAndRender);
});

addListener(uploadedDocumentsList, "click", (event) => {
  const action = event.target.closest("[data-action='remove-document']");
  if (!action) {
    return;
  }

  const documentId = action.dataset.documentId;
  uploadedDocuments = uploadedDocuments.filter((document) => document.id !== documentId);
  renderUploadedDocuments();
});

addListener(closeCompanyPanelButton, "click", () => {
  selectedCompany = "";
  selectedCompanyEntity = "";
  renderCompanyPanel();
  showWorkspaceView("portfolio");
});

addListener(generateInvestmentSummaryButton, "click", () => {
  openInvestmentSummary();
});

addListener(requestLatestUpdateButton, "click", () => {
  openUpdateRequestModal();
});

addListener(updateRequestMaterialsList, "change", () => {
  refreshUpdateRequestBody();
});

addListener(closeUpdateRequestModalButton, "click", () => {
  closeUpdateRequestModal();
});

addListener(cancelUpdateRequestButton, "click", () => {
  closeUpdateRequestModal();
});

addListener(updateRequestModal, "click", (event) => {
  if (event.target === updateRequestModal) {
    closeUpdateRequestModal();
  }
});

addListener(updateRequestForm, "submit", async (event) => {
  event.preventDefault();
  if (!activeUpdateRequestInvestment) {
    updateRequestMessage.textContent = "Open an investment detail page first.";
    return;
  }

  const recipient = String(updateRequestRecipientField.value || "").trim();
  if (!recipient) {
    updateRequestMessage.textContent = "Add a primary contact email before sending.";
    return;
  }

  sendUpdateRequestButton.disabled = true;
  updateRequestMessage.textContent = "Sending update request...";

  try {
    const result = await fetchJson(
      `/api/investments/${activeUpdateRequestInvestment.id}/update-request`,
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          recipient,
          subject: updateRequestSubjectField.value,
          body: updateRequestBodyField.value,
          materialsRequested: getSelectedUpdateRequestMaterials()
        })
      }
    );

    updateRequestMessage.textContent = result.message || "Update request email sent.";
    await loadUpdates();
    closeUpdateRequestModal();
    if (reportUpdateMessage) {
      reportUpdateMessage.textContent = "Update request email sent and logged to the timeline.";
    }
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      updateRequestMessage.textContent = "Your session expired. Please sign in again.";
      return;
    }

    updateRequestMessage.textContent = error.message;
  } finally {
    sendUpdateRequestButton.disabled = false;
  }
});

addListener(closeInvestmentSummaryButton, "click", () => {
  closeInvestmentSummary();
});

addListener(printInvestmentSummaryButton, "click", () => {
  printInvestmentSummary();
});

addListener(window, "afterprint", () => {
  document.body.classList.remove("print-investment-summary");
});

addListener(closeEntityDetailButton, "click", () => {
  selectedEntity = "";
  renderEntityDetail();
  showWorkspaceView("home");
});

addListener(xirrAuditEntitySelect, "change", () => {
  selectedXirrAuditEntity = xirrAuditEntitySelect.value;
  renderXirrAudit();
});

addListener(entityPerformanceCards, "click", (event) => {
  if (isDashboardViewer()) {
    return;
  }

  const holdingsCard = event.target.closest("[data-holdings-action]");
  if (holdingsCard) {
    event.preventDefault();
    event.stopPropagation();
    openAssetViewForEntity(holdingsCard.dataset.holdingsAction || "", holdingsCard.dataset.entity || "");
    return;
  }

  const card = event.target.closest("[data-entity]");
  if (!card) {
    return;
  }

  selectedEntity = card.dataset.entity || "";
  renderEntityDetail();
  showWorkspaceView("entity");
  window.scrollTo({ top: 0, behavior: "smooth" });
});

addListener(entityPerformanceCards, "keydown", (event) => {
  if (isDashboardViewer() || !["Enter", " "].includes(event.key)) {
    return;
  }

  const holdingsCard = event.target.closest("[data-holdings-action]");
  if (!holdingsCard) {
    return;
  }

  event.preventDefault();
  event.stopPropagation();
  openAssetViewForEntity(holdingsCard.dataset.holdingsAction || "", holdingsCard.dataset.entity || "");
});

addListener(dashboardCards, "click", (event) => {
  if (isDashboardViewer()) {
    return;
  }

  const card = event.target.closest("[data-dashboard-action], [data-entity]");
  if (!card) {
    return;
  }

  const action = card.dataset.dashboardAction || "";
  const entity = card.dataset.entity || "";
  const status = card.dataset.status || "";

  if (action === "entity" && entity) {
    selectedEntity = entity;
    renderEntityDetail();
    showWorkspaceView("entity");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "portfolio") {
    activePortfolioPreset = "";
    if (statusFilter) {
      statusFilter.value = status || "";
    }
    renderAll();
    showWorkspaceView("portfolio");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "public-stocks") {
    setAssetViewEntityFilter("public-stocks", "", "");
    showWorkspaceView("public-stocks");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "fixed-income") {
    setAssetViewEntityFilter("fixed-income", "", "");
    showWorkspaceView("fixed-income");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "real-estate") {
    setAssetViewEntityFilter("real-estate", "", "");
    showWorkspaceView("real-estate");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "cash") {
    setAssetViewEntityFilter("cash", "", "");
    showWorkspaceView("cash");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "pipeline") {
    activePortfolioPreset = "pipeline";
    if (statusFilter) {
      statusFilter.value = "";
    }
    renderAll();
    showWorkspaceView("portfolio");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "tasks") {
    showWorkspaceView("tasks");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "quality") {
    showWorkspaceView("quality");
    window.scrollTo({ top: 0, behavior: "smooth" });
  }
});

addListener(companyDecisionLog, "click", (event) => {
  const target = event.target.closest("[data-action='delete-company-document']");
  if (!target) {
    return;
  }

  deleteCompanyDocumentById(target.dataset.documentId);
});

if (reportUpdatesList) {
  reportUpdatesList.addEventListener("click", async (event) => {
    const target = event.target.closest("[data-action]");
    if (!target) {
      return;
    }

    const action = target.dataset.action || "";
    const index = Number(target.dataset.index);
    const companyRecord = findCompanyRecord(selectedCompany, selectedCompanyEntity);
    const rows = companyRecord
      ? normalizeReportUpdateRows(companyRecord.reportUpdates).sort(
          (left, right) => new Date(right.date || 0).getTime() - new Date(left.date || 0).getTime()
        )
      : [];
    const row = Number.isFinite(index) ? rows[index] : null;

    if (!row) {
      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = "Could not find that report update.";
      }
      return;
    }

    target.disabled = true;

    try {
      if (action === "summarize-report-update") {
        const result = await runReportAnalystPrompt("single", [row], companyRecord, {
          loadingMessage: "Summarizing selected update..."
        });
        const updatedRows = rows.map((entry, rowIndex) =>
          rowIndex === index ? { ...entry, aiSummary: result.answer || entry.aiSummary || "" } : entry
        );
        await saveCompanyReportUpdates(updatedRows, "AI summary saved to the update.");
        renderReportInsight("Update summary", result.answer, result.company, result.entity);
        return;
      }

      if (action === "generate-report-update-summary") {
        const result = await runReportAnalystPrompt("lee-single", [row], companyRecord, {
          loadingMessage: "Generating Lee-ready update summary..."
        });
        renderReportInsight("Lee-ready update summary", result.answer, result.company, result.entity);
        if (reportUpdateMessage) {
          reportUpdateMessage.textContent = "Lee-ready summary is ready.";
        }
      }
    } catch (error) {
      if (error.status === 401) {
        setSignedInState(null);
        if (reportUpdateMessage) {
          reportUpdateMessage.textContent = "Your session expired. Please sign in again.";
        }
        return;
      }

      if (reportUpdateMessage) {
        reportUpdateMessage.textContent = formatReportSummaryError(error);
      }
    } finally {
      target.disabled = false;
    }
  });
}

addListener(updatesList, "click", (event) => {
  const target = event.target.closest("[data-action], [data-company]");
  if (!target) {
    return;
  }

  const company = target.dataset.company || "";
  const entity = target.dataset.entity || "";
  const action = target.dataset.action || "";
  const investmentId = target.dataset.id || "";
  const ticker = target.dataset.ticker || "";

  if (action === "add-stock" && ticker) {
    const preset = PUBLIC_STOCK_PRESETS.find(
      (stock) => String(stock.ticker || "").toUpperCase() === String(ticker).toUpperCase()
    );
    if (preset) {
      prefillStockPosition(preset);
    }
    return;
  }

  if (company && (!action || action === "view-company")) {
    selectedCompany = company;
    selectedCompanyEntity = entity;
    renderCompanyPanel();
    showWorkspaceView("portfolio");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "edit" && investmentId) {
    beginEditInvestment(investmentId);
    return;
  }

  if (action === "delete" && investmentId) {
    deleteInvestmentById(investmentId);
  }
});

addListener(publicStockList, "click", (event) => {
  const target = event.target.closest("[data-action], [data-company]");
  if (!target) {
    return;
  }

  const company = target.dataset.company || "";
  const entity = target.dataset.entity || "";
  const action = target.dataset.action || "";
  const investmentId = target.dataset.id || "";
  const ticker = target.dataset.ticker || "";

  if (action === "add-stock" && ticker) {
    const preset = PUBLIC_STOCK_PRESETS.find(
      (stock) => String(stock.ticker || "").toUpperCase() === String(ticker).toUpperCase()
    );
    if (preset) {
      prefillStockPosition(preset);
    }
    return;
  }

  if (company && (!action || action === "view-company")) {
    selectedCompany = company;
    selectedCompanyEntity = entity;
    renderCompanyPanel();
    showWorkspaceView("portfolio");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "edit" && investmentId) {
    beginEditInvestment(investmentId);
  }
});

addListener(publicStockEntityFilter, "change", () => {
  publicStockFilters.entity = publicStockEntityFilter.value;
  assetViewEntityFilterSource["public-stocks"] = publicStockFilters.entity ? "manual" : "";
  renderPublicStocks();
});

addListener(publicStockSearchFilter, "input", () => {
  publicStockFilters.search = publicStockSearchFilter.value;
  renderPublicStocks();
});

addListener(refreshPublicStockPricesButton, "click", () => {
  refreshPublicStockPrices({ force: true });
});

addListener(cashEntityFilter, "change", () => {
  cashFilters.entity = cashEntityFilter.value;
  assetViewEntityFilterSource.cash = cashFilters.entity ? "manual" : "";
  renderCash();
});

addListener(cashInstitutionFilter, "change", () => {
  cashFilters.institution = cashInstitutionFilter.value;
  renderCash();
});

addListener(fixedIncomeEntityFilter, "change", () => {
  fixedIncomeFilters.entity = fixedIncomeEntityFilter.value;
  assetViewEntityFilterSource["fixed-income"] = fixedIncomeFilters.entity ? "manual" : "";
  renderFixedIncome();
});

addListener(fixedIncomeTypeFilter, "change", () => {
  fixedIncomeFilters.type = fixedIncomeTypeFilter.value;
  renderFixedIncome();
});

addListener(fixedIncomeSearchFilter, "input", () => {
  fixedIncomeFilters.search = fixedIncomeSearchFilter.value;
  renderFixedIncome();
});

addListener(fixedIncomeMaturityFilter, "change", () => {
  fixedIncomeFilters.maturityYear = fixedIncomeMaturityFilter.value;
  renderFixedIncome();
});

addListener(realEstateEntityFilter, "change", () => {
  realEstateFilters.entity = realEstateEntityFilter.value;
  assetViewEntityFilterSource["real-estate"] = realEstateFilters.entity ? "manual" : "";
  renderRealEstate();
});

addListener(realEstateTypeFilter, "change", () => {
  realEstateFilters.type = realEstateTypeFilter.value;
  renderRealEstate();
});

addListener(realEstateSearchFilter, "input", () => {
  realEstateFilters.search = realEstateSearchFilter.value;
  renderRealEstate();
});

addListener(cashList, "click", (event) => {
  const target = event.target.closest("[data-action], [data-company]");
  if (!target) {
    return;
  }

  const action = target.dataset.action || "";
  const investmentId = target.dataset.id || "";
  const company = target.dataset.company || "";
  const entity = target.dataset.entity || "";

  if (action === "edit" && investmentId) {
    beginEditInvestment(investmentId);
    return;
  }

  if (company && canOpenCompanyDetails()) {
    selectedCompany = company;
    selectedCompanyEntity = entity;
    renderCompanyPanel();
    showWorkspaceView("portfolio");
    window.scrollTo({ top: 0, behavior: "smooth" });
  }
});

addListener(realEstateList, "click", (event) => {
  const target = event.target.closest("[data-action], [data-company]");
  if (!target) {
    return;
  }

  const action = target.dataset.action || "";
  const investmentId = target.dataset.id || "";
  const company = target.dataset.company || "";
  const entity = target.dataset.entity || "";

  if (action === "edit" && investmentId) {
    beginEditInvestment(investmentId);
    return;
  }

  if (company && canOpenCompanyDetails()) {
    selectedCompany = company;
    selectedCompanyEntity = entity;
    renderCompanyPanel();
    showWorkspaceView("portfolio");
    window.scrollTo({ top: 0, behavior: "smooth" });
  }
});

addListener(fixedIncomeList, "click", (event) => {
  const target = event.target.closest("[data-action], [data-company]");
  if (!target) {
    return;
  }

  const action = target.dataset.action || "";
  const investmentId = target.dataset.id || "";
  const company = target.dataset.company || "";
  const entity = target.dataset.entity || "";

  if (action === "edit" && investmentId) {
    beginEditInvestment(investmentId);
    return;
  }

  if (company && canOpenCompanyDetails()) {
    selectedCompany = company;
    selectedCompanyEntity = entity;
    renderCompanyPanel();
    showWorkspaceView("portfolio");
    window.scrollTo({ top: 0, behavior: "smooth" });
  }
});

addListener(entityDetailInvestments, "click", (event) => {
  const target = event.target.closest("[data-action], [data-company]");
  if (!target) {
    return;
  }

  const company = target.dataset.company || "";
  const entity = target.dataset.entity || "";
  const action = target.dataset.action || "";
  const investmentId = target.dataset.id || "";

  if (company && (!action || action === "view-company")) {
    selectedCompany = company;
    selectedCompanyEntity = entity;
    renderCompanyPanel();
    showWorkspaceView("portfolio");
    window.scrollTo({ top: 0, behavior: "smooth" });
    return;
  }

  if (action === "edit" && investmentId) {
    beginEditInvestment(investmentId);
    return;
  }

  if (action === "delete" && investmentId) {
    deleteInvestmentById(investmentId);
  }
});

addListener(reconciliationList, "click", (event) => {
  const saveButton = event.target.closest("[data-action='save-reconciliation-amount']");
  if (saveButton) {
    const investmentId = saveButton.dataset.id || "";
    if (!investmentId) {
      return;
    }

    const inputs = getReconciliationInputs(investmentId);
    if (!inputs.length) {
      return;
    }

    const values = getReconciliationValues(investmentId);

    saveButton.disabled = true;
    saveButton.textContent = "Saving...";
    saveReconciliationRow(investmentId, values)
      .then(() => {
        setReconciliationRowDirty(investmentId, false);
        if (reconciliationMessage) {
          reconciliationMessage.textContent = "Reconciliation row saved.";
        }
      })
      .catch((error) => {
        if (reconciliationMessage) {
          reconciliationMessage.textContent = error.message;
        }
      })
      .finally(() => {
        saveButton.disabled = false;
        saveButton.textContent = "Save row";
      });
    return;
  }

  const target = event.target.closest("[data-company]");
  if (!target) {
    return;
  }

  const company = target.dataset.company || "";
  const entity = target.dataset.entity || "";
  if (!company) {
    return;
  }

  selectedCompany = company;
  selectedCompanyEntity = entity;
  renderCompanyPanel();
  showWorkspaceView("portfolio");
  window.scrollTo({ top: 0, behavior: "smooth" });
});

function handleReconciliationFieldEdit(event) {
  const editableTarget = event.target.closest("[data-edit-input='true']");
  if (!editableTarget) {
    return;
  }

  if (
    editableTarget.dataset.moneyInput === "true" &&
    (event.type === "change" || event.type === "blur")
  ) {
    editableTarget.value = normalizeMoneyString(editableTarget.value);
  }

  const investmentId = editableTarget.dataset.id || "";
  if (investmentId) {
    setReconciliationRowDirty(investmentId, true);
  }
}

addListener(reconciliationList, "input", handleReconciliationFieldEdit);
addListener(reconciliationList, "change", handleReconciliationFieldEdit);
addListener(reconciliationList, "blur", handleReconciliationFieldEdit, true);

addListener(dataQualityList, "click", (event) => {
  const dismissTarget = event.target.closest("[data-action='dismiss-quality-alert']");
  if (dismissTarget) {
    dismissDataQualityAlert(dismissTarget.dataset.alertKey || "");
    return;
  }

  const target = event.target.closest("[data-action='edit-quality-investment']");
  if (!target) {
    return;
  }

  beginEditInvestment(target.dataset.id || "");
});

addListener(tasksList, "click", (event) => {
  const target = event.target.closest("[data-action]");
  if (!target) {
    return;
  }

  const action = target.dataset.action;
  const taskId = target.dataset.taskId || "";

  if (action === "edit-task" && taskId) {
    beginEditTask(taskId);
    return;
  }

  if (action === "delete-task" && taskId) {
    deleteTaskById(taskId);
  }
});

addListener(openAiUpdateAnalyzerButton, "click", () => {
  openAiUpdateAnalyzer();
});

function showManualIntakeRun(run) {
  manualIntakeRunning = run?.status === "running";
  if (!run) { syncAiEmailIntakeControls(run); return; }
  const progress = run.progress || {};
  if (manualIntakeRunning) {
    renderAiEmailIntakeResult(null);
    if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = run.phase === "scanning"
      ? "Checking Microsoft 365 routing metadata. You can leave this page; processing will continue."
      : `Processing ${progress.completedMessages || 0} of ${progress.totalMessages || 0} eligible emails · ${progress.proposalsCreated || 0} proposals staged. You can leave this page.`;
  } else {
    renderAiEmailIntakeResult({ ...progress, ...(run.result || {}),
      ...(run.status !== "completed" ? { error: run.error || "Intake did not complete." } : {}) });
    if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = run.status === "completed"
      ? `Microsoft 365 check complete. ${progress.checked || 0} allowed-source emails checked; ${progress.processed || 0} processed, ${progress.skipped || 0} skipped, ${progress.failed || 0} failed; ${progress.proposalsCreated || 0} proposals staged.`
      : run.error || "Intake did not complete. Review staged proposals before retrying.";
  }
  syncAiEmailIntakeControls(run);
}

function clearSkippedSourceInspection() {
  document.querySelectorAll("[data-skipped-inspection]").forEach(panel => panel.remove());
}

// Display only: never follow a message URL or trust it as an issuer identity.
// A read-only review has one deadline, including local reads, hashing, upload,
// response parsing and (for PDF comparison) both documents. Promise.race also
// bounds non-abortable local work; the signal prevents any later network step.
function createDocumentReviewDeadline(timeoutMs=60000){
  const controller=new AbortController();
  const {signal}=controller;
  const timeout=new Error("Document review timed out.");
  timeout.name="TimeoutError";
  const timer=setTimeout(()=>controller.abort(timeout),timeoutMs);
  const stopped=new Promise((_,reject)=>{
    signal.addEventListener("abort",()=>reject(signal.reason),{once:true});
  });
  stopped.catch(()=>{});
  return {
    signal,
    async wait(start){
      if(signal.aborted)throw signal.reason;
      return Promise.race([start(),stopped]);
    },
    cancel(){clearTimeout(timer);controller.abort();},
    finish(){clearTimeout(timer);}
  };
}

// Explicit small workbook scope verification. Server returns visible tab labels
// and exact owner-cell coordinates only; no rows, balances, formula values,
// staging or account changes. Clear selections on file change/close/account switch.
function workbookScopeReviewPanel(parent){
  const account=currentUser.email;
  const panel=document.createElement("details");
  const add=(p,tag,text="")=>{const n=document.createElement(tag);n.textContent=text;p.append(n);return n;};
  const heading=add(panel,"summary","Check downloaded investor workbook scope");
  add(panel,"p","Choose a trusted, small .xlsx investor workbook (up to 1 MB). Review first lists visible worksheet names. Select the exact legal owner, month and sheet to check for matching title and owner cues. Files are sent to the BV server for isolated review only; no file is saved and no financial values, formula results, proposals or investment changes are returned.");
  const file=add(add(panel,"label","Workbook"),"input");
  file.type="file";file.accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  const inventory=add(panel,"button","Review workbook tabs");inventory.type="button";inventory.className="secondary-button";
  const controls=add(panel,"div");controls.hidden=true;
  const sheet=add(add(controls,"label","Visible worksheet"),"select");
  const owner=add(add(controls,"label","Exact legal owner"),"select");
  const month=add(add(controls,"label","Reporting month"),"input");month.type="month";
  const check=add(controls,"button","Check owner and period cues");check.type="button";check.className="secondary-button";
  const status=add(panel,"p");status.setAttribute("role","status");
  const result=add(panel,"div");
  function option(select,value,label){const o=add(select,"option",label);o.value=value;}
  option(owner,"","Select exact owner");
  for(const value of ["Beaman Ventures LP","Beaman Ventures, LP","Lee Beaman","Lee A. Beaman"])option(owner,value,value);
  let version=0,expected="",active=null;
  function cancelActive(){if(active)active.cancel();active=null;}
  const valid=token=>token===version&&panel.isConnected&&panel.open&&parent.isConnected&&isMasterEditor()&&currentUser?.email===account;
  function reset(){version++;cancelActive();expected="";controls.hidden=true;sheet.replaceChildren();owner.value="";month.value="";status.textContent="";result.replaceChildren();inventory.disabled=check.disabled=false;}
  file.addEventListener("change",reset);
  panel.addEventListener("toggle",()=>{if(!panel.open){reset();file.value="";}});
  for(const input of [sheet,owner,month])input.addEventListener("change",()=>{version++;cancelActive();status.textContent="";result.replaceChildren();inventory.disabled=check.disabled=false;});
  async function review(selection){
    const selected=file.files[0];
    if(!selected||!selected.size||selected.size>1048576||!/\.xlsx$/i.test(selected.name)){
      status.textContent="Select a readable .xlsx file no larger than 1 MB.";return;
    }
    if(selection&&(!expected||!sheet.value||!owner.value||!month.value)){
      status.textContent="Select the exact worksheet, legal owner and reporting month.";return;
    }
    if(!selection)reset();
    const token=++version;
    cancelActive();
    const selectedScope=selection?{sheet:sheet.value,owner:owner.value,period:month.value}:{};
    inventory.disabled=check.disabled=true;result.replaceChildren();status.textContent="Reviewing workbook scope…";
    const reviewDeadline=active=createDocumentReviewDeadline();
    try{
      const bytes=await reviewDeadline.wait(()=>selected.arrayBuffer());
      if(!valid(token))return;
      const fingerprint=await reviewDeadline.wait(()=>crypto.subtle.digest("SHA-256",bytes));
      const digest=Array.from(new Uint8Array(fingerprint),b=>b.toString(16).padStart(2,"0")).join("");
      if(!valid(token))return;
      if(selection&&digest!==expected)throw Error("selection changed");
      const fileData=await reviewDeadline.wait(()=>readFileAsBase64(selected));
      if(!valid(token))return;
      const data=await reviewDeadline.wait(()=>fetchJson("/api/bv-intelligence/workbook-scope-review",{method:"POST",signal:reviewDeadline.signal,headers:{"Content-Type":"application/json"},body:JSON.stringify({fileData,...selectedScope})}));
      if(!valid(token))return;
      if(data.digest!==digest||!Array.isArray(data.visibleSheets))throw Error("mismatched response");
      if(!selection){
        if(data.status!=="selection-required")throw Error("unexpected response");
        expected=digest;
        sheet.replaceChildren();option(sheet,"","Select visible worksheet");
        for(const label of data.visibleSheets)option(sheet,label,label);
        controls.hidden=false;
        status.textContent=data.visibleSheets.length+" visible worksheets; "+data.hiddenSheetCount+" hidden worksheets excluded. Choose one sheet. No financial values were returned.";
        return;
      }
      if(data.sheet!==selectedScope.sheet||data.owner!==selectedScope.owner||data.period!==selectedScope.period)throw Error("mismatched scope");
      const labels={"exact-owner-cue":"One exact visible owner-name cue in the scanned area.","ambiguous":"Multiple or ambiguous owner-name cues; check the original.","owner-unconfirmed":"Exact owner name not confirmed.","period-unconfirmed":"The sheet title does not establish the selected month.","partial":"Scan was limited; no unique owner attribution can be made."};
      status.textContent=(labels[data.status]||"Scope requires manual review.")+" No financial fields or records were changed.";
      add(result,"p","Selected scope: "+data.sheet+" • "+data.owner+" • "+data.period);
      if(Array.isArray(data.matchCells)&&data.matchCells.length)add(result,"p","Exact visible owner-name cell references: "+data.matchCells.join(", "));
      if(data.truncated)add(result,"p","Some rows or columns were outside the bounded scan.");
      if(data.hiddenRowsOrColumns)add(result,"p","Hidden rows and columns were excluded.");
      add(result,"p","A name cell and month in a sheet title are not proof of ownership, account balance, source authenticity or reporting period. Check the original workbook and saved investment separately.");
    }catch(error){if(valid(token))status.textContent=reviewDeadline.signal.reason?.name==="TimeoutError"?
      "Workbook review timed out. No records were changed. You can try again or review another source.":
      "Workbook scope review held or unavailable. Confirm the source and use a small plain .xlsx without external links or unsupported archive features.";}
    finally{reviewDeadline.finish();if(active===reviewDeadline)active=null;if(valid(token))inventory.disabled=check.disabled=false;}
  }
  inventory.addEventListener("click",()=>review(false));
  check.addEventListener("click",()=>review(true));
  parent.append(panel);
}

function statementReviewPanel(parent){
  const owner=currentUser.email;
  const box=document.createElement("details");
  const add=(target,tag,text)=>{
    const node=document.createElement(tag);
    node.textContent=text;target.append(node);return node;
  };
  add(box,"summary","Compare downloaded or forwarded PDFs");
  add(box,"p","Choose one or two trusted statement PDFs, including reports forwarded outside the sender list. This does not approve the sender. Review sends them to the BV server for text extraction only. No statement is saved or applied. Close this section to clear results.");
  const inputs=["Current statement","Prior statement (optional)"].map(title=>{
    const label=add(box,"label",title);
    const input=add(label,"input","");input.type="file";input.accept="application/pdf";return input;
  });
  const run=add(box,"button","Review PDFs");run.type="button";run.className="secondary-button";
  const status=add(box,"p","");status.setAttribute("role","status");
  const results=add(box,"div","");
  let version=0,active=null;
  function reset(){
    version++;if(active)active.cancel();active=null;status.textContent="";results.replaceChildren();run.disabled=false;
  }
  for(const input of inputs)input.addEventListener("change",reset);
  box.addEventListener("toggle",()=>{
    if(!box.open){reset();for(const input of inputs)input.value="";}
  });
  run.addEventListener("click",async()=>{
    reset();
    const token=version;
    const valid=()=>token===version&&box.isConnected&&box.open&&isMasterEditor()&&currentUser?.email===owner;
    const files=inputs.map(input=>input.files[0]);
    if(!files[0]||files.some(file=>file&&(!file.size||file.size>5242880||!/\.pdf$/i.test(file.name)))){
      status.textContent="Select a current PDF and optionally a prior PDF, each up to 5 MB.";return;
    }
    run.disabled=true;status.textContent="Reading statement excerpts…";
    const documents=[];
    const reviewDeadline=active=createDocumentReviewDeadline();
    try{
      for(const file of files.filter(Boolean)){
        const bytes=await reviewDeadline.wait(()=>file.arrayBuffer());
        if(!valid())return;
        const hash=await reviewDeadline.wait(()=>crypto.subtle.digest("SHA-256",bytes));
        const expected=Array.from(new Uint8Array(hash),b=>b.toString(16).padStart(2,"0")).join("");
        if(!valid())return;
        const fileData=await reviewDeadline.wait(()=>readFileAsBase64(file));
        if(!valid())return;
        const doc=await reviewDeadline.wait(()=>fetchJson("/api/bv-intelligence/statement-review",{method:"POST",signal:reviewDeadline.signal,headers:{"Content-Type":"application/json"},body:JSON.stringify({fileData})}));
        if(!valid())return;
        if(doc.digest!==expected){
          status.textContent="The returned file fingerprint did not match your selection. Review stopped. No excerpts displayed.";return;
        }
        if(documents.some(d=>d.digest===doc.digest)){
          status.textContent="Both files are identical. Choose a different prior period.";return;
        }
        const evidence=doc.sections.flatMap(section=>section.items.map(item=>item.text))
          .join(" ").replace(/\s+/g," ").trim().toLowerCase();
        if(!evidence || documents.some(d=>d.evidence===evidence)){
          status.textContent="Missing or identical extracted excerpts. Comparison blocked. Check the original files separately.";return;
        }
        documents.push({...doc,evidence});
      }
      status.textContent="Unverified excerpts only. Check owner, vehicle, dates, currency and units in the originals. Do not compare a fund total with a partner balance."+
        (documents.some(d=>d.limited)?" Some text may be missing or truncated.":"");
      documents.forEach((doc,i)=>{
        const s=doc.scope;
        add(results,"strong",files[i].name);
        add(results,"p","Heading clues: "+(s?.types.join(", ")||"Unclear")+" • Owner name clues: "+(s?.owners.join(", ")||"Not established")+
          (s?.pages.length?" • Pages "+s.pages.join(", "):"")+". Verify the full legal name, entity and fund series.");
      });
      showReportHeadingReview(results,documents,files,add);
      const warnings=pdfReviewWarnings(documents);
      for(const message of warnings)add(results,"p",message);
      if(!warnings.length){
        showOperatingReview(results,documents,files,add);
        showQuarterReview(results,documents,files,add);
      }
      for(const [index,section] of documents[0].sections.entries()){
        const group=add(results,"details","");add(group,"summary",section.label);
        const grid=add(group,"div","");grid.style.display="grid";
        grid.style.gridTemplateColumns="repeat(auto-fit,minmax(min(100%, 17rem),1fr))";grid.style.gap="1rem";
        documents.forEach((doc,i)=>{
          const column=add(grid,"div","");column.style.overflowWrap="anywhere";
          add(column,"strong",(i?"Prior: ":"Current: ")+files[i].name);
          const items=doc.sections[index].items;
          if(!items.length)add(column,"p","No matching excerpt");
          for(const item of items)add(column,"p","Page "+item.page+" · "+item.text);
        });
      }
    }catch{if(valid())status.textContent=reviewDeadline.signal.reason?.name==="TimeoutError"?
      "PDF review timed out. No records were changed. You can try again or review another source.":
      "Could not review the selection. Check sign-in and use searchable, unencrypted PDFs.";}
    finally{reviewDeadline.finish();if(active===reviewDeadline)active=null;if(valid())run.disabled=false;}
  });
  parent.append(box);
}

function operatingPairs(documents){
  if(documents.length!==2||documents[0].digest===documents[1].digest)return [];
  const pairs=[];
  for(const left of documents[0].operating||[]){
    for(const right of documents[1].operating||[]){
      if(left.metric!==right.metric||Math.abs(left.period-right.period)!==1)continue;
      const [a,b]=left.period<right.period?[left,right]:[right,left];
      const delta=b.cents-a.cents;
      if(!Number.isSafeInteger(delta))continue;
      if(documents.some(d=>d.operating.some(p=>p.metric===a.metric&&
        ((p.period===a.period&&p.cents!==a.cents)||(p.period===b.period&&p.cents!==b.cents)))))continue;
      const usd=n=>(n/100).toLocaleString("en-US",{style:"currency",currency:"USD"});
      pairs.push(a.metric+" · "+a.label+" "+usd(a.cents)+" → "+b.label+" "+usd(b.cents)+" · change "+usd(delta));
    }
  }
  return [...new Set(pairs)];
}
function showOperatingReview(results,docs,files,add){
  if(!docs.some(doc=>doc.operating?.length))return;
  add(results,"h4","Reported operating figures · verify in both originals");
  docs.forEach((doc,i)=>{
    for(const point of doc.operating||[])add(results,"blockquote",files[i].name+" · page "+point.page+" · "+point.quote);
  });
  const pairs=operatingPairs(docs);
  if(!pairs.length){
    add(results,"p","No matching consecutive quarters across these documents.");return;
  }
  const button=add(results,"button","I verified the same company, accounting basis, periods and USD units");
  button.type="button";button.className="secondary-button";
  button.addEventListener("click",()=>{
    if(button.disabled)return;
    button.disabled=true;
    for(const line of pairs)add(results,"p",line);
  });
}

function quarterComparison(docs){
  if(docs.length!==2||!docs.every(d=>d.quarter))return [];
  const [a,b]=docs.map(d=>d.quarter).sort((x,y)=>x.period-y.period);
  if(a.fund!==b.fund||b.period!==a.period+1||docs[0].digest===docs[1].digest)return [];
  return [["value","Portfolio value","$","M"],["invested","Invested","$","M"],["moic","Gross MOIC","","×"],["irr","Gross IRR","","%"],["called","Called at quarter end","","%"],["active","Active companies","",""]].map(([key,label,prefix,unit])=>{
    const change=Number((b[key]-a[key]).toFixed(4));
    const format=n=>prefix+n+unit;
    return label+": "+format(a[key])+" → "+format(b[key])+" ("+(change>0?"+":change<0?"−":"")+
      prefix+Math.abs(change)+(unit==="%"?" percentage points":unit)+")";
  });
}
function showQuarterReview(results,documents,files,add){
  if(!documents.some(doc=>doc.quarter))return;
  add(results,"h4","Fund-level figures · gross, unaudited");
  documents.forEach((doc,i)=>{
    const q=doc.quarter;
    if(!q)return;
    add(results,"strong",files[i].name+" · "+q.label+" · page "+q.page);
    add(results,"blockquote",q.quote);
  });
  const lines=quarterComparison(documents);
  if(!lines.length){
    add(results,"p","Comparison unavailable. Use two consecutive reports with the same fund designation and supported summary format.");
    return;
  }
  const confirm=add(results,"button","I verified the same manager, fund, vehicle and currency in both originals");
  confirm.type="button";confirm.className="secondary-button";
  confirm.addEventListener("click",()=>{
    if(confirm.disabled)return;
    confirm.disabled=true;
    const [a,b]=documents.map(d=>d.quarter).sort((x,y)=>x.period-y.period);
    add(results,"h4",a.label+" → "+b.label);
    for(const line of lines)add(results,"p",line);
    add(results,"p","Fund values include cash flows. These are not personal returns or proof of payment. Nothing was saved.");
  });
}

// The document heading is deliberately separate from the existing financial
// excerpt warnings. It never verifies investor identity or creates a record.
function reportHeadingRelationship(docs){
  if(docs.length!==2||!docs.every(d=>d.reportHeading))return "unconfirmed";
  const a=docs[0].reportHeading,b=docs[1].reportHeading;
  if(docs[0].digest===docs[1].digest)return "duplicate";
  if(a.vehicle.toLowerCase()!==b.vehicle.toLowerCase())return "different-vehicle";
  const gap=Math.abs((a.year*4+a.quarter)-(b.year*4+b.quarter));
  return gap===1?"consecutive":gap===0?"same-period":"nonconsecutive";
}
function showReportHeadingReview(results,docs,files,add){
  if(!docs.some(d=>d.reportHeading))return;
  add(results,"h4","Quarterly report identity · document headings only");
  docs.forEach((doc,i)=>{
    const h=doc.reportHeading;
    add(results,"strong",files[i].name);
    if(!h){add(results,"p","Exact vehicle and quarter-end heading not corroborated.");return;}
    add(results,"p",h.vehicle+" · Q"+h.quarter+" "+h.year+" · Period ended "+h.periodEnd);
    add(results,"p","Cover page "+h.coverPage+"; matched vehicle and period caption on page(s) "+h.periodPages.join(", ")+".");
  });
  if(docs.length===2){
    const labels={
      consecutive:"Same exact legal-vehicle heading; consecutive reporting quarters.",
      "different-vehicle":"Different legal-vehicle headings. Do not treat related funds or feeders as the same holding.",
      "same-period":"Same quarter indicated. Check for revised or duplicate documents.",
      nonconsecutive:"Same vehicle but nonconsecutive periods.",
      duplicate:"Identical file fingerprint.",
      unconfirmed:"Pair not corroborated; check complete originals independently."
    };
    add(results,"p",labels[reportHeadingRelationship(docs)]);
  }
  add(results,"p","This is a source-level identity cue only. Investor name, ownership, currency, units, valuation basis and personal account balance are not established. No financial comparison or investment update was made.");
}

function pdfReviewWarnings(documents){
  const scopes=documents.map(doc=>doc.scope || (doc.quarter || doc.operating?.length ? {types:["Issuer report"],owners:[]} : null));
  const warnings=[];
  if(documents.some(d=>d.reportHeading))warnings.push("Quarterly fund-report heading detected. Review fund, feeder and partner account excerpts separately; no automatic numeric comparison.");
  if(scopes.some(s=>!s || s.types.length!==1))warnings.push("Document type unclear or mixed. Verify each original separately.");
  if(new Set(scopes.flatMap(s=>s?.types||[])).size>1)warnings.push("Different reporting scopes detected. Do not compare fund totals with partner balances.");
  if(new Set(scopes.flatMap(s=>s?.owners||[])).size>1)warnings.push("Different owner names detected. Review accounts separately.");
  if(scopes.some(s=>s?.types.includes("Partner account")))warnings.push("Partner statement: use the account excerpts only. Verify the full legal owner and account number in the original.");
  return warnings;
}

function portalEvidenceGuide(result){
  if(result.attention?.kind==="funding-action")return [];
  const text=[result.subject,result.body?.text,result.originalBody?.text]
    .map(x=>typeof x==="string"?x.slice(0,12000):"").join(" ");
  if(result.attention?.kind!=="portal-notice"&&!/\b(?:portal|intralinks|viewpoint|documents? available)\b/i.test(text))return [];
  const documents=[
    ["Fund financial statements",/\bfinancial statements?\b/i],
    ["Partner capital statement",/\bcapital (?:account )?statements?\b/i],
    ["Investor account statement",/(?<!capital )\baccount statements?\b/i],
    ["Limited partner report",/\b(?:limited partner|LP) reports?\b/i],
    ["Quarterly report",/\bquarterly reports?\b/i]
  ].filter(([,pattern])=>pattern.test(text)).map(([name])=>name);
  const platforms=["Intralinks","ViewPoint"].filter(name=>new RegExp("\\b"+name+"\\b","i").test(text));
  if(!documents.length&&result.attention?.kind!=="portal-notice")return [];
  return ["PORTAL DOCUMENT CHECK — unverified notice",
    platforms.length?"Platform mentioned: "+platforms.join(", "):"Platform not identified",
    documents.length?"Look for: "+documents.join("; "):"Verify document type in the portal.",
    result.attachments?.length?"Check attachments separately; a filename is not proof of contents.":"No attachment listed in this inspection.",
    "Use a trusted portal bookmark. Match the legal owner, fund, vehicle and period before comparing figures. Keep partner balances separate from fund totals."];
}

async function inspectSkippedSourceClick(event,historical=null) {
  const button = historical?event.currentTarget:event.target.closest("[data-inspect-skipped-id]");
  if (!button || !isMasterEditor() || manualIntakeRunning || manualIntakePolling || button.disabled) return;
  const email = currentUser.email;
  clearSkippedSourceInspection();
  button.disabled = true;
  button.dataset.inspecting="true";
  if(historical){
    const analysisButton=button.parentElement?.querySelector("[data-historical-recovery]");
    if(analysisButton){
      analysisButton.dataset.inspectionRequired="true";
      analysisButton.dataset.inspectionAllowed="false";
      analysisButton.disabled=true;
    }
  }
  const panel = document.createElement("section");
  panel.dataset.skippedInspection = "";
  panel.className = "digest-preview-item";
  button.insertAdjacentElement("afterend", panel);
  const heading = document.createElement("h4");
  heading.textContent = "Read-only source inspection";
  panel.append(heading);
  const close = document.createElement("button");
  close.type = "button";
  close.className = "secondary-button";
  close.textContent = "Close inspection";
  close.addEventListener("click", () => panel.remove());
  panel.append(close);
  const output = document.createElement("pre");
  output.style.whiteSpace = "pre-wrap";
  output.style.overflowWrap = "anywhere";
  output.style.maxHeight = "32rem";
  output.style.overflow = "auto";
  output.textContent = "Loading current source and existing analysis diagnostics...";
  panel.append(output);
  try {
    const result = await fetchJson(historical?"/api/bv-intelligence/historical-inspect":"/api/ai-email-intake/inspect-skipped", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify(historical?{inspectionToken:historical.token,source:historical.source}:{graphMessageId:button.dataset.inspectSkippedId})
    });
    if (!panel.isConnected || !isMasterEditor() || currentUser.email !== email) return;
    if(historical){
      const analysisButton=button.parentElement?.querySelector("[data-historical-recovery]");
      if(analysisButton){
        analysisButton.dataset.inspectionRequired="true";
        analysisButton.dataset.inspectionAllowed=result.historicalAnalysisAllowed===true?"true":"false";
        analysisButton.textContent=result.historicalAnalysisAllowed===true?"Analyze this source for review":"Source held for inspection";
        syncBvHistoricalPreviewControls();
      }
    }
    const describe = item => (item.text || "(No text available)") +
      (item.truncated ? "\n[Excerpt limited; " + item.characters + " total characters]" : "");
    const lines = ["No proposal or intake state was changed. Text is untrusted source material, not verified investment facts.",
      result.subject || "", formatDiagnosticDateTime(result.receivedDateTime),
      ...(result.eligibilityStatus==="not-yet-ingested"?["Not yet ingested — this was inspection only."]:result.eligibilityStatus==="retry-eligible"?["Earlier failed or stale attempt — this was inspection only."]:[]),
      ...(result.attention?.kind==="funding-action"?["Funding notice — source inspection only. No proposal, payment, or transaction is authorized."]:[]),
      ...(result.attention?.kind==="inspection-hold"&&result.recoveryPreview?.reason?[result.recoveryPreview.reason]:[]),
      ...(historical&&result.investmentIdentity?["SAVED INVESTMENT IDENTITY — READ ONLY",
        ...(result.investmentIdentity.status==="candidate"?[
          "Candidate: "+result.investmentIdentity.company+" • "+result.investmentIdentity.entity,
          result.investmentIdentity.evidence
        ]:result.investmentIdentity.status==="shared-report" ?
          result.investmentIdentity.positions.map(p=>"Shared issuer report: "+p.company+" • "+p.entity) :
          ["No safe unique candidate established."]),
        result.investmentIdentity.reason]:[]),
      ...(historical ? portalEvidenceGuide(result) : []),
      "CURRENT EMAIL BODY (after quoted-history filtering)", describe(result.body || {}),
      ...(result.originalBody?["ORIGINAL MESSAGE EXCERPT (may include forwarded or quoted content; verify original sender and claims)",describe(result.originalBody)]:[]),
      ...(result.attachments || []).flatMap(item => ["ATTACHMENT: " + item.name + " — " + item.status, item.text === undefined ? "(No text parsed)" : describe(item)]),
      ...(result.audits?.length?["PREVIOUS ANALYSIS DIAGNOSTICS",
        ...result.audits.flatMap(audit => [audit.analyzedAt, audit.matchReason, audit.skipReason, ...(audit.warnings || [])])]:["No previous analysis diagnostics are available."])
    ];
    output.textContent = lines.filter(Boolean).join("\n\n");
    if(historical && portalEvidenceGuide(result).length)statementReviewPanel(panel);
    // The historical audit is read-only even for newly discovered funding
    // notices. Do not offer task, approval, payment or recovery actions here.
    if (historical) {
      document.getElementById("bvInspectedReports")?.recordInspection(historical.token,result);
      if(result.recoveryPreview){
        const preview=result.recoveryPreview;
        const details=document.createElement("details");
        details.className="digest-preview-item";
        const heading=document.createElement("summary");
        heading.textContent=preview.status==="preview-only"?"Historical update recovery preview (read only)":"Historical report recovery — needs review";
        details.append(heading);
        const summary=document.createElement("p");
        summary.textContent=preview.status==="preview-only"?
          preview.company+" • "+preview.entity+" • "+preview.period+" • "+preview.filename:
          "No recovery preview was prepared.";
        details.append(summary);
        const caution=document.createElement("p");
        caution.textContent=preview.reason||"Review the source manually. No records were changed.";
        details.append(caution);
        if(preview.status==="preview-only"){
          const label=document.createElement("h4");label.textContent="Source passages to verify";details.append(label);
          for(const item of preview.passages||[]){
            const evidence=document.createElement("article");
            const name=document.createElement("p");name.textContent=item.topic+(item.page?" • PDF page "+item.page:" • Email excerpt");
            const quote=document.createElement("blockquote");quote.style.whiteSpace="pre-wrap";quote.textContent=item.text;
            evidence.append(name,quote);details.append(evidence);
          }
          if(/^[a-f0-9]{64}$/.test(preview.previewFingerprint||"")){
            const control=document.createElement("button");control.type="button";control.className="secondary-button";
            control.textContent="Stage this report for review";
            const status=document.createElement("p");status.setAttribute("role","status");
            control.addEventListener("click",async()=>{
              if(control.disabled||!panel.isConnected||!isMasterEditor()||currentUser.email!==email||manualIntakeRunning||manualIntakePolling)return;
              if(!window.confirm("Stage exactly "+preview.company+" • "+preview.entity+" • "+preview.period+" as one pending historical report? Source passages are unverified. No report is approved, no portfolio fields changed and no external communication sent."))return;
              control.disabled=true;
              const review = document.getElementById("bvInspectedReports");
              const hold = review?.reserveReport(historical.token,result) ?? "Reinspect the report before staging.";
              if (hold) { status.textContent=hold; return; }
              status.textContent="Revalidating the exact source and saved investment before staging...";
              try{
                const staged=await fetchJson("/api/bv-intelligence/historical-stage-report",{
                  method:"POST",headers:{"Content-Type":"application/json"},
                  body:JSON.stringify({inspectionToken:historical.token,source:historical.source,previewFingerprint:preview.previewFingerprint,confirm:true})
                });
                if(!panel.isConnected||!isMasterEditor()||currentUser.email!==email)return;
                if(staged.status!=="pending"||staged.proposalsCreated!==1||!staged.proposalId)throw Error("Unexpected staging response");
                status.textContent="One pending report staged; not approved or applied."+(staged.stateRecorded===false?" Intake checkpoint could not be saved; do not retry.":"");
                control.textContent="Staged for review";await loadAiUpdateProposals();
              }catch(error){
                if(error.status===401&&currentUser?.email===email){setSignedInState(null);return;}
                if(panel.isConnected&&isMasterEditor()&&currentUser.email===email)status.textContent="Check the pending inbox before retrying. Run a fresh historical preview; no report has been approved.";
              }
            });
            details.append(control,status);
          }
        }
        panel.insertBefore(details,output);
      }
      for(const item of result.attachments||[]){
        if(item.evidence?.sections?.length){
          const group=document.createElement("details");
          const heading=document.createElement("summary");
          heading.textContent="Review financial excerpts · "+item.name;
          group.append(heading);
          const note=document.createElement("p");
          note.textContent="Unverified PDF excerpts. Check owner, vehicle, units, period and totals in the original. No numbers are applied."+
            (item.evidence.limited?" Some text was omitted or unreadable.":"");
          group.append(note);
          if(item.evidence.scope?.pages?.length){
            const cues=document.createElement("p");
            cues.textContent="Document heading cues (not verified ownership): "+
              (item.evidence.scope.types?.length?item.evidence.scope.types.join("; "):"Type not established")+
              " · Owner-name cues: "+(item.evidence.scope.owners?.length?item.evidence.scope.owners.join("; "):"None found")+
              " · Page(s): "+item.evidence.scope.pages.join(", ")+". Confirm legal owner, exact vehicle and valuation date on the original; cues may be incomplete.";
            group.append(cues);
          }
          for(const point of item.evidence.operating||[]){
            const excerpt=document.createElement("blockquote");
            excerpt.textContent="Page "+point.page+" · "+point.quote;
            group.append(excerpt);
          }
          if(item.evidence.quarter){
            const q=item.evidence.quarter,quote=document.createElement("blockquote");
            quote.textContent=q.label+" · fund-level only · page "+q.page+" · "+q.quote;
            group.append(quote);
          }
          for(const section of item.evidence.sections){
            const topic=document.createElement("details"),label=document.createElement("summary");
            label.textContent=section.label+" ("+section.items.length+")";
            topic.append(label);
            for(const row of section.items){
              const excerpt=document.createElement("blockquote");
              excerpt.style.overflowWrap="anywhere";
              excerpt.textContent="Page "+row.page+" · "+row.text;
              topic.append(excerpt);
            }
            group.append(topic);
          }
          panel.insertBefore(group,output);
        }
        if(!item.continuation)continue;
        const section=document.createElement("section");
        const control=document.createElement("button");
        control.type="button";control.className="secondary-button";
        let selected={...item.continuation};
        const label=()=> "Read next excerpt: "+item.name+" ("+(selected.offset+1).toLocaleString()+" of "+item.characters.toLocaleString()+" characters)";
        control.textContent=label();
        const excerpt=document.createElement("pre");
        excerpt.style.whiteSpace="pre-wrap";excerpt.style.overflowWrap="anywhere";excerpt.style.maxHeight="32rem";excerpt.style.overflow="auto";
        control.addEventListener("click",async()=>{
          if(control.disabled || !panel.isConnected || !isMasterEditor() || currentUser.email!==email || manualIntakeRunning || manualIntakePolling)return;
          control.disabled=true;
          try{
            const response=await fetchJson("/api/bv-intelligence/historical-inspect",{
              method:"POST",headers:{"Content-Type":"application/json"},
              body:JSON.stringify({inspectionToken:historical.token,source:historical.source,attachmentSelection:selected})
            });
            if(!panel.isConnected || !isMasterEditor() || currentUser.email!==email)return;
            const part=response.attachmentExcerpt;
            if(!part || part.name!==item.name || part.index!==selected.index || part.fingerprint!==selected.fingerprint ||
              part.offset!==selected.offset || part.characters!==item.characters || typeof part.text!=="string" || !part.text.length ||
              part.text.length>12000 || part.offset+part.text.length>part.characters ||
              part.nextOffset!==(part.offset+part.text.length<part.characters?part.offset+part.text.length:null))throw Error("Invalid excerpt");
            excerpt.textContent="ATTACHMENT: "+item.name+" — characters "+(part.offset+1).toLocaleString()+"–"+(part.offset+part.text.length).toLocaleString()+" of "+part.characters.toLocaleString()+"\n\n"+part.text;
            if(part.nextOffset===null){control.textContent="End of extracted text: "+item.name;return;}
            selected={...selected,offset:part.nextOffset};control.textContent=label();control.disabled=false;
          }catch(error){
            if(error.status===401 && currentUser?.email===email){setSignedInState(null);return;}
            if(panel.isConnected && isMasterEditor() && currentUser.email===email){
              excerpt.textContent="Excerpt unavailable. Refresh the historical preview and inspect the selected source again. No intake state was changed.";
            }
          }
        });
        section.append(control,excerpt);panel.append(section);
      }
      return;
    }
    if (["funding-action","portal-notice"].includes(result.attention?.kind)) return;
    const follow = document.createElement("button");
    follow.type = "button";
    follow.className = "secondary-button";
    follow.textContent = "Draft follow-up task";
    follow.addEventListener("click", () => {
      if (!panel.isConnected || !isMasterEditor() || currentUser.email !== email) return;
      openBvTaskDraft({title:"Follow up on email: " + (result.subject || "Skipped source"),
        description:"Source received " + formatDiagnosticDateTime(result.receivedDateTime) + ". Review the correspondence and select the relevant company and entity. No investment terms inferred."});
    });
    panel.append(follow);

  } catch (error) {
    if (error.status === 401 && currentUser?.email === email) { setSignedInState(null); return; }
    if (panel.isConnected && isMasterEditor() && currentUser.email === email) output.textContent = "Source inspection unavailable. No intake state was changed.";
  } finally {
    if (button.isConnected){delete button.dataset.inspecting;button.disabled=false;syncBvHistoricalPreviewControls();}
  }
}


async function monitorManualIntake({ start = false, recoveryGraphMessageId = "", historicalRecoveryToken = "" } = {}) {
  if (manualIntakePolling || !currentUser || !canEditWorkspace() || !aiEmailIntakeConfig.enabled || !aiEmailIntakeConfig.configured) return;
  const email = currentUser.email;
  manualIntakePolling = true;
  if (start) {
    manualIntakeRunning = true;
    syncAiEmailIntakeControls();
    if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Starting Microsoft 365 intake...";
  }
  let knownRun = null;
  let startUnconfirmed = false;
  let observedRunning = false;
  try {
    let data;
    if (start) {
      try {
        data = await fetchJson("/api/ai-email-intake/check", { method: "POST", headers: {"Content-Type":"application/json"}, ...(historicalRecoveryToken ? {body:JSON.stringify({historicalRecoveryToken})} : recoveryGraphMessageId ? { body: JSON.stringify({ recoveryGraphMessageId }) } : {}) });
      } catch (error) {
        if (error.status === 401 || error.status === 403 || error.status === 409 || error.status === 400) throw error;
        startUnconfirmed = true;
        if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Start response was interrupted. Checking server status without resubmitting...";
      }
    }
    let failures = 0;
    while (currentUser && currentUser.email === email) {
      try {
        if (!data) data = await fetchJson("/api/ai-email-intake/check");
        failures = 0;
        if (!currentUser || currentUser.email !== email) return;
        knownRun = data.run;
        if (knownRun?.status === "running") observedRunning = true;
        showManualIntakeRun(knownRun);
        if (startUnconfirmed && (!knownRun || knownRun.status !== "running") && aiUpdateInboxMessage) {
          aiUpdateInboxMessage.textContent = "Start response was interrupted. The latest recorded status is shown; no second check was submitted.";
        }
        data = null;
        if (!knownRun || knownRun.status !== "running") {
          if (knownRun && (start || observedRunning || knownRun.status === "interrupted")) {
            await loadAiUpdateProposals();
            if (Number(knownRun.progress?.proposalsCreated || 0) > 0) await loadUpdates();
          }
          break;
        }
      } catch (error) {
        if (error.status === 401 || error.status === 403 || ++failures >= 3) throw error;
        if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Status connection interrupted; checking again without restarting intake.";
      }
      await new Promise(resolve => setTimeout(resolve, 3000));
    }
  } catch (error) {
    if (error.status === 401) { setSignedInState(null); return; }
    if (error.status === 409 || error.status === 403 || error.status === 400) manualIntakeRunning = false;
    syncAiEmailIntakeControls(undefined);
    if (currentUser && currentUser.email === email && aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = error.status === 409
        ? error.message : "Unable to confirm intake status. Refresh the inbox to reconnect; do not start another check until status is known.";
    }
  } finally {
    manualIntakePolling = false;
    // Keep the button disabled for a run whose status could not be confirmed.
    manualIntakeRunning = Boolean(currentUser && currentUser.email === email && (manualIntakeRunning || knownRun?.status === "running"));
    syncAiEmailIntakeControls();
  }
}

addListener(checkAiEmailIntakeButton, "click", () => monitorManualIntake({ start: true }));
addListener(aiEmailIntakeResult, "click", inspectSkippedSourceClick);
addListener(aiEmailIntakePreviewResult, "click", inspectSkippedSourceClick);

addListener(aiEmailIntakeResult, "click", event => {
  const button = event.target.closest("[data-recover-skipped-id]");
  if (!button || !isMasterEditor() || manualIntakeRunning || manualIntakePolling) return;
  monitorManualIntake({ start: true, recoveryGraphMessageId: button.dataset.recoverSkippedId });
});

addListener(previewAiEmailIntakeButton, "click", async () => {
  if (!previewAiEmailIntakeButton) return;
  previewAiEmailIntakeButton.disabled = true;
  if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Loading the read-only Microsoft 365 intake preview...";
  renderAiEmailIntakePreview(null);
  try {
    const result = await fetchJson("/api/ai-email-intake/preview");
    renderAiEmailIntakePreview(result);
    if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = result.error ? `Microsoft 365 preview failed: ${result.error}` : `Preview loaded for ${result.messages ? result.messages.length : 0} message${result.messages && result.messages.length === 1 ? "" : "s"}. No intake state was changed.`;
    }
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      return;
    }
    renderAiEmailIntakePreview({ messages: [], error: error.message });
    if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = error.message;
  } finally {
    syncAiEmailIntakeControls();
  }
});

addListener(cancelAiUpdateAnalysisButton, "click", () => {
  closeAiUpdateAnalyzer();
});

addListener(aiAnalysisInvestmentField, "change", () => {
  renderAiAnalysisReview();
});

addListener(aiAnalysisEntityField, "change", () => {
  renderAiAnalysisReview();
});

addListener(aiAnalysisPdfFileField, "change", () => {
  syncAiAnalysisPdfSelection();
  clearLatestAiAnalysisResult();
  if (aiUpdateInboxMessage) {
    aiUpdateInboxMessage.textContent = "";
  }
});

addListener(aiAnalysisSourceTextField, "input", () => {
  if (latestAiUpdateAnalysis) {
    clearLatestAiAnalysisResult();
  }
});

addListener(aiUpdateAnalysisForm, "reset", () => {
  window.setTimeout(() => {
    syncAiAnalysisPdfSelection();
    clearLatestAiAnalysisResult();
  }, 0);
});

addListener(aiUpdateAnalysisForm, "submit", async (event) => {
  event.preventDefault();
  if (!aiUpdateAnalysisForm) {
    return;
  }

  const formData = new FormData(aiUpdateAnalysisForm);
  const sourceFile = getCurrentAiAnalysisPdfFile();
  const displayedPdfName = getDisplayedAiAnalysisPdfName();
  const payload = {
    sourceType: formData.get("sourceType"),
    sender: formData.get("sender"),
    subject: formData.get("subject"),
    sourceDate: formData.get("sourceDate"),
    sourceText: sourceFile ? "" : formData.get("sourceText"),
    investmentId: formData.get("investmentId"),
    entityId: formData.get("entityId")
  };
  let endpoint = "/api/ai-update-proposals/analyze";

  if (aiUpdateInboxMessage) {
    aiUpdateInboxMessage.textContent = "Analyzing source material...";
  }
  if (runAiUpdateAnalysisButton) {
    runAiUpdateAnalysisButton.disabled = true;
  }

  try {
    if (!sourceFile && displayedPdfName) {
      syncAiAnalysisPdfSelection();
      throw new Error("Please re-select the PDF before analyzing.");
    }

    if (sourceFile) {
      if (!isPdfFile(sourceFile)) {
        syncAiAnalysisPdfSelection();
        throw new Error("Choose a PDF file for document analysis.");
      }
      payload.filename = sourceFile.name;
      payload.mimeType = sourceFile.type || "application/pdf";
      payload.fileData = await readFileAsBase64(sourceFile);
      payload.sourceType = "PDF";
      endpoint = "/api/ai-update-proposals/analyze-document";
      syncAiAnalysisPdfSelection();
    }

    latestAiUpdateAnalysis = await fetchJson(endpoint, {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify(payload)
    });
    renderAiAnalysisReview();
    if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = "Analysis ready. Review it before creating a proposal.";
    }
    if (aiUpdateAnalysisReview) {
      aiUpdateAnalysisReview.scrollIntoView({ behavior: "smooth", block: "start" });
    }
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      return;
    }
    if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = error.message;
    }
  } finally {
    if (runAiUpdateAnalysisButton) {
      runAiUpdateAnalysisButton.disabled = false;
    }
  }
});

addListener(aiUpdateAnalysisReview, "click", async (event) => {
  const target = event.target.closest("[data-action]");
  if (!target) {
    return;
  }

  const action = target.dataset.action || "";
  if (action === "focus-ai-analysis-investment") {
    if (aiAnalysisInvestmentField) {
      aiAnalysisInvestmentField.focus();
    }
    return;
  }

  if (action === "focus-ai-analysis-entity") {
    if (aiAnalysisEntityField) {
      aiAnalysisEntityField.focus();
    }
    return;
  }

  if (action === "cancel-ai-analysis") {
    closeAiUpdateAnalyzer();
    return;
  }

  if (action !== "create-ai-analysis-proposal") {
    return;
  }

  target.disabled = true;
  if (aiUpdateInboxMessage) {
    aiUpdateInboxMessage.textContent = "Creating pending AI update proposal...";
  }

  try {
    const proposalPayload = buildProposalPayloadFromAnalysis();
    const result = await fetchJson("/api/ai-update-proposals", {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify(proposalPayload)
    });
    await loadAiUpdateProposals();
    selectedAiUpdateProposalId = result.proposal ? result.proposal.id : "";
    closeAiUpdateAnalyzer();
    renderAiUpdateInbox();
    if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = "Pending AI update proposal created.";
    }
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      return;
    }
    if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = error.message;
    }
  } finally {
    target.disabled = false;
  }
});

addListener(aiUpdateInboxSummary, "click", (event) => {
  const candidate=event.target.closest("[data-action='view-pipeline-candidate']");
  if(candidate){
    if(bvBriefLoadedFor!==bvTaskScopeKey()||!allAiUpdateProposals.some(item=>item.id===candidate.dataset.id&&item.status==="pending"))return;
    aiUpdateInboxShowHistory=false;
    selectedAiUpdateProposalId=candidate.dataset.id;
    renderAiUpdateInbox();
    aiUpdateProposalDetail?.scrollIntoView({behavior:"smooth",block:"start"});
    return;
  }
  if (!event.target.closest("[data-action='toggle-ai-review-history']")) return;
  aiUpdateInboxShowHistory = !aiUpdateInboxShowHistory;
  selectedAiUpdateProposalId = "";
  renderAiUpdateInbox();
});

async function dismissAiUpdateProposal(proposalId, target) {
  if (!currentUser || !canEditWorkspace() || !proposalId || dismissingAiUpdateProposalIds.has(proposalId)) return;
  const proposal = allAiUpdateProposals.find(item => item.id === proposalId);
  if (!proposal || proposal.status !== "pending") return;
  if (!window.confirm("Dismiss this proposal from your inbox? No live investment record will change. It will remain in review history.")) return;
  const reviewerEmail = currentUser.email;
  dismissingAiUpdateProposalIds.add(proposalId);
  target.disabled = true;
  if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Dismissing proposal...";
  try {
    const result = await fetchJson(`/api/ai-update-proposals/${encodeURIComponent(proposalId)}/reject`, { method: "POST" });
    if (!currentUser || currentUser.email !== reviewerEmail) return;
    if (result.proposal?.id !== proposalId || result.proposal.status !== "rejected") throw new Error("The server did not confirm dismissal.");
    allAiUpdateProposals = allAiUpdateProposals.map(item => item.id === proposalId ? result.proposal : item);
    const normalizeCounts = getAiUpdateSafety().normalizeAiUpdateProposalCounts || ((data) =>
      Object.fromEntries(["pending", "approved", "rejected", "superseded"].map(status => [status, data.proposals.filter(item => item.status === status).length])));
    aiUpdateProposalCounts = normalizeCounts({ proposals: allAiUpdateProposals });
    if (selectedAiUpdateProposalId === proposalId) selectedAiUpdateProposalId = "";
    renderAiUpdateInbox();
    if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Proposal dismissed. No investment was changed.";
  } catch (error) {
    if (error.status === 401) setSignedInState(null);
    else if (currentUser?.email === reviewerEmail && aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = error.message || "Could not dismiss proposal.";
  } finally {
    dismissingAiUpdateProposalIds.delete(proposalId);
    target.disabled = false;
    if (currentUser?.email === reviewerEmail) renderAiUpdateInbox();
  }
}

addListener(aiUpdateInboxList, "click", (event) => {
  const dismiss = event.target.closest("[data-action='reject-ai-proposal']");
  if (dismiss) { void dismissAiUpdateProposal(dismiss.dataset.id, dismiss); return; }
  const target = event.target.closest("[data-action='view-ai-proposal']");
  if (!target) {
    return;
  }

  selectedAiUpdateProposalId = target.dataset.id || "";
  renderAiUpdateInbox();
  if (aiUpdateProposalDetail) {
    aiUpdateProposalDetail.scrollIntoView({ behavior: "smooth", block: "start" });
  }
});

addListener(aiUpdateProposalDetail, "click", async (event) => {
  const target = event.target.closest("[data-action]");
  if (!target) {
    return;
  }

  const action = target.dataset.action || "";
  const proposalId = target.dataset.id || selectedAiUpdateProposalId;

  if (action === "close-ai-proposal") {
    selectedAiUpdateProposalId = "";
    renderAiUpdateInbox();
    return;
  }

  if (action === "edit-ai-proposal-source") {
    const investmentId = target.dataset.investmentId || "";
    if (investmentId) {
      beginEditInvestment(investmentId);
    } else if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = "No matched live investment is attached to edit.";
    }
    return;
  }

  if (action === "save-new-deal" && proposalId) {
    target.disabled = true;
    try {
      const payload = {
        proposedEntity: document.getElementById("newDealEntity").value,
        entityConfirmed: document.getElementById("newDealEntityConfirmed").checked,
        dealData: {
          companyName: document.getElementById("newDealCompanyName").value,
          contactName: document.getElementById("newDealContactName").value,
          contactEmail: document.getElementById("newDealContactEmail").value,
          dealSummary: document.getElementById("newDealSummary").value,
          whatCompanyDoes: document.getElementById("newDealWhatCompanyDoes").value,
          businessModel: document.getElementById("newDealBusinessModel").value,
          stage: document.getElementById("newDealStage").value,
          tractionRevenue: document.getElementById("newDealTractionRevenue").value,
          customersContractsDeployments: document.getElementById("newDealCustomers").value,
          roundType: document.getElementById("newDealRoundType").value,
          targetFundSize: document.getElementById("newDealTargetFundSize").value,
          minimumLpCommitment: document.getElementById("newDealMinimumLpCommitment").value,
          coInvestmentAvailability: document.getElementById("newDealCoInvestmentAvailability").value,
          amountBeingRaised: document.getElementById("newDealAmountRaised").value,
          amountCommitted: document.getElementById("newDealAmountCommitted").value,
          amountRemaining: document.getElementById("newDealAmountRemaining").value,
          proposedCheckSize: document.getElementById("newDealCheckSize").value,
          valuationCap: document.getElementById("newDealValuationCap").value,
          securityType: document.getElementById("newDealSecurityType").value,
          financingTerms: document.getElementById("newDealFinancingTerms").value,
          leadInvestor: document.getElementById("newDealLeadInvestor").value,
          useOfProceeds: document.getElementById("newDealUseOfProceeds").value,
          keyInvestmentPoints: document.getElementById("newDealPoints").value,
          keyRisks: document.getElementById("newDealRisks").value,
          nextSteps: document.getElementById("newDealNextSteps").value,
          deadlines: document.getElementById("newDealDeadlines").value,
          relevantUrls: document.getElementById("newDealUrls").value
        }
      };
      const noMatchField = document.getElementById("newDealNoMatchConfirmed");
      const amountField = document.getElementById("newDealAmountConfirmed");
      if (noMatchField) payload.noExistingMatchConfirmed = noMatchField.checked;
      if (amountField) payload.amountConfirmed = amountField.checked;
      await fetchJson(`/api/ai-update-proposals/${proposalId}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload)
      });
      await loadAiUpdateProposals();
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Potential New Deal corrections saved.";
    } catch (error) {
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = error.message;
    } finally {
      target.disabled = false;
    }
    return;
  }

  if (action === "match-new-deal-existing" && proposalId) {
    const investmentId = document.getElementById("newDealExistingInvestment").value;
    if (!investmentId) {
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Select an existing investment first.";
      return;
    }
    target.disabled = true;
    try {
      await fetchJson(`/api/ai-update-proposals/${proposalId}/match-existing`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ investmentId })
      });
      await loadAiUpdateProposals();
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = "Proposal matched to the existing investment update workflow.";
    } catch (error) {
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = error.message;
    } finally {
      target.disabled = false;
    }
    return;
  }

  if (action === "approve-new-deal" && proposalId) {
    target.disabled = true;
    try {
      const result = await fetchJson(`/api/ai-update-proposals/${proposalId}/approve-new-deal`, { method: "POST" });
      await loadAiUpdateProposals();
      await loadUpdates();
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = result.idempotent
        ? "Pipeline deal was already created; no duplicate was added."
        : "New pipeline deal created.";
    } catch (error) {
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = error.message;
    } finally {
      target.disabled = false;
    }
    return;
  }

  if (action === "reanalyze-source-message" && proposalId) {
    const pending = allAiUpdateProposals.find(item => item.id === proposalId);
    if (!isMasterEditor() || !pending || pending.status !== "pending" || isControlledHistoricalReport(pending)) return;
    const confirmed = isExplicitForwardedReport(pending)
      ? window.confirm("Refresh only this pending forwarded investment report? The exact source and existing investment match will be revalidated. No duplicate, investment approval, or external email is authorized.")
      : window.confirm("Reanalyze this preserved source email? Pending proposals will be refreshed or reconciled. No investment will be created or approved.");
    if (!confirmed) return;
    target.disabled = true;
    try {
      const result = await fetchJson("/api/ai-email-intake/reanalyze", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ proposalId })
      });
      await loadAiUpdateProposals();
      selectedAiUpdateProposalId = result.refreshedProposalIds && result.refreshedProposalIds[0] || result.replacementProposalIds && result.replacementProposalIds[0] || "";
      renderAiUpdateProposalDetail();
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = `Source reanalysis refreshed ${result.proposalsRefreshed || result.proposalsCreated || 0} canonical proposals and superseded ${(result.supersededProposalIds || []).length} redundant pending aliases. No investment was created.`;
    } catch (error) {
      if (aiUpdateInboxMessage) aiUpdateInboxMessage.textContent = error.message;
    } finally {
      target.disabled = false;
    }
    return;
  }

  if (action === "reject-ai-proposal" && proposalId) {
    await dismissAiUpdateProposal(proposalId, target);
    return;
  }
  if (action !== "approve-ai-proposal" || !proposalId) {
    return;
  }

  const pending=allAiUpdateProposals.find(item=>item.id===proposalId);
  if(isControlledHistoricalReport(pending)&&(!isMasterEditor()||!window.confirm("Archive only these unverified historical report passages on the matched investment? No financial fields or payment instructions will be applied.")))return;
  const endpointAction = "approve";
  target.disabled = true;
  if (aiUpdateInboxMessage) {
    aiUpdateInboxMessage.textContent =
      endpointAction === "approve" ? "Approving staged update..." : "Rejecting staged update...";
  }

  try {
    const result = await fetchJson(`/api/ai-update-proposals/${proposalId}/${endpointAction}`, {
      method: "POST"
    });
    await loadAiUpdateProposals();
    selectedAiUpdateProposalId = "";
    if (getAiUpdateSafety().shouldRefreshInvestmentsAfterAiProposalAction
      && getAiUpdateSafety().shouldRefreshInvestmentsAfterAiProposalAction(endpointAction, result)) {
      await loadUpdates();
    } else {
      renderAiUpdateInbox();
    }
    if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent =
        endpointAction === "approve"
          ? (result.applyResult && result.applyResult.message) || "AI update approved."
          : "AI update rejected.";
    }
  } catch (error) {
    if (error.status === 401) {
      setSignedInState(null);
      return;
    }
    if (aiUpdateInboxMessage) {
      aiUpdateInboxMessage.textContent = error.message;
    }
  } finally {
    target.disabled = false;
  }
});

(async function initializeApp() {
  await loadConfig();
  await loadUpdates();
  if (investmentsLoaded) {
    await loadTasks();
    await loadAiUpdateProposals();
  }
})().catch((error) => {
  if (error.status === 401) {
    setSignedInState(null);
    return;
  }

  loginMessage.textContent = error.message;
});

renderUploadedDocuments();
renderCapitalActivityRows([]);
