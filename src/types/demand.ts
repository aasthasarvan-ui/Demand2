export type SheetTabId =
  | 'quick_input'
  | 'route_planner'
  | 'fg_pipeline'
  | 'demand_view'
  | 'row_wise'
  | 'all_merged'
  | 'all_individual'
  | 'sap_punch'
  | 'vl06o_reco'
  | 'product_tally'
  | 'demand_archive'
  | 'daily_summary'
  | 'remaining_balance'
  | 'partial_materials'
  | 'dispatch_register'
  | 'ops_radar'
  | 'loading_floor'
  | 'loading_sequence'
  | 'freight_ledger'
  | 'master_sheet'
  | 'self_builder'
  | 'cleaned_data';

export type DispatchChannel = 'STANDARD' | 'POS' | 'OPEN_MARKET' | 'SELF_PICKUP';
export type QuickPlanMode = 'ALL' | DispatchChannel;

export type DeskMode = 'BILLING' | 'GODOWN' | 'GATE';

export type ShortageReasonCode =
  | 'FG_SHORT'
  | 'CREDIT_HOLD'
  | 'TRUCK_FULL'
  | 'PARTY_CANCELLED'
  | 'MANUAL_CUT'
  | 'OTHER';

export type FgDeductionMode = 'UNPUNCHED' | 'ALL_ARCHIVE' | 'NONE';

export interface FgStockItem {
  id: string;
  materialCode: string;
  productDescription: string;
  stockQty: number;
  batchOrLocation?: string;
  updatedAt: string;
}

export type RouteStockStatus = 'FULL_STOCK' | 'PARTIAL_STOCK' | 'NO_STOCK' | 'NO_FG_MASTER';

export interface RoutePlanLine {
  sr: number;
  rowId: string;
  route: string;
  prioritySeq: number;
  salesOrder: string;
  drCode: string;
  agNo: string;
  partyName: string;
  materialCode: string;
  productDescription: string;
  sapOpenQty: number;
  alreadyArchivedQty: number;
  netPendingQty: number;
  fgTotalStock: number | null;
  fgAvailableBeforeLine: number | null;
  allocatedQty: number;
  shortageQty: number;
  fgRemainingAfterLine: number | null;
  unitWeightKg: number;
  allocatedMt: number;
  stockStatus: RouteStockStatus;
  included: boolean;
  channel?: DispatchChannel;
  posCode?: string;
}

export interface RouteMaterialSummary {
  materialCode: string;
  productDescription: string;
  unitWeightKg: number;
  routeDemandQty: number;
  fgTotalStock: number | null;
  fgCommittedOther: number;
  fgAvailableStart: number | null;
  allocatedQty: number;
  shortageQty: number;
  fgEndingBalance: number | null;
}

export interface RouteOverviewSummary {
  route: string;
  orderLineCount: number;
  partyCount: number;
  totalPendingQty: number;
  allocatedQty: number;
  shortageQty: number;
  allocatedMt: number;
  coveragePct: number;
}

export interface RouteTruckTrip {
  tripNo: number;
  parties: Array<{
    agNo: string;
    drCode: string;
    partyName: string;
    qty: number;
    mt: number;
    lineIds: string[];
  }>;
  totalQty: number;
  totalMt: number;
  utilizationPct: number;
}

export interface ManualDemandItemInput {
  productCode: string;
  productDescription: string;
  qty: number;
  lineItemNo?: string;
  plantCode?: string;
}

export interface ManualDemandEntryPayload {
  vehicleNo: string;
  route: string;
  channel: DispatchChannel;
  posCode: string;
  drCode: string;
  agNo: string;
  salesOrder: string;
  partyName: string;
  distributionChannel?: string;
  plantCode?: string;
  items: ManualDemandItemInput[];
  syncToPendingList?: boolean;
}

export interface CleanedOrderRow {
  id: string;
  salesOrder: string;
  lineItemNo?: string;
  drCode: string;
  partyName: string;
  route: string;
  agency: string;
  productCode: string;
  productDescription: string;
  openQuantity: number;
  channel?: DispatchChannel;
  posCode?: string;
  altDrCode?: string;
  orderDate?: string;
  distributionChannel?: string;
  plantCode?: string;
  creditBlock?: string;
  deliveryBlock?: string;
  rejectionReason?: string;
  uom?: string;
  uomConvertedFromMt?: boolean;
  unitRate?: number;
  rateUnit?: 'BAG' | 'MT';
  overdueDays?: number;
  overdueAmount?: number;
  salesman?: string;
  salesManager?: string;
}

export type DemandStatus = 'Planned' | 'SAP Punch Ready' | 'SAP Punched' | 'DEDUCTED';

export interface ArchiveRecord {
  id: string;
  demandId: string;
  dateTime: string; // ISO string
  vehicleNo: string;
  route: string;
  agNo: string;
  drCode: string;
  salesOrder: string;
  partyName: string;
  materialCode: string;
  productDescription: string;
  lineItemNo?: string;
  plantCode?: string;
  qty: number;
  status: DemandStatus | string;
  sapObdNo: string;
  sapBillNo?: string;
  billPrintedAt?: string;
  obdDateIso?: string;
  obdPunchedAt?: string;
  colorCode: string;
  deducted?: boolean;
  channel?: DispatchChannel;
  posCode?: string;
  isManual?: boolean;
  orderDate?: string;
  distributionChannel?: string;
  originalPendingQty?: number;
  shortageReason?: string;
  pendingBatchId?: string;
  pendingBatchSeq?: number;
  pendingBatchLabel?: string;
  unitRate?: number;
  rateUnit?: 'BAG' | 'MT';
  salesman?: string;
  salesManager?: string;
}

export interface PendingUploadBatch {
  batchId: string;
  batchSeq: number;
  fileName: string;
  uploadedAtIso: string;
  source: 'MANUAL' | 'WATCH';
  pendingRowsCount: number;
  pendingTotalBags: number;
}

export interface ArchiveBatchBreakdownItem {
  batchId: string; // '__UNBATCHED__' for earlier/manual entries without a batch tag
  batchSeq: number; // 0 for unbatched, 1..N for upload batches
  label: string;
  fileName: string;
  uploadedAtIso: string;
  source: 'MANUAL' | 'WATCH' | 'UNBATCHED';
  pendingFileBags: number;
  demandsCount: number;
  archivedBags: number;
  archivedMt: number;
  punchedBags: number;
  unpunchedBags: number;
}

export interface ArchiveBatchBreakdownSummary {
  items: ArchiveBatchBreakdownItem[];
  totalDemandsCount: number;
  totalArchivedBags: number;
  totalArchivedMt: number;
  totalPunchedBags: number;
  totalUnpunchedBags: number;
}

export type DockStageId = 'PLANNED' | 'GATE_IN' | 'LOADING' | 'KANTA' | 'OUT';

export interface DemandLogisticsMeta {
  driverName: string;
  driverMobile: string;
  transporterName: string;
  lrChallanNo: string;
  truckCapacityMt: number; // 0 = no limit selected
  maxBags?: number; // 0 or undefined = no bag body limit
  kantaNetMt?: number; // Actual weighbridge net weight in MT
  kantaSlipNo?: string;
  dockStage?: DockStageId;
  stageUpdatedAt?: string;
  holdForMillBatch?: boolean;
  holdMillEta?: string;
  freightAmount?: number;
  freightMode?: 'FIXED' | 'PER_MT' | 'PER_BAG';
  freightRate?: number;
  detentionHours?: number;
  detentionCharge?: number;
  freightAdjustment?: number;
  freightSettlementStatus?: 'PENDING' | 'APPROVED' | 'SETTLED';
  freightBillNo?: string;
  varianceReason?: string;
  varianceNote?: string;
  loadedChecklist?: Record<string, boolean>;
  loadingStartedAt?: string;
  kantaOverrideReason?: string;
  remarks?: string;
  isLocked?: boolean;
  lockedAt?: string;
  lockedReason?: string;
  customValues?: Record<string, string>;
  carryForwardStatus?: 'ACTIVE' | 'POSTPONED_HOLD' | 'CARRY_FORWARD' | 'CLEARED_NEXT_DAY';
  postponedFromDate?: string;
  carryForwardReason?: string;
  clearedDateIso?: string;
  clearedIntoDemandId?: string;
  // POD & Transit Shortage / Return Tracking
  podStatus?: PodStatus;
  podReceivedAt?: string;
  podShortageBags?: number;
  podReturnBags?: number;
  podNote?: string;
  // Transporter Billing: TDS & Payment Ref / UTR
  freightTdsPct?: number;
  freightTdsAmount?: number;
  freightPaidAmount?: number;
  paymentUtrNo?: string;
  paymentDateIso?: string;
  // Permanent identity of variants that were SHORT (minus) when this demand was created
  createdShortVariants?: CreatedShortVariantSnapshot[];
  // Sales orders skipped by VL01N SAP bot on Office PC (synced across PC & Phone)
  botSkippedSos?: Record<string, { reason?: string; at?: string }>;
}

export interface CreatedShortVariantSnapshot {
  materialCode: string;
  productDescription: string;
  demandQty: number;
  availQty: number;
  shortQty: number;
  recordedAt: string;
}

export interface MatrixWeightSummary {
  totalBags: number;
  totalKg: number;
  totalMt: number;
  capacityMt: number;
  isOverloaded: boolean;
  overloadMt: number;
  utilizationPct: number;
  detectedProductCount: number;
  fallbackProductCount: number;
}

export interface ProductTallyVehicleSplit {
  vehicleNo: string;
  qty: number;
}

export interface ProductTallyRow {
  sr: number;
  materialCode: string;
  productDescription: string;
  unitWeightKg: number;
  weightDetected: boolean;
  totalQty: number;
  totalMt: number;
  vehicleCount: number;
  vehicleBreakdown: ProductTallyVehicleSplit[];
}

export interface ProductColumn {
  key: string; // UPPER(matCode)||UPPER(matDesc)
  materialCode: string;
  productDescription: string;
}

export interface DemandMatrixRow {
  orderKey: string;
  seqIdx: number;
  demandId?: string;
  vehicleNo: string;
  route: string;
  agNo: string;
  drCode: string;
  salesOrder: string;
  partyName: string;
  colorCode?: string;
  quantities: Record<string, number>; // prodKey -> qty
  lineItemNos?: Record<string, string>; // prodKey -> SAP Sales Order Item No (e.g. '10', '20')
  plantCodes?: Record<string, string>; // prodKey -> SAP Delivering Plant Code (e.g. '1001', '1002')
  multiSoCount: number;
  multiSoList: string[];
  channel?: DispatchChannel;
  posCode?: string;
  isManual?: boolean;
  orderDate?: string;
  distributionChannel?: string;
  plantCode?: string;
  originalQuantities?: Record<string, number>;
  unitRates?: Record<string, number>;
  rateUnits?: Record<string, 'BAG' | 'MT'>;
  salesman?: string;
  salesManager?: string;
}

export interface DemandMatrixData {
  demandId: string;
  colorCode: string;
  vehicleNo: string;
  route: string;
  dateTime: string;
  isMultiDemand: boolean;
  planChannel?: DispatchChannel;
  posCode?: string;
  products: ProductColumn[];
  rows: DemandMatrixRow[];
}

export interface OverQtyInfo {
  demandQty: number;
  openAvail: number;
}

export interface SapPunchLine {
  sr: number;
  vehicleNo: string;
  route: string;
  agNo: string;
  drCode: string;
  salesOrder: string;
  lineItemNo?: string;
  plantCode?: string;
  distributionChannel?: string;
  materialCode: string;
  productDescription: string;
  dispatchQty: number;
  channel?: DispatchChannel;
  posCode?: string;
}

export interface RowWiseDemandLine {
  sr: number;
  demandId: string;
  colorCode: string;
  dateTime: string;
  vehicleNo: string;
  route: string;
  agNo: string;
  drCode: string;
  salesOrder: string;
  orderDate?: string;
  lineItemNo?: string;
  plantCode?: string;
  distributionChannel?: string;
  partyName: string;
  materialCode: string;
  productDescription: string;
  qty: number;
  status: string;
  sapObdNo: string;
  sapBillNo?: string;
  channel?: DispatchChannel;
  posCode?: string;
  isManual?: boolean;
  salesman?: string;
  salesManager?: string;
}

export interface VehicleSummaryRow {
  sr: number;
  vehicleNo: string;
  colorCodes: string[];
  demandsCount: number;
  routes: string[];
  totalQty: number;
  totalMt: number;
  status: string;
  sapObdNo: string;
}

export interface RemainingBalanceRow {
  sr: number;
  route: string;
  drCode: string;
  salesOrder: string;
  partyName: string;
  materialCode: string;
  productDescription: string;
  sapOpenQty: number;
  archivedPlannedQty: number;
  remainingBalance: number;
  alert: 'OVER PLANNED!' | 'FULLY PLANNED' | 'BALANCE AVAILABLE';
}

export interface DemandSummaryItem {
  demandId: string;
  vehicleNo: string;
  route: string;
  dateTime: string;
  colorCode: string;
  totalQty: number;
  rowCount: number;
  status: string;
  sapObdNo: string;
  planChannel?: DispatchChannel;
  posCode?: string;
  pendingBatchId?: string;
  pendingBatchSeq?: number;
  pendingBatchLabel?: string;
}

export interface ArchiveBackupSnapshot {
  id: string;
  name: string;
  createdAt: string;
  recordCount: number;
  demandCount: number;
  records: ArchiveRecord[];
}

export interface CloudWorkspaceInfo {
  workspaceId: string;
  name: string;
  joinCode: string;
  ownerId: string;
  memberCount: number;
  lastSyncedBy: string;
  updatedAtIso: string;
}

export interface ToastNotice {
  id: string;
  type: 'success' | 'info' | 'warning' | 'error';
  title: string;
  message: string;
}

export interface ManualExcelProductCol {
  colIndex: number;
  colLetter: string;
  materialCode: string;
  productDescription: string;
  rawHeader: string;
  mappedToCustomFeedFg500014: boolean;
  totalQty: number;
}

export interface ManualExcelParsedRow {
  id: string;
  rowNumber: number;
  sr: string;
  vehicleNo: string;
  route: string;
  agNo: string;
  drCode: string;
  salesOrder: string;
  partyName: string;
  posCode: string;
  plantCode?: string;
  remark: string;
  /** Keyed by canonical ProductColumn key `${materialCode.toUpperCase()}||${productDescription.toUpperCase()}` */
  quantities: Record<string, number>;
  rowTotal: number;
  fileTotalColVal: number | null;
  included: boolean;
  autoMatchedFromPending?: boolean;
}

export interface ManualExcelSheetParseResult {
  sheetName: string;
  format: 'matrix' | 'row_wise';
  detectedVehicleNo: string;
  detectedRoute: string;
  hasDrCodeCol: boolean;
  hasPartyNameCol: boolean;
  hasTotalCol: boolean;
  totalColLetter: string;
  customFeedColLetters: string[];
  productColumns: ManualExcelProductCol[];
  rows: ManualExcelParsedRow[];
  warnings: string[];
}

export interface ManualExcelWorkbookParseResult {
  fileName: string;
  sheetNames: string[];
  sheets: Record<string, ManualExcelSheetParseResult>;
  defaultSheetName: string;
}

export interface VariantShortageInfo {
  materialCode: string;
  productDescription: string;
  unitWeightKg: number;
  demandQty: number;
  fgTotalStock: number | null;
  fgOpeningStock?: number | null;
  fgProducedToday?: number;
  fgCommittedOther: number;
  fgAvailableForDemand: number | null;
  fgNetBalance?: number | null;
  shortageQty: number;
  isShort: boolean;
  pipelineQty?: number;
  pipelineNextEta?: string;
  coveredByPipelineQty?: number;
  trueNetDeficitQty?: number;
}

export interface PreDemandLineOverride {
  included: boolean;
  qty?: number;
  deleted?: boolean;
}

export interface QuickInputPreviewOrderLine {
  lineId: string;
  seqIdx: number;
  token: string;
  drCode: string;
  agNo: string;
  posCode?: string;
  partyName: string;
  route: string;
  salesOrder: string;
  lineItemNo?: string;
  orderDate?: string;
  plantCode?: string;
  distributionChannel?: string;
  materialCode: string;
  productDescription: string;
  unitWeightKg: number;
  maxAvailQty: number;
  effectiveQty: number;
  included: boolean;
  deleted?: boolean;
  channel: DispatchChannel;
}

export interface QuickInputPreviewResult {
  tokenCount: number;
  matchedPartiesCount: number;
  matchedOrderLines: number;
  totalQty: number;
  totalMt: number;
  unmatchedTokens: string[];
  variantBreakdown: VariantShortageInfo[];
  shortVariantCount: number;
  totalShortQty: number;
  plantBreakdown?: Array<{ plantCode: string; qty: number }>;
  distChannelBreakdown?: Array<{ distChannel: string; qty: number }>;
  orderLines?: QuickInputPreviewOrderLine[];
}

export type QuickInputTokenStatus =
  | 'READY'
  | 'ALREADY_PLANNED'
  | 'FILTERED_OUT'
  | 'NOT_FOUND';

export interface QuickInputTokenDiagnostic {
  token: string;
  status: QuickInputTokenStatus;
  matchedPartyName?: string;
  matchedDrCode?: string;
  matchedRoute?: string;
  matchedSalesOrders: string[];
  matchedOrderDates: string[];
  sapOpenQty: number;
  plannedQty: number;
  availableQty: number;
  plannedInVehicles: Array<{ vehicleNo: string; demandId: string; qty: number }>;
  blockedReasons: string[];
}

export interface PartialMaterialRow {
  sr: number;
  recordId?: string;
  demandId: string;
  colorCode: string;
  dateTime: string;
  vehicleNo: string;
  route: string;
  agNo: string;
  drCode: string;
  salesOrder: string;
  partyName: string;
  materialCode: string;
  productDescription: string;
  originalPendingQty: number;
  plannedQty: number;
  reducedQty: number;
  shortagePct: number;
  reason: string;
  status: string;
  channel?: DispatchChannel;
}

export interface PartialMaterialSummary {
  materialCode: string;
  productDescription: string;
  affectedLines: number;
  totalOriginalQty: number;
  totalPlannedQty: number;
  totalReducedQty: number;
}

export type RegisterLineStatus = 'DISPATCHED' | 'PLANNED' | 'PENDING';

export interface DispatchRegisterDetailRow {
  sr: number;
  route: string;
  distributionLabel: string;
  channel: DispatchChannel;
  orderDate: string; // YYYY-MM-DD or ''
  dispatchDate: string; // YYYY-MM-DD or ''
  tatDays: number | null;
  vehicleNo: string;
  demandId: string;
  colorCode: string;
  sapObdNo: string;
  drCode: string;
  agNo: string;
  salesOrder: string;
  partyName: string;
  materialCode: string;
  productDescription: string;
  orderQty: number;
  dispatchedQty: number;
  pendingQty: number;
  orderMt: number;
  dispatchedMt: number;
  pendingMt: number;
  registerStatus: RegisterLineStatus;
  demandStatus: string;
}

export interface DispatchRegisterSummaryRow {
  groupKey: string;
  route: string;
  distributionLabel: string;
  orderLineCount: number;
  demandCount: number;
  vehicleCount: number;
  totalOrderQty: number;
  dispatchedQty: number;
  pendingQty: number;
  totalOrderMt: number;
  dispatchedMt: number;
  pendingMt: number;
  dispatchPct: number;
  avgTatDays: number | null;
}

export interface DispatchRegisterDateTrend {
  date: string; // YYYY-MM-DD
  ordersCreatedQty: number;
  dispatchedQty: number;
  dispatchedMt: number;
  vehicleCount: number;
}

export type AgeingBucketId = '0_1' | '2_3' | '4_7' | '7_PLUS' | 'NO_DATE';

export interface DispatchAgeingBucket {
  bucketId: AgeingBucketId;
  label: string;
  orderCount: number;
  rowCount: number;
  pendingQty: number;
  pendingMt: number;
}

export interface DispatchRegisterResult {
  totalOrderQty: number;
  totalDispatchedQty: number;
  totalPendingQty: number;
  totalOrderMt: number;
  totalDispatchedMt: number;
  totalPendingMt: number;
  overallDispatchPct: number;
  totalVehicles: number;
  totalDemands: number;
  avgTatDays: number | null;
  ageingSummary: DispatchAgeingBucket[];
  routeSummary: DispatchRegisterSummaryRow[];
  distributionSummary: DispatchRegisterSummaryRow[];
  routeDistributionSummary: DispatchRegisterSummaryRow[];
  dateTrends: DispatchRegisterDateTrend[];
  details: DispatchRegisterDetailRow[];
}

/* =========================================================
   LIVE FG PRODUCTION, MILL PIPELINE & SMART OPS HUB TYPES
   ========================================================= */

export interface FgProductionReceipt {
  id: string;
  dateIso: string; // YYYY-MM-DD
  createdAt: string; // ISO
  materialCode: string;
  productDescription: string;
  producedQty: number;
  batchRef: string;
  millLine: string;
  note?: string;
  source: 'MANUAL' | 'PIPELINE';
  pipelineBatchId?: string;
}

export type MillPipelineStatus = 'SCHEDULED' | 'MILLING' | 'READY' | 'CANCELLED';

export interface MillPipelineBatch {
  id: string;
  materialCode: string;
  productDescription: string;
  expectedQty: number;
  receivedQty: number;
  etaTime: string; // e.g. "14:30" or "Shift-2"
  millLine: string; // e.g. "Mill-1"
  batchRef: string;
  status: MillPipelineStatus;
  note?: string;
  createdAt: string;
}

export interface LiveFgBalanceRow {
  materialCode: string;
  productDescription: string;
  sloc: string;
  openingStock: number;
  producedToday: number;
  livePhysicalStock: number;
  committedQty: number;
  otherCommittedQty: number;
  currentDemandQty: number;
  availForCurrentDemand: number;
  balanceAfterCurrentDemand: number;
  currentDemandShortQty: number;
  readyAvailable: number;
  pendingDemandAll: number;
  pipelineExpected: number;
  pipelineNextEta: string;
  projectedAfterPipeline: number;
  deficitNow: number;
  deficitAfterPipeline: number;
}

export type AgencyRuleStatus = 'NORMAL' | 'HOLD' | 'PRIORITY';

export interface AgencyRule {
  drCode: string;
  partyName?: string;
  status: AgencyRuleStatus;
  note: string;
  updatedAt: string;
}

export interface VehicleDirectoryEntry {
  id: string;
  vehicleNo: string;
  transporterName: string;
  driverName: string;
  driverMobile: string;
  defaultCapacityMt: number;
  maxBags: number;
  freightRate: number;
  freightMode: 'FIXED' | 'PER_MT' | 'PER_BAG';
  isBlacklisted?: boolean;
  holdReason?: string;
  rcExpiryIso?: string;
  insuranceExpiryIso?: string;
  fitnessExpiryIso?: string;
  permitExpiryIso?: string;
  driverLicenseExpiryIso?: string;
}

export interface PartyRouteMasterEntry {
  id: string;
  drCode: string;
  agNo: string;
  partyName: string;
  route: string;
  defaultChannel: DispatchChannel;
  posCode: string;
  defaultVehicleNo: string;
  status: AgencyRuleStatus;
  creditNote: string;
  salesman?: string;
  salesManager?: string;
  updatedAt: string;
}

export interface SkuSubstituteRule {
  id: string;
  materialCode: string;
  altMaterialCode: string;
  altDescription: string;
  note: string;
}

export interface AdjacentRoutePair {
  id: string;
  routeA: string;
  routeB: string;
  note: string;
}

export interface MilkRunTemplate {
  id: string;
  name: string;
  route: string;
  vehicleNo: string;
  capacityMt: number;
  maxBags: number;
  partyTokens: string[];
  createdAt: string;
}

export interface DispatchActivityEntry {
  id: string;
  timestampIso: string;
  type:
    | 'DEMAND_CREATED'
    | 'DEMAND_EDITED'
    | 'DEMAND_SPLIT'
    | 'DEMAND_DELETED'
    | 'OBD_PUNCHED'
    | 'PRODUCTION_ADDED'
    | 'PIPELINE_UPDATED'
    | 'PENDING_UPLOADED'
    | 'STAGE_UPDATED'
    | 'STOCK_BORROWED'
    | 'MANUAL_SO_CLEAN'
    | 'PENDING_RESET'
    | 'UNDO_ACTION'
    | 'BATCH_MULTI_TRUCK'
    | 'DAY_CLOSE_LOCKED';
  title: string;
  detail: string;
}

export interface PendingOrderBaselineItem {
  key: string;
  salesOrder: string;
  drCode: string;
  partyName: string;
  route: string;
  materialCode: string;
  productDescription: string;
  openQuantity: number;
  lineItemNo?: string;
}

export interface PendingDiffChangeItem {
  kind: 'ADDED' | 'REMOVED' | 'INCREASED' | 'DECREASED';
  salesOrder: string;
  drCode: string;
  partyName: string;
  route: string;
  materialCode: string;
  productDescription: string;
  prevQty: number;
  newQty: number;
  deltaQty: number;
}

export interface PendingDiffSummary {
  comparedAtIso: string;
  fileName: string;
  addedCount: number;
  removedCount: number;
  changedCount: number;
  addedQty: number;
  removedQty: number;
  netDeltaQty: number;
  items: PendingDiffChangeItem[];
}

export interface FgDiffChangeItem {
  kind: 'ADDED' | 'REMOVED' | 'INCREASED' | 'DECREASED';
  materialCode: string;
  productDescription: string;
  prevQty: number;
  newQty: number;
  deltaQty: number;
  batchOrLocation?: string;
}

export interface FgDiffSummary {
  comparedAtIso: string;
  fileTimestampIso: string;
  fileName: string;
  prevTotalBags: number;
  newTotalBags: number;
  netDeltaBags: number;
  addedSkuCount: number;
  removedSkuCount: number;
  increasedCount: number;
  decreasedCount: number;
  skippedOtherPlantCount?: number;
  skippedOtherSlocCount?: number;
  items: FgDiffChangeItem[];
}

export type GateQueueStatus = 'WAITING' | 'ASSIGNED' | 'LEFT';

export interface GateQueueEntry {
  id: string;
  tokenNo: number;
  vehicleNo: string;
  transporterName: string;
  driverName: string;
  driverMobile: string;
  capacityMt: number;
  preferredRoute: string;
  reportedAtIso: string;
  status: GateQueueStatus;
  assignedDemandId?: string;
  notes?: string;
}

export interface MonthlyMisRouteRow {
  route: string;
  demandsCount: number;
  vehiclesCount: number;
  totalBags: number;
  plannedMt: number;
  kantaMt: number;
  sharePct: number;
}

export interface MonthlyMisTransporterRow {
  transporterName: string;
  tripsCount: number;
  vehiclesCount: number;
  totalBags: number;
  plannedMt: number;
  kantaMt: number;
  baseFreight: number;
  detentionCharge: number;
  freightAdjustment: number;
  netPayable: number;
  settledAmount: number;
  pendingAmount: number;
}

export interface MonthlyMisPartyRow {
  drCode: string;
  agNo: string;
  partyName: string;
  route: string;
  demandsCount: number;
  totalBags: number;
  totalMt: number;
  sharePct: number;
  creditBlock?: string;
  overdueDays?: number;
}

export interface MonthlyMisReport {
  monthKey: string;
  monthLabel: string;
  availableMonths: string[];
  totalDemands: number;
  totalVehicles: number;
  totalParties: number;
  totalBags: number;
  totalPlannedMt: number;
  totalKantaMt: number;
  sapPunchedCount: number;
  gateOutCount: number;
  totalBaseFreight: number;
  totalDetention: number;
  totalAdjustment: number;
  totalNetPayable: number;
  settledAmount: number;
  pendingAmount: number;
  routes: MonthlyMisRouteRow[];
  transporters: MonthlyMisTransporterRow[];
  parties: MonthlyMisPartyRow[];
}

export type StampShape = 'round' | 'rect';

export interface WorkspaceStampStyle {
  shape: StampShape;
  topText: string;
  centerText: string;
  bottomText: string;
  inkColor: string;
}

export interface WorkspaceBrandingConfig {
  appName: string;
  companyLegalName: string;
  tagline: string;
  gstin: string;
  address: string;
  phone: string;
  email: string;
  bankName: string;
  bankAccountNo: string;
  bankIfsc: string;
  upiId: string;
  invoicePrefix: string;
  challanPrefix: string;
  nextInvoiceSeq: number;
  nextChallanSeq: number;
  signatoryName: string;
  signatoryDesignation: string;
  signatureDataUrl: string;
  stampDataUrl: string;
  stampStyle: WorkspaceStampStyle;
  showStampOnDemand: boolean;
  showStampOnChallan: boolean;
  showStampOnBilling: boolean;
  showStampOnThermal: boolean;
}

export interface BillingSkuRateEntry {
  rate: number;
  rateUnit: 'BAG' | 'MT';
  hsnCode: string;
  gstPct: number;
}

export interface PartyBillingDetailEntry {
  address: string;
  gstin: string;
  placeOfSupply: string;
}

export interface WorkspaceOpsConfig {
  productionReceipts: FgProductionReceipt[];
  millPipeline: MillPipelineBatch[];
  agencyRules: Record<string, AgencyRule>;
  vehicleDirectory: VehicleDirectoryEntry[];
  skuSubstitutes: SkuSubstituteRule[];
  materialSlocs: Record<string, string>;
  adjacentRoutePairs: AdjacentRoutePair[];
  milkRunTemplates: MilkRunTemplate[];
  activityLog: DispatchActivityEntry[];
  gateQueue?: GateQueueEntry[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  supervisorPin?: string;
  fgBaselineAt?: string;
  openingFgSnapshotBags?: number;
  openingFgSnapshotAt?: string;
  branding?: WorkspaceBrandingConfig;
  billingSkuRates?: Record<string, BillingSkuRateEntry>;
  partyBillingDetails?: Record<string, PartyBillingDetailEntry>;
  customBuilder?: CustomBuilderConfig;
  routeRateCards?: RouteFreightRateCard[];
}

export type CustomDemandFieldType = 'text' | 'number' | 'date' | 'select' | 'checkbox';

export interface CustomDemandFieldDef {
  id: string;
  label: string;
  type: CustomDemandFieldType;
  options?: string[];
  defaultValue?: string;
  placeholder?: string;
  showOnDemandHeader: boolean;
  showInWhatsApp: boolean;
  showInReports: boolean;
  enabled: boolean;
}

export type CustomRuleMetric =
  | 'TOTAL_MT'
  | 'TOTAL_BAGS'
  | 'UTILIZATION_PCT'
  | 'PARTY_COUNT'
  | 'MISSING_DRIVER'
  | 'MISSING_OBD'
  | 'CUSTOM_FIELD';

export type CustomRuleOperator = 'GT' | 'LT' | 'EQ' | 'CONTAINS' | 'IS_EMPTY';

export type CustomRuleSeverity = 'warn' | 'block' | 'info';

export interface CustomDispatchRule {
  id: string;
  name: string;
  metric: CustomRuleMetric;
  customFieldId?: string;
  operator: CustomRuleOperator;
  value: string;
  severity: CustomRuleSeverity;
  message: string;
  enabled: boolean;
}

export type CustomTemplateChannel = 'whatsapp' | 'driver' | 'party' | 'office';

export interface CustomMessageTemplate {
  id: string;
  name: string;
  channel: CustomTemplateChannel;
  body: string;
  enabled: boolean;
}

export type CustomReportDataset = 'ARCHIVE_DEMANDS' | 'PENDING_ORDERS' | 'FG_STOCK';

export type CustomReportGroupBy = 'NONE' | 'ROUTE' | 'VEHICLE' | 'PARTY' | 'SKU';

export interface CustomReportViewDef {
  id: string;
  name: string;
  dataset: CustomReportDataset;
  routeFilter: string;
  statusFilter: string;
  searchKeyword: string;
  minBags?: number;
  minMt?: number;
  groupBy: CustomReportGroupBy;
  formulaLabel?: string;
  formulaExpr?: string;
  enabled: boolean;
}

export interface CustomBuilderConfig {
  customFields: CustomDemandFieldDef[];
  customRules: CustomDispatchRule[];
  customTemplates: CustomMessageTemplate[];
  customReports: CustomReportViewDef[];
}

export interface ReverseLoadingStop {
  loadStep: number; // 1 = load FIRST (deepest inside truck)
  dropStopNo: number; // N down to 1
  agNo: string;
  drCode: string;
  partyName: string;
  route: string;
  salesOrder: string;
  totalBags: number;
  totalMt: number;
  slocGroups: Array<{
    sloc: string;
    items: Array<{
      materialCode: string;
      productDescription: string;
      qty: number;
      batchOrLocation?: string;
      fifoNote?: string;
    }>;
  }>;
}

export interface MultiTruckPackPlan {
  truckIndex: number;
  suggestedVehicleNo: string;
  targetCapacityMt: number;
  plannedMt: number;
  plannedBags: number;
  utilizationPct: number;
  routeLabel: string;
  rowsCount: number;
  lines: RoutePlanLine[];
}

export interface RouteStarvationRow {
  route: string;
  pendingQty: number;
  pendingMt: number;
  partyCount: number;
  lastDispatchIso: string | null;
  daysSinceDispatch: number | null;
}

export interface DealerAnomalyItem {
  drCode: string;
  partyName: string;
  route: string;
  kind: 'SPIKE' | 'SILENT';
  avgOrderQty: number;
  currentPendingQty: number;
  daysSinceLastDispatch: number | null;
  note: string;
}

export interface TruckDowngradePreview {
  targetCapMt: number;
  targetMaxBags: number;
  currentMt: number;
  currentBags: number;
  keptMt: number;
  keptBags: number;
  movedMt: number;
  movedBags: number;
  movedRowIndices: number[];
  movedParties: Array<{
    rowIndex: number;
    agNo: string;
    drCode: string;
    partyName: string;
    qty: number;
    mt: number;
  }>;
}

export interface SapBillingExcelLine {
  rowNum: number;
  obdNo: string;
  salesOrder: string;
  drCode: string;
  materialCode: string;
  productDescription: string;
  billedQty: number;
  vehicleNo: string;
  partyName?: string;
  route?: string;
  docDateIso?: string;
  plantCode?: string;
  agNo?: string;
  posCode?: string;
  distributionChannel?: string;
  /** Optional SAP Delivery Item / POSNR (used to avoid double-counting main item 10 + batch split 900001) */
  itemNo?: string;
  /** Optional Billing / Goods Movement status token (e.g. A, B, C, Cancelled, Billed) */
  statusFlag?: string;
  /** Optional map of column index -> parsed numeric value so user can switch qty column without re-uploading */
  numericByCol?: Record<number, number>;
  salesman?: string;
  salesManager?: string;
}

export interface SapUnmatchedDemandGroup {
  groupKey: string;
  vehicleNo: string;
  route: string;
  obdNos: string[];
  docDateIso: string;
  tripIndex?: number;
  tripLabel?: string;
  rows: SapBillingExcelLine[];
  totalBags: number;
  totalMt: number;
  partyPreview: string;
  hasFg500014N: boolean;
  /** When an earlier demand on the same vehicle already contains these agencies, suggest merging instead of creating a duplicate demand */
  existingMatchDemand?: {
    demandId: string;
    vehicleNo: string;
    colorCode: string;
    dateIso: string;
    existingBags: number;
    matchedAgencyCount: number;
    totalGroupAgencies: number;
    existingObdNo: string;
    matchReason: string;
  };
}

export interface SapBillingColumnOption {
  colIndex: number;
  header: string;
  sampleTotal: number;
}

export interface SapBillingMatchedLineObd {
  salesOrder: string;
  drCode: string;
  materialCode: string;
  obdNo: string;
  obdDateIso?: string;
  plantCode?: string;
}

export interface SapBillingPlantSyncItem {
  demandId?: string;
  salesOrder?: string;
  drCode?: string;
  materialCode?: string;
  plantCode: string;
}

export interface SapBillingDemandMatch {
  demandId: string;
  demandDateIso?: string;
  vehicleNo: string;
  colorCode: string;
  route: string;
  currentStatus: string;
  existingObdNo: string;
  suggestedObdNos: string[];
  suggestedObdDateIso?: string;
  matchedLines: number;
  totalLines: number;
  plannedQty: number;
  sapBilledQty: number;
  hasMismatch: boolean;
  needsObdUpdate?: boolean;
  isFromBackup?: boolean;
  /** Per-line OBD mapping so partial/staggered billing only marks matched agencies and leaves unbilled agencies open for later OBDs */
  matchedLineObds?: SapBillingMatchedLineObd[];
}

export interface SapBillingQtyMismatch {
  demandId: string;
  demandDateIso?: string;
  vehicleNo: string;
  colorCode: string;
  salesOrder: string;
  drCode: string;
  partyName: string;
  materialCode: string;
  productDescription: string;
  plannedQty: number;
  sapBilledQty: number;
  diffQty: number;
  obdNo: string;
  plantCode?: string;
  isFromBackup?: boolean;
  isExtraUnplanned?: boolean;
  /** Excel row numbers & qty trace showing how SAP Billed Qty was summed */
  matchedRowDetails?: string;
}

export type SapBillingRecoCategory =
  | 'TODAY_OBD_TODAY'
  | 'CARRY_FWD_OBD_TODAY'
  | 'CARRY_FWD_NEXT_DAY'
  | 'OLDER_OBD_EARLIER'
  | 'OLDER_STILL_OPEN'
  | 'SAP_OBD_ABSENT_IN_FILE';

export interface SapBillingDateDemandRow {
  demandId: string;
  demandDateIso: string;
  obdDateIso?: string;
  recoCategory?: SapBillingRecoCategory;
  isToday: boolean;
  isBackdate: boolean;
  vehicleNo: string;
  colorCode: string;
  route: string;
  status: string;
  existingObdNo: string;
  suggestedObdNos: string[];
  vl06oMatched: boolean;
  alreadyObdEarlier?: boolean;
  sapAutoObdAbsent?: boolean;
  obdPunchedNotInFile?: boolean;
  matchedLines: number;
  totalLines: number;
  plannedBags: number;
  sapBilledBags: number;
  diffBags: number;
  unbilledGapBags: number;
  hasMismatch: boolean;
}

export interface SapBillingDateBucket {
  dateIso: string;
  label: string;
  isToday: boolean;
  isBackdate: boolean;
  totalDemands: number;
  vl06oMatchedDemands: number;
  priorObdDemands?: number;
  absentSapAutoDemands?: number;
  vl06oPendingDemands: number;
  plannedBags: number;
  sapBilledBags: number;
  diffBags: number;
  unbilledGapBags: number;
  mismatchDemands: number;
}

export interface SapBillingDateSummarySheet {
  todayIso: string;
  recoDateIso: string;
  todayBucket: SapBillingDateBucket;
  todayObdToday: {
    demandsCount: number;
    plannedBags: number;
    sapBilledBags: number;
  };
  carryFwdObdToday: {
    demandsCount: number;
    plannedBags: number;
    sapBilledBags: number;
  };
  totalObdToday: {
    demandsCount: number;
    sapBilledBags: number;
  };
  carryFwdNextDay: {
    demandsCount: number;
    plannedBags: number;
    unbilledGapBags: number;
    partialCutBags: number;
    demandIds: string[];
  };
  backdateTotals: {
    datesCount: number;
    totalDemands: number;
    vl06oMatchedDemands: number;
    vl06oPendingDemands: number;
    plannedBags: number;
    sapBilledBags: number;
    diffBags: number;
    unbilledGapBags: number;
    mismatchDemands: number;
  };
  grandTotals: {
    totalDemands: number;
    vl06oMatchedDemands: number;
    vl06oPendingDemands: number;
    plannedBags: number;
    sapBilledBags: number;
    diffBags: number;
    unbilledGapBags: number;
    mismatchDemands: number;
  };
  earlierUnmatchedSummary?: {
    linesCount: number;
    bagsCount: number;
    obdsCount: number;
  };
  dateBuckets: SapBillingDateBucket[];
  demandRows: SapBillingDateDemandRow[];
}

export type SapBillingLineAuditStatus =
  | 'MATCHED_EXACT'
  | 'MATCHED_ATP_SPLIT'
  | 'SKU_VARIANT_SWAP'
  | 'SHORT_BILLED'
  | 'OVER_BILLED'
  | 'UNBILLED_LINE'
  | 'NO_SAP_MATCH'
  | 'EXTRA_UNPLANNED_SAP';

export interface SapBillingLineAuditRow {
  auditId: string;
  source: 'DEMAND_LINE' | 'UNPLANNED_SAP';
  auditStatus: SapBillingLineAuditStatus;
  demandId: string;
  colorCode: string;
  demandDateIso: string;
  route: string;
  vehicleNo: string;
  sapVehicleNo: string;
  vehicleMismatch: boolean;
  salesOrder: string;
  drCode: string;
  agNo: string;
  partyName: string;
  materialCode: string;
  sapMaterialCode: string;
  productDescription: string;
  plannedQty: number;
  sapBilledQty: number;
  diffQty: number;
  obdNo: string;
  obdDateIso?: string;
  obdCount: number;
  matchedRowDetails?: string;
  diagnosisReason: string;
  isIssue: boolean;
  plantCode?: string;
  plannedPlantCode?: string;
  sapPlantCode?: string;
  plantMismatch?: boolean;
  isSapAutoAbsent?: boolean;
  isPriorObdNotInFile?: boolean;
  distributionChannel?: string;
  salesman?: string;
  salesManager?: string;
}

export interface SapBillingAuditSummary {
  totalAuditRows: number;
  matchedExactCount: number;
  atpSplitCount: number;
  variantSwapCount: number;
  shortBilledCount: number;
  overBilledCount: number;
  unbilledLineInBilledTruckCount: number;
  noSapMatchTruckCount: number;
  activeNoSapMatchTruckCount?: number;
  nonIssueNoSapCount?: number;
  extraUnplannedSapCount: number;
  vehicleMismatchCount: number;
  plantMismatchCount?: number;
  totalPlannedBags: number;
  totalMatchedSapBags: number;
  totalShortBags: number;
  totalOverBags: number;
  totalUnbilledBags: number;
  totalExtraSapBags: number;
  suspectedMistakes: string[];
}

export interface SapBillingReconcileResult {
  fileName: string;
  totalSapRows: number;
  demandMatches: SapBillingDemandMatch[];
  readyToPunchCount: number;
  mismatches: SapBillingQtyMismatch[];
  unmatchedSapRows: SapBillingExcelLine[];
  earlierDateUnmatchedCount?: number;
  earlierDateUnmatchedBags?: number;
  detectedQtyHeader?: string;
  detectedSoHeader?: string;
  detectedObdHeader?: string;
  detectedMatHeader?: string;
  vl06oPlantOverride?: string;
  dateSummary?: SapBillingDateSummarySheet;
  lineAuditRows?: SapBillingLineAuditRow[];
  auditSummary?: SapBillingAuditSummary;
}

export interface PersistedSapBillingParsedPayload {
  lines: SapBillingExcelLine[];
  fileName: string;
  detectedSoHeader: string;
  detectedObdHeader: string;
  detectedMatHeader: string;
  detectedDrHeader: string;
  detectedVehHeader: string;
  detectedPartyHeader: string;
  detectedDateHeader: string;
  detectedRouteHeader: string;
  detectedAgHeader: string;
  detectedPosHeader: string;
  detectedPlantHeader: string;
  detectedHeaders: string[];
  qtyColumnOptions: SapBillingColumnOption[];
}

export interface PersistedSapBillingRecoSnapshot {
  id: string;
  savedAtIso: string;
  source: 'WATCH' | 'MANUAL';
  fileName: string;
  recoDateIso: string;
  selectedQtyCol: number;
  vl06oPlantOverride?: string;
  autoPunchedCount: number;
  autoCreatedCount: number;
  parsedPayload: PersistedSapBillingParsedPayload;
  result: SapBillingReconcileResult;
}

export type PodStatus = 'PENDING' | 'RECEIVED' | 'SHORTAGE' | 'RETURNED';

export interface RouteFreightRateCard {
  id: string;
  route: string;
  rate: number;
  rateUnit: 'PER_MT' | 'PER_BAG' | 'FIXED';
  maxOverRatePct?: number;
  note?: string;
  updatedAt: string;
}

export type UserRolePreset =
  | 'FULL_ADMIN'
  | 'DISPATCH_PLANNER'
  | 'SAP_OPERATOR'
  | 'LOADING_SUPERVISOR'
  | 'ACCOUNTS_FREIGHT';

export interface DailyAuditIssue {
  id: string;
  severity: 'error' | 'warning' | 'info';
  category:
    | 'FREIGHT'
    | 'OBD'
    | 'POD'
    | 'FG_STOCK'
    | 'VEHICLE'
    | 'KANTA'
    | 'AGING';
  title: string;
  detail: string;
  targetTab?: string;
  demandId?: string;
}

export interface MillProductionPriorityRow {
  materialCode: string;
  productDescription: string;
  livePhysicalStock: number;
  committedBags: number;
  readyAvailable: number;
  pendingOrderBags: number;
  shortBags: number;
  blockedPartiesCount: number;
  blockedVehiclesCount: number;
  pipelineExpected: number;
  pipelineNextEta: string;
  netToProduceBags: number;
  priorityScore: number;
}

export type FreightSettlementStatus = 'PENDING' | 'APPROVED' | 'SETTLED';

export interface FreightSettlementRow {
  demandId: string;
  dateTime: string;
  vehicleNo: string;
  colorCode: string;
  route: string;
  transporterName: string;
  driverName: string;
  driverMobile: string;
  lrChallanNo: string;
  kantaSlipNo: string;
  dockStage: DockStageId;
  sapObdNo: string;
  totalBags: number;
  plannedMt: number;
  kantaNetMt: number;
  varianceKg: number;
  baseFreight: number;
  freightMode?: 'FIXED' | 'PER_MT' | 'PER_BAG';
  freightRate?: number;
  masterSuggestedFreight: number;
  detentionHours: number;
  detentionCharge: number;
  freightAdjustment: number;
  netPayable: number;
  tdsPct: number;
  tdsAmount: number;
  payableAfterTds: number;
  paymentUtrNo: string;
  paymentDateIso: string;
  podStatus: PodStatus;
  podShortageBags: number;
  podReturnBags: number;
  podNote: string;
  routeBenchmarkFreight?: number;
  overRatePct?: number;
  isOverRate?: boolean;
  settlementStatus: FreightSettlementStatus;
  freightBillNo: string;
  remarks: string;
}

export interface OrderDateOption {
  dateIso: string; // 'YYYY-MM-DD' or '__NO_DATE__'
  label: string;
  orderCount: number;
  totalBags: number;
  rawTotalBags?: number;
  totalMt: number;
  partiesSummary?: Array<{
    drCode: string;
    posCode?: string;
    partyName: string;
    orderCount: number;
    totalBags: number;
    totalMt: number;
  }>;
}

export interface QuickInputTokenOrderDateGroup {
  tokenKey: string; // Clean uppercase token key, e.g. 'POS1' or '81'
  rawToken: string;
  displayLabel: string;
  isPos: boolean;
  dates: OrderDateOption[];
  totalBags: number;
  rawTotalBags?: number;
}

export interface DailyPlanVsBillingVariantShortItem {
  materialCode: string;
  productDescription: string;
  originalOrderBags: number;
  plannedBags: number;
  shortBags: number;
  fgAvailable: number;
  source: 'CUT_IN_DEMAND' | 'FG_SHORTAGE' | 'BOTH';
}

export interface DailyPlanVsBillingDemandRow {
  demandId: string;
  dateIso: string;
  dateTime: string;
  vehicleNo: string;
  colorCode: string;
  route: string;
  transporterName: string;
  freightMode?: 'FIXED' | 'PER_MT' | 'PER_BAG';
  freightRate?: number;
  freightAmount: number;
  sapObdNo: string;
  status: string;
  isPunched: boolean;
  originalOrderBags: number;
  originalOrderMt: number;
  plannedBags: number;
  plannedMt: number;
  actualBilledBags: number;
  actualBilledMt: number;
  kantaNetMt: number;
  varianceBags: number;
  varianceMt: number;
  inferredReason: string;
  varianceReason: string;
  varianceNote: string;
  variantShortItems: DailyPlanVsBillingVariantShortItem[];
  totalVariantShortBags: number;
}

export interface DailyPlanVsBillingSkuRow {
  materialCode: string;
  productDescription: string;
  demandsCount: number;
  originalOrderBags: number;
  plannedBags: number;
  actualBilledBags: number;
  shortVsOrderBags: number;
  fgAvailable: number;
  statusLabel: string;
}

export interface DailyPlanVsBillingReport {
  dateFilter: string;
  availableDates: string[];
  totalDemands: number;
  punchedDemands: number;
  pendingPunchDemands: number;
  totalOriginalOrderBags: number;
  totalOriginalOrderMt: number;
  totalPlannedBags: number;
  totalPlannedMt: number;
  totalActualBilledBags: number;
  totalActualBilledMt: number;
  totalKantaNetMt: number;
  totalVarianceBags: number;
  totalVarianceMt: number;
  totalVariantShortBags: number;
  billingEfficiencyPct: number;
  rows: DailyPlanVsBillingDemandRow[];
  skuShorts: DailyPlanVsBillingSkuRow[];
}

export interface TruckSplitCostOption {
  label: string;
  trucksCount: number;
  capacityMtEach: number;
  utilizationPct: number;
  isOverloaded: boolean;
  overloadMt: number;
  estimatedFreightInr: number;
  costPerMtInr: number;
  costPerBagInr: number;
}

export interface TruckSplitCostComparison {
  totalMt: number;
  totalBags: number;
  heavyOption: TruckSplitCostOption;
  splitOption: TruckSplitCostOption;
  recommended: 'HEAVY' | 'SPLIT' | 'TIE';
  savingsInr: number;
  reason: string;
}

export interface ShortNameAliases {
  materials: Record<string, string>;
  parties: Record<string, string>;
}

export interface QuickInputDraftSnapshot {
  vehicleNo: string;
  rawParties: string;
  routeFilter: string;
  planMode: QuickPlanMode;
  posCode: string;
  selectedOrderDates: string[];
  tokenOrderDates?: Record<string, string[]>;
  quickDemandDate?: string;
  quickFreightMode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
  quickFreightRate: string;
  quickDriverContact?: string;
  savedAtIso: string;
}

export interface UndoActionSnapshot {
  id: string;
  label: string;
  detail: string;
  createdAtIso: string;
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  colorCounter: number;
}

export interface DayCloseRecord {
  dateIso: string;
  locked: boolean;
  hardCopyTargetBags: number;
  hardCopyTargetTrucks: number;
  enteredPlanBags: number;
  actualBilledBags: number;
  postponedHoldBags: number;
  billingCutBags: number;
  totalCarryForwardBags: number;
  carriedDemandIds: string[];
  note: string;
  closedAtIso: string;
}

export interface VehicleWarningEntry {
  vehicleNo: string;
  level: 'WARN' | 'HOLD';
  note: string;
  updatedAtIso: string;
}

export interface DuplicatePendingGroup {
  key: string;
  drCode: string;
  partyName: string;
  materialCode: string;
  productDescription: string;
  qtyEach: number;
  salesOrders: string[];
  rowIds: string[];
}

export interface BulkObdPairMatch {
  lineNo: number;
  rawLine: string;
  targetKey: string;
  obdNo: string;
  matchedDemandId?: string;
  matchedVehicleNo?: string;
  matchedColorCode?: string;
  status: 'MATCHED' | 'MISSING_OBD' | 'NOT_FOUND' | 'AMBIGUOUS';
  note?: string;
}

export interface MultiTruckBatchLine {
  lineNo: number;
  rawLine: string;
  vehicleNo: string;
  isHoldPlaceholder: boolean;
  partiesText: string;
  routeFilter: string;
  freightMode: '' | 'FIXED' | 'PER_MT' | 'PER_BAG';
  freightRate: number;
  preDemandOverrides?: Record<string, PreDemandLineOverride>;
  error?: string;
}

export type DetailedMisViewId =
  | 'full_reco_360'
  | 'date_wise'
  | 'party_date'
  | 'salesman_wise'
  | 'sales_manager_wise'
  | 'channel_plant'
  | 'product_wise';

export interface DetailedMisFilter {
  dateMode: 'SINGLE' | 'RANGE' | 'MONTH' | 'ALL';
  singleDateIso: string;
  fromDateIso: string;
  toDateIso: string;
  monthKey: string;
  plantFilter: string;
  distChannelFilter: string;
  routeFilter: string;
  salesManagerFilter: string;
  salesmanFilter: string;
  searchQuery: string;
}

export interface DateWiseMisRow {
  dateIso: string;
  demandsCount: number;
  vehiclesCount: number;
  partiesCount: number;
  punchedDemandsCount: number;
  pendingPunchDemandsCount: number;
  holdDemandsCount: number;
  plannedBags: number;
  plannedMt: number;
  billedBags: number;
  billedMt: number;
  cutOrGapBags: number;
  carryForwardBags: number;
  efficiencyPct: number;
  estimatedValueInr: number;
}

export interface PartyDateMisRow {
  key: string;
  dateIso: string;
  drCode: string;
  agNo: string;
  partyName: string;
  route: string;
  salesman: string;
  salesManager: string;
  plantCode: string;
  distributionChannel: string;
  distributionChannelLabel: string;
  demandsCount: number;
  demandIds: string[];
  vehicleNos: string[];
  obdNos: string[];
  plannedBags: number;
  plannedMt: number;
  billedBags: number;
  billedMt: number;
  pendingUnplannedBags: number;
  cutOrGapBags: number;
  fillRatePct: number;
  estimatedValueInr: number;
  statusLabel: string;
}

export interface SalesmanMisRow {
  salesman: string;
  salesManagers: string[];
  partiesCount: number;
  routesCount: number;
  demandsCount: number;
  vehiclesCount: number;
  openPendingPoolBags: number;
  plannedBags: number;
  plannedMt: number;
  billedBags: number;
  billedMt: number;
  remainingOpenBags: number;
  cutOrGapBags: number;
  fillRatePct: number;
  sharePct: number;
  estimatedValueInr: number;
}

export interface SalesManagerMisRow {
  salesManager: string;
  salesmenCount: number;
  salesmenList: string[];
  partiesCount: number;
  demandsCount: number;
  vehiclesCount: number;
  openPendingPoolBags: number;
  plannedBags: number;
  plannedMt: number;
  billedBags: number;
  billedMt: number;
  remainingOpenBags: number;
  cutOrGapBags: number;
  fillRatePct: number;
  sharePct: number;
  estimatedValueInr: number;
}

export interface DistChannelPlantMisRow {
  key: string;
  plantCode: string;
  distributionChannel: string;
  distributionChannelLabel: string;
  demandsCount: number;
  vehiclesCount: number;
  partiesCount: number;
  openPendingPoolBags: number;
  plannedBags: number;
  plannedMt: number;
  billedBags: number;
  billedMt: number;
  remainingOpenBags: number;
  cutOrGapBags: number;
  fillRatePct: number;
  sharePct: number;
  estimatedValueInr: number;
}

export interface ProductMisRow {
  key: string;
  materialCode: string;
  productDescription: string;
  plantCode: string;
  distributionChannel: string;
  distributionChannelLabel: string;
  partiesCount: number;
  vehiclesCount: number;
  openPendingPoolBags: number;
  plannedBags: number;
  plannedMt: number;
  billedBags: number;
  billedMt: number;
  remainingOpenBags: number;
  cutOrGapBags: number;
  sharePct: number;
  estimatedValueInr: number;
}

export type Full360RecoCategory =
  | 'OK_EXACT'
  | 'OK_ATP_SPLIT'
  | 'OPEN_PENDING'
  | 'PLANNED_PENDING_OBD'
  | 'CARRY_FORWARD_HOLD'
  | 'SHORT_BILLED'
  | 'OVER_BILLED'
  | 'UNBILLED_IN_TRUCK'
  | 'EXTRA_UNPLANNED_SAP'
  | 'VEHICLE_SWAP'
  | 'OVER_PLANNED'
  | 'CREDIT_BLOCKED'
  | 'PLANT_SHIFT'
  | 'KEEP_DEMAND_SAP_NOTE';

export interface Full360RecoLineItem {
  id: string;
  category: Full360RecoCategory;
  isDiscrepancy: boolean;
  dateIso: string;
  demandId: string;
  colorCode: string;
  vehicleNo: string;
  sapVehicleNo: string;
  obdNo: string;
  salesOrder: string;
  lineItemNo: string;
  drCode: string;
  agNo: string;
  partyName: string;
  route: string;
  plantCode: string;
  sapPlantCode?: string;
  plantMismatch?: boolean;
  distributionChannel: string;
  distributionChannelLabel: string;
  salesman: string;
  salesManager: string;
  materialCode: string;
  productDescription: string;
  sapOpenQty: number;
  plannedQty: number;
  actualBilledQty: number;
  remainingBalanceQty: number;
  varianceQty: number;
  diagnosis: string;
  suggestedAction: string;
}

export interface Full360RecoSummary {
  hasVl06oSnapshot: boolean;
  vl06oFileName: string;
  vl06oDateIso: string;
  vl06oPlantOverride?: string;
  totalPendingLines: number;
  totalPendingBags: number;
  totalPlannedFromPendingBags: number;
  totalRemainingOpenBags: number;
  totalOverPlannedBags: number;
  totalCreditBlockedBags: number;
  totalArchiveLines: number;
  totalArchivePlannedBags: number;
  totalArchivePlannedMt: number;
  punchedArchiveBags: number;
  unpunchedActiveBags: number;
  holdCarryForwardBags: number;
  holdDemandsCount: number;
  vl06oTotalSapBags: number;
  vl06oExactMatchedBags: number;
  vl06oAtpSplitBags: number;
  vl06oShortBags: number;
  vl06oOverBags: number;
  vl06oUnbilledInTruckBags: number;
  vl06oNoSapMatchTruckBags: number;
  vl06oExtraUnplannedSapBags: number;
  vl06oVehicleMismatchCount: number;
  unsyncedPlantShiftCount?: number;
  vl06oKeepDemandNoteCount: number;
  discrepancyCount: number;
  isZeroError: boolean;
  items: Full360RecoLineItem[];
}

export interface DetailedMisBundle {
  filterOptions: {
    availableDates: string[];
    availableMonths: string[];
    plants: string[];
    distChannels: Array<{ code: string; label: string }>;
    routes: string[];
    salesManagers: string[];
    salesmen: string[];
  };
  totals: {
    demandsCount: number;
    vehiclesCount: number;
    partiesCount: number;
    openPendingPoolBags: number;
    plannedBags: number;
    plannedMt: number;
    billedBags: number;
    billedMt: number;
    remainingOpenBags: number;
    cutOrGapBags: number;
    efficiencyPct: number;
    estimatedValueInr: number;
    unassignedSalesmanLines: number;
    unassignedManagerLines: number;
  };
  dateWise: DateWiseMisRow[];
  partyDate: PartyDateMisRow[];
  salesmanWise: SalesmanMisRow[];
  salesManagerWise: SalesManagerMisRow[];
  channelPlantWise: DistChannelPlantMisRow[];
  productWise: ProductMisRow[];
  full360Reco: Full360RecoSummary;
}

