import {
  ArchiveRecord,
  CleanedOrderRow,
  CustomBuilderConfig,
  CustomDemandFieldDef,
  CustomDispatchRule,
  CustomMessageTemplate,
  CustomReportDataset,
  CustomReportGroupBy,
  CustomReportViewDef,
  CustomRuleMetric,
  CustomRuleOperator,
  CustomRuleSeverity,
  CustomTemplateChannel,
  DemandLogisticsMeta,
  DemandMatrixData,
  FgStockItem,
} from '../types/demand';
import {
  buildDemandMatrixFromArchiveIds,
  computeMatrixWeightSummary,
  formatDisplayDate,
  getDistinctDemandSummaries,
  parseUnitWeightKg,
  routeMatches,
} from './demandEngine';

export function createEmptyCustomBuilderConfig(): CustomBuilderConfig {
  return {
    customFields: [],
    customRules: [],
    customTemplates: [],
    customReports: [],
  };
}

export function createStarterCustomBuilderPresets(): CustomBuilderConfig {
  return {
    customFields: [
      {
        id: 'cf_seal_no',
        label: 'Tarpaulin / Seal No',
        type: 'text',
        placeholder: 'e.g. SL-4092',
        showOnDemandHeader: true,
        showInWhatsApp: true,
        showInReports: true,
        enabled: true,
      },
      {
        id: 'cf_loading_supervisor',
        label: 'Loading Supervisor',
        type: 'text',
        placeholder: 'e.g. Ramesh Ji',
        showOnDemandHeader: true,
        showInWhatsApp: false,
        showInReports: true,
        enabled: true,
      },
      {
        id: 'cf_payment_mode',
        label: 'Freight Pay Type',
        type: 'select',
        options: ['To-Pay', 'Paid', 'Monthly Contract'],
        defaultValue: 'Monthly Contract',
        showOnDemandHeader: true,
        showInWhatsApp: true,
        showInReports: true,
        enabled: true,
      },
    ],
    customRules: [
      {
        id: 'cr_overload_35mt',
        name: 'Heavy Truck Weight Alert (> 35 MT)',
        metric: 'TOTAL_MT',
        operator: 'GT',
        value: '35',
        severity: 'warn',
        message: 'Total load 35 MT se zyada hai — permit aur axle limit verify karein.',
        enabled: true,
      },
      {
        id: 'cr_missing_driver',
        name: 'Driver Name Missing Check',
        metric: 'MISSING_DRIVER',
        operator: 'IS_EMPTY',
        value: '',
        severity: 'info',
        message: 'Gate Pass ke liye Driver Name abhi empty hai.',
        enabled: true,
      },
    ],
    customTemplates: [
      {
        id: 'ct_driver_brief',
        name: 'Driver Quick Gate SMS / WhatsApp',
        channel: 'driver',
        body:
          'Gaadi: {{vehicleNo}} ({{route}})\n' +
          'Demand: {{demandId}} | Date: {{date}}\n' +
          'Total Load: {{totalBags}} Bags ({{totalMt}} MT) | Parties: {{partyCount}}\n' +
          'LR/GP: {{lrNo}} | Seal: {{cf:cf_seal_no}}\n' +
          'Stops:\n{{partiesList}}',
        enabled: true,
      },
      {
        id: 'ct_office_summary',
        name: 'Office Dispatch Confirmation',
        channel: 'office',
        body:
          'Vehicle *{{vehicleNo}}* planned on Route *{{route}}* — {{totalBags}} bags ({{totalMt}} MT).\n' +
          'Driver: {{driverName}} ({{driverMobile}}) | Tpt: {{transporterName}}\n' +
          'OBD: {{obdNo}} | Supervisor: {{cf:cf_loading_supervisor}}\n' +
          'Items: {{itemsSummary}}',
        enabled: true,
      },
    ],
    customReports: [
      {
        id: 'cre_vehicle_incentive',
        name: 'Truck Load & Rs.12/Bag Handling Sheet',
        dataset: 'ARCHIVE_DEMANDS',
        routeFilter: 'ALL',
        statusFilter: 'ALL',
        searchKeyword: '',
        groupBy: 'VEHICLE',
        formulaLabel: 'Handling (Rs)',
        formulaExpr: 'bags * 12',
        enabled: true,
      },
      {
        id: 'cre_route_pending',
        name: 'Route-Wise Pending Tonnage View',
        dataset: 'PENDING_ORDERS',
        routeFilter: 'ALL',
        statusFilter: 'ALL',
        searchKeyword: '',
        groupBy: 'ROUTE',
        formulaLabel: 'Est. Value @850/Bag',
        formulaExpr: 'bags * 850',
        enabled: true,
      },
    ],
  };
}

export function normalizeCustomBuilderConfig(raw: unknown): CustomBuilderConfig {
  if (!raw || typeof raw !== 'object') {
    return createEmptyCustomBuilderConfig();
  }
  const obj = raw as Partial<CustomBuilderConfig>;

  const validFieldTypes = new Set(['text', 'number', 'date', 'select', 'checkbox']);
  const customFields: CustomDemandFieldDef[] = Array.isArray(obj.customFields)
    ? obj.customFields
        .filter((f): f is CustomDemandFieldDef => Boolean(f && typeof f === 'object' && f.id && f.label))
        .map((f) => ({
          id: String(f.id).trim(),
          label: String(f.label).trim(),
          type: validFieldTypes.has(String(f.type)) ? f.type : 'text',
          options: Array.isArray(f.options)
            ? f.options.map((o) => String(o).trim()).filter(Boolean)
            : [],
          defaultValue: typeof f.defaultValue === 'string' ? f.defaultValue : '',
          placeholder: typeof f.placeholder === 'string' ? f.placeholder : '',
          showOnDemandHeader: Boolean(f.showOnDemandHeader),
          showInWhatsApp: Boolean(f.showInWhatsApp),
          showInReports: f.showInReports !== false,
          enabled: f.enabled !== false,
        }))
    : [];

  const validMetrics = new Set<CustomRuleMetric>([
    'TOTAL_MT',
    'TOTAL_BAGS',
    'UTILIZATION_PCT',
    'PARTY_COUNT',
    'MISSING_DRIVER',
    'MISSING_OBD',
    'CUSTOM_FIELD',
  ]);
  const validOps = new Set<CustomRuleOperator>(['GT', 'LT', 'EQ', 'CONTAINS', 'IS_EMPTY']);
  const validSev = new Set<CustomRuleSeverity>(['warn', 'block', 'info']);

  const customRules: CustomDispatchRule[] = Array.isArray(obj.customRules)
    ? obj.customRules
        .filter((r): r is CustomDispatchRule => Boolean(r && typeof r === 'object' && r.id && r.name))
        .map((r) => ({
          id: String(r.id).trim(),
          name: String(r.name).trim(),
          metric: validMetrics.has(r.metric) ? r.metric : 'TOTAL_MT',
          customFieldId: typeof r.customFieldId === 'string' ? r.customFieldId.trim() : undefined,
          operator: validOps.has(r.operator) ? r.operator : 'GT',
          value: r.value !== undefined && r.value !== null ? String(r.value) : '',
          severity: validSev.has(r.severity) ? r.severity : 'warn',
          message: typeof r.message === 'string' ? r.message.trim() : String(r.name),
          enabled: r.enabled !== false,
        }))
    : [];

  const validChannels = new Set<CustomTemplateChannel>(['whatsapp', 'driver', 'party', 'office']);
  const customTemplates: CustomMessageTemplate[] = Array.isArray(obj.customTemplates)
    ? obj.customTemplates
        .filter((t): t is CustomMessageTemplate => Boolean(t && typeof t === 'object' && t.id && t.name))
        .map((t) => ({
          id: String(t.id).trim(),
          name: String(t.name).trim(),
          channel: validChannels.has(t.channel) ? t.channel : 'whatsapp',
          body: typeof t.body === 'string' ? t.body : '',
          enabled: t.enabled !== false,
        }))
    : [];

  const validDatasets = new Set<CustomReportDataset>(['ARCHIVE_DEMANDS', 'PENDING_ORDERS', 'FG_STOCK']);
  const validGroups = new Set<CustomReportGroupBy>(['NONE', 'ROUTE', 'VEHICLE', 'PARTY', 'SKU']);
  const customReports: CustomReportViewDef[] = Array.isArray(obj.customReports)
    ? obj.customReports
        .filter((rp): rp is CustomReportViewDef => Boolean(rp && typeof rp === 'object' && rp.id && rp.name))
        .map((rp) => ({
          id: String(rp.id).trim(),
          name: String(rp.name).trim(),
          dataset: validDatasets.has(rp.dataset) ? rp.dataset : 'ARCHIVE_DEMANDS',
          routeFilter: typeof rp.routeFilter === 'string' && rp.routeFilter.trim() ? rp.routeFilter.trim() : 'ALL',
          statusFilter: typeof rp.statusFilter === 'string' && rp.statusFilter.trim() ? rp.statusFilter.trim() : 'ALL',
          searchKeyword: typeof rp.searchKeyword === 'string' ? rp.searchKeyword : '',
          minBags: typeof rp.minBags === 'number' && Number.isFinite(rp.minBags) ? rp.minBags : undefined,
          minMt: typeof rp.minMt === 'number' && Number.isFinite(rp.minMt) ? rp.minMt : undefined,
          groupBy: validGroups.has(rp.groupBy) ? rp.groupBy : 'NONE',
          formulaLabel: typeof rp.formulaLabel === 'string' ? rp.formulaLabel : '',
          formulaExpr: typeof rp.formulaExpr === 'string' ? rp.formulaExpr : '',
          enabled: rp.enabled !== false,
        }))
    : [];

  return {
    customFields,
    customRules,
    customTemplates,
    customReports,
  };
}

/* =========================================================
   SAFE ARITHMETIC FORMULA PARSER (ZERO eval / Function)
   ========================================================= */

type FormulaToken =
  | { kind: 'num'; val: number }
  | { kind: 'id'; name: string }
  | { kind: 'op'; op: '+' | '-' | '*' | '/' | '%' }
  | { kind: 'lparen' }
  | { kind: 'rparen' }
  | { kind: 'comma' };

function tokenizeFormula(expr: string): FormulaToken[] | null {
  const tokens: FormulaToken[] = [];
  let i = 0;
  const s = expr || '';
  while (i < s.length) {
    const ch = s[i];
    if (/\s/.test(ch)) {
      i += 1;
      continue;
    }
    if ((ch >= '0' && ch <= '9') || ch === '.') {
      let numStr = '';
      let dots = 0;
      while (i < s.length && ((s[i] >= '0' && s[i] <= '9') || s[i] === '.')) {
        if (s[i] === '.') dots += 1;
        if (dots > 1) return null;
        numStr += s[i];
        i += 1;
      }
      const val = Number(numStr);
      if (!Number.isFinite(val)) return null;
      tokens.push({ kind: 'num', val });
      continue;
    }
    if ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z') || ch === '_') {
      let ident = '';
      while (
        i < s.length &&
        ((s[i] >= 'a' && s[i] <= 'z') ||
          (s[i] >= 'A' && s[i] <= 'Z') ||
          (s[i] >= '0' && s[i] <= '9') ||
          s[i] === '_' ||
          s[i] === ':')
      ) {
        ident += s[i];
        i += 1;
      }
      tokens.push({ kind: 'id', name: ident.toLowerCase() });
      continue;
    }
    if (ch === '+' || ch === '-' || ch === '*' || ch === '/' || ch === '%') {
      tokens.push({ kind: 'op', op: ch });
      i += 1;
      continue;
    }
    if (ch === '(') {
      tokens.push({ kind: 'lparen' });
      i += 1;
      continue;
    }
    if (ch === ')') {
      tokens.push({ kind: 'rparen' });
      i += 1;
      continue;
    }
    if (ch === ',') {
      tokens.push({ kind: 'comma' });
      i += 1;
      continue;
    }
    return null;
  }
  return tokens;
}

export function evaluateSafeFormula(
  expr: string,
  vars: Record<string, number>
): number | null {
  const clean = (expr || '').trim();
  if (!clean) return null;
  const tokens = tokenizeFormula(clean);
  if (!tokens || tokens.length === 0) return null;

  const lowerVars = new Map<string, number>();
  for (const [k, v] of Object.entries(vars)) {
    lowerVars.set(k.toLowerCase(), Number.isFinite(v) ? v : 0);
  }

  let pos = 0;
  const peek = (): FormulaToken | undefined => tokens[pos];
  const consume = (): FormulaToken | undefined => tokens[pos++];

  const parseExpression = (): number | null => {
    let left = parseTerm();
    if (left === null) return null;
    while (true) {
      const t = peek();
      if (t && t.kind === 'op' && (t.op === '+' || t.op === '-')) {
        consume();
        const right = parseTerm();
        if (right === null) return null;
        left = t.op === '+' ? left + right : left - right;
      } else {
        break;
      }
    }
    return left;
  };

  const parseTerm = (): number | null => {
    let left = parseUnary();
    if (left === null) return null;
    while (true) {
      const t = peek();
      if (t && t.kind === 'op' && (t.op === '*' || t.op === '/' || t.op === '%')) {
        consume();
        const right = parseUnary();
        if (right === null) return null;
        if (t.op === '*') left = left * right;
        else if (t.op === '/') {
          if (right === 0) return null;
          left = left / right;
        } else {
          if (right === 0) return null;
          left = left % right;
        }
      } else {
        break;
      }
    }
    return left;
  };

  const parseUnary = (): number | null => {
    const t = peek();
    if (t && t.kind === 'op' && (t.op === '+' || t.op === '-')) {
      consume();
      const val = parseUnary();
      if (val === null) return null;
      return t.op === '-' ? -val : val;
    }
    return parsePrimary();
  };

  const parsePrimary = (): number | null => {
    const t = peek();
    if (!t) return null;
    if (t.kind === 'num') {
      consume();
      return t.val;
    }
    if (t.kind === 'lparen') {
      consume();
      const val = parseExpression();
      const close = consume();
      if (!close || close.kind !== 'rparen') return null;
      return val;
    }
    if (t.kind === 'id') {
      consume();
      const next = peek();
      if (next && next.kind === 'lparen') {
        consume();
        const args: number[] = [];
        if (peek()?.kind !== 'rparen') {
          while (true) {
            const argVal = parseExpression();
            if (argVal === null) return null;
            args.push(argVal);
            if (peek()?.kind === 'comma') {
              consume();
            } else {
              break;
            }
          }
        }
        const close = consume();
        if (!close || close.kind !== 'rparen' || args.length === 0) return null;
        switch (t.name) {
          case 'min':
            return Math.min(...args);
          case 'max':
            return Math.max(...args);
          case 'round':
            return Math.round(args[0]);
          case 'abs':
            return Math.abs(args[0]);
          case 'floor':
            return Math.floor(args[0]);
          case 'ceil':
            return Math.ceil(args[0]);
          default:
            return null;
        }
      }
      if (lowerVars.has(t.name)) {
        return lowerVars.get(t.name)!;
      }
      if (t.name.startsWith('cf:') || t.name.startsWith('custom:')) {
        const bare = t.name.replace(/^(cf:|custom:)/, '');
        if (lowerVars.has(bare)) return lowerVars.get(bare)!;
        if (lowerVars.has(`cf_${bare}`)) return lowerVars.get(`cf_${bare}`)!;
      }
      return 0;
    }
    return null;
  };

  const result = parseExpression();
  if (pos !== tokens.length || result === null || !Number.isFinite(result)) {
    return null;
  }
  return Math.round(result * 100) / 100;
}

/* =========================================================
   CUSTOM RULES EVALUATOR
   ========================================================= */

export interface TriggeredCustomRuleMatch {
  rule: CustomDispatchRule;
  actualLabel: string;
}

function compareRuleValues(
  actualNum: number | null,
  actualStr: string,
  operator: CustomRuleOperator,
  targetRaw: string
): boolean {
  const cleanStr = (actualStr || '').trim();
  const targetStr = (targetRaw || '').trim();

  switch (operator) {
    case 'IS_EMPTY':
      return cleanStr.length === 0;
    case 'CONTAINS':
      return targetStr.length > 0 && cleanStr.toUpperCase().includes(targetStr.toUpperCase());
    case 'EQ': {
      if (actualNum !== null && targetStr !== '' && !Number.isNaN(Number(targetStr))) {
        return Math.abs(actualNum - Number(targetStr)) < 1e-6;
      }
      return cleanStr.toUpperCase() === targetStr.toUpperCase();
    }
    case 'GT': {
      const numTarget = Number(targetStr);
      if (actualNum === null || Number.isNaN(numTarget)) return false;
      return actualNum > numTarget;
    }
    case 'LT': {
      const numTarget = Number(targetStr);
      if (actualNum === null || Number.isNaN(numTarget)) return false;
      return actualNum < numTarget;
    }
    default:
      return false;
  }
}

export function evaluateCustomRulesForMatrix(params: {
  rules: CustomDispatchRule[];
  matrix: DemandMatrixData;
  meta?: DemandLogisticsMeta;
  obdNo?: string;
  defaultBagWeightKg?: number;
}): TriggeredCustomRuleMatch[] {
  const { rules, matrix, meta, obdNo = '', defaultBagWeightKg = 50 } = params;
  const activeRules = (rules || []).filter((r) => r.enabled);
  if (activeRules.length === 0) return [];

  const weightSummary = computeMatrixWeightSummary(
    matrix,
    defaultBagWeightKg,
    meta?.truckCapacityMt || 0
  );
  const partyCount = matrix.rows.length;
  const driverName = (meta?.driverName || '').trim();
  const cleanObd = (obdNo || '').trim();

  const matches: TriggeredCustomRuleMatch[] = [];

  for (const rule of activeRules) {
    let actualNum: number | null = null;
    let actualStr = '';
    let actualLabel = '';

    switch (rule.metric) {
      case 'TOTAL_MT':
        actualNum = Math.round(weightSummary.totalMt * 100) / 100;
        actualStr = actualNum.toFixed(2);
        actualLabel = `${actualNum.toFixed(2)} MT`;
        break;
      case 'TOTAL_BAGS':
        actualNum = weightSummary.totalBags;
        actualStr = String(weightSummary.totalBags);
        actualLabel = `${weightSummary.totalBags} Bags`;
        break;
      case 'UTILIZATION_PCT':
        actualNum = weightSummary.utilizationPct;
        actualStr = String(weightSummary.utilizationPct);
        actualLabel = `${weightSummary.utilizationPct}%`;
        break;
      case 'PARTY_COUNT':
        actualNum = partyCount;
        actualStr = String(partyCount);
        actualLabel = `${partyCount} Parties`;
        break;
      case 'MISSING_DRIVER':
        actualStr = driverName;
        actualNum = driverName ? 1 : 0;
        actualLabel = driverName ? driverName : 'Empty';
        break;
      case 'MISSING_OBD':
        actualStr = cleanObd;
        actualNum = cleanObd ? 1 : 0;
        actualLabel = cleanObd ? cleanObd : 'Not Punched';
        break;
      case 'CUSTOM_FIELD': {
        const fid = (rule.customFieldId || '').trim();
        const rawVal = fid ? (meta?.customValues?.[fid] ?? '') : '';
        actualStr = String(rawVal).trim();
        const parsed = actualStr !== '' ? Number(actualStr) : Number.NaN;
        actualNum = !Number.isNaN(parsed) ? parsed : null;
        actualLabel = actualStr || 'Empty';
        break;
      }
    }

    if (compareRuleValues(actualNum, actualStr, rule.operator, rule.value)) {
      matches.push({ rule, actualLabel });
    }
  }

  return matches;
}

export interface DemandRuleAuditRow {
  demandId: string;
  vehicleNo: string;
  route: string;
  totalBags: number;
  totalMt: number;
  matches: TriggeredCustomRuleMatch[];
}

export function evaluateCustomRulesAcrossDemands(params: {
  rules: CustomDispatchRule[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg?: number;
}): DemandRuleAuditRow[] {
  const { rules, archive, demandMeta, defaultBagWeightKg = 50 } = params;
  const activeRules = (rules || []).filter((r) => r.enabled);
  if (activeRules.length === 0) return [];

  const summaries = getDistinctDemandSummaries(archive);
  const results: DemandRuleAuditRow[] = [];

  for (const s of summaries) {
    const matrix = buildDemandMatrixFromArchiveIds(archive, [s.demandId]);
    if (!matrix) continue;
    const canonKey = s.demandId.trim().toUpperCase();
    const meta = demandMeta[s.demandId] || demandMeta[canonKey];
    const obdNo = archive.find((r) => r.demandId.trim().toUpperCase() === canonKey)?.sapObdNo || '';
    const matches = evaluateCustomRulesForMatrix({
      rules: activeRules,
      matrix,
      meta,
      obdNo,
      defaultBagWeightKg,
    });
    const ws = computeMatrixWeightSummary(matrix, defaultBagWeightKg, meta?.truckCapacityMt || 0);
    results.push({
      demandId: s.demandId,
      vehicleNo: s.vehicleNo,
      route: s.route,
      totalBags: ws.totalBags,
      totalMt: Math.round(ws.totalMt * 100) / 100,
      matches,
    });
  }

  return results;
}

/* =========================================================
   CUSTOM MESSAGE / SLIP TEMPLATE RENDERER
   ========================================================= */

export const TEMPLATE_VARIABLE_HELPERS: ReadonlyArray<{
  token: string;
  label: string;
}> = [
  { token: '{{vehicleNo}}', label: 'Vehicle No' },
  { token: '{{demandId}}', label: 'Demand ID' },
  { token: '{{colorCode}}', label: 'Color Code' },
  { token: '{{route}}', label: 'Route' },
  { token: '{{date}}', label: 'Date' },
  { token: '{{totalBags}}', label: 'Total Bags' },
  { token: '{{totalMt}}', label: 'Total MT' },
  { token: '{{partyCount}}', label: 'Party Count' },
  { token: '{{driverName}}', label: 'Driver Name' },
  { token: '{{driverMobile}}', label: 'Driver Mobile' },
  { token: '{{transporterName}}', label: 'Transporter' },
  { token: '{{lrNo}}', label: 'LR / Gate Pass' },
  { token: '{{obdNo}}', label: 'SAP OBD No' },
  { token: '{{kantaMt}}', label: 'Kanta MT' },
  { token: '{{remarks}}', label: 'Gate Note' },
  { token: '{{partiesList}}', label: 'Parties List' },
  { token: '{{itemsSummary}}', label: 'Items Summary' },
];

export function renderCustomTemplate(params: {
  template: CustomMessageTemplate | string;
  matrix: DemandMatrixData;
  meta?: DemandLogisticsMeta;
  obdNo?: string;
  customFields?: CustomDemandFieldDef[];
  defaultBagWeightKg?: number;
}): string {
  const {
    template,
    matrix,
    meta,
    obdNo = '',
    customFields = [],
    defaultBagWeightKg = 50,
  } = params;
  const body = typeof template === 'string' ? template : template.body || '';

  const weightSummary = computeMatrixWeightSummary(
    matrix,
    defaultBagWeightKg,
    meta?.truckCapacityMt || 0
  );

  const partyLines: string[] = [];
  const itemTotals = new Map<string, number>();

  matrix.rows.forEach((row, idx) => {
    let rowBags = 0;
    for (const prod of matrix.products) {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q > 0) {
        rowBags += q;
        itemTotals.set(
          prod.productDescription,
          (itemTotals.get(prod.productDescription) || 0) + q
        );
      }
    }
    const tag = row.agNo ? `AG ${row.agNo}` : row.drCode || `Stop ${idx + 1}`;
    partyLines.push(
      `${idx + 1}. ${tag} — ${row.partyName} (${rowBags} bags)${row.salesOrder ? ` [SO: ${row.salesOrder}]` : ''}`
    );
  });

  const itemsSummary = Array.from(itemTotals.entries())
    .map(([desc, qty]) => `${desc}: ${qty}`)
    .join(' | ');

  const builtInMap: Record<string, string> = {
    vehicleNo: matrix.vehicleNo || '',
    demandId: matrix.demandId || '',
    colorCode: matrix.colorCode || '',
    route: matrix.route || 'ALL',
    date: formatDisplayDate(matrix.dateTime),
    totalBags: String(weightSummary.totalBags),
    totalMt: weightSummary.totalMt.toFixed(2),
    partyCount: String(matrix.rows.length),
    driverName: (meta?.driverName || '').trim() || '-',
    driverMobile: (meta?.driverMobile || '').trim() || '-',
    transporterName: (meta?.transporterName || '').trim() || '-',
    lrNo: (meta?.lrChallanNo || '').trim() || '-',
    obdNo: (obdNo || '').trim() || '-',
    kantaMt: meta?.kantaNetMt ? meta.kantaNetMt.toFixed(2) : '-',
    remarks: (meta?.remarks || '').trim() || '-',
    partiesList: partyLines.join('\n'),
    itemsSummary: itemsSummary || '-',
  };

  return body.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (_match, rawKey: string) => {
    const key = rawKey.trim();
    if (Object.prototype.hasOwnProperty.call(builtInMap, key)) {
      return builtInMap[key];
    }
    if (key.toLowerCase().startsWith('cf:')) {
      const fieldKey = key.slice(3).trim();
      const matchedDef = customFields.find(
        (f) =>
          f.id.toLowerCase() === fieldKey.toLowerCase() ||
          f.label.toLowerCase() === fieldKey.toLowerCase()
      );
      const targetId = matchedDef ? matchedDef.id : fieldKey;
      const val = meta?.customValues?.[targetId] ?? matchedDef?.defaultValue ?? '';
      return String(val || '-');
    }
    return '-';
  });
}

/* =========================================================
   CUSTOM FILTERED REPORT & FORMULA ENGINE
   ========================================================= */

export interface CustomReportColumn {
  key: string;
  label: string;
  align: 'left' | 'right';
}

export interface CustomReportResultRow {
  id: string;
  cells: Record<string, string | number>;
}

export interface CustomReportResult {
  columns: CustomReportColumn[];
  rows: CustomReportResultRow[];
  totalBags: number;
  totalMt: number;
  formulaTotal: number | null;
}

function sanitizeVarName(raw: string): string {
  return (raw || '').toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
}

export function runCustomReport(params: {
  report: CustomReportViewDef;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  customFields: CustomDemandFieldDef[];
  defaultBagWeightKg?: number;
}): CustomReportResult {
  const {
    report,
    cleanedData,
    archive,
    fgStock,
    demandMeta,
    customFields,
    defaultBagWeightKg = 50,
  } = params;

  const routeFilter = (report.routeFilter || 'ALL').trim();
  const statusFilter = (report.statusFilter || 'ALL').trim().toUpperCase();
  const kw = (report.searchKeyword || '').trim().toLowerCase();
  const minBags = Number(report.minBags) || 0;
  const minMt = Number(report.minMt) || 0;
  const formulaExpr = (report.formulaExpr || '').trim();
  const hasFormula = formulaExpr.length > 0;
  const formulaLabel = (report.formulaLabel || '').trim() || 'Calculated';

  const activeReportFields = (customFields || []).filter((f) => f.enabled && f.showInReports);

  interface WorkingRow {
    id: string;
    primaryLabel: string;
    secondaryLabel: string;
    route: string;
    status: string;
    bags: number;
    mt: number;
    count: number;
    freight: number;
    kantaMt: number;
    customVals: Record<string, string>;
  }

  const workingRows: WorkingRow[] = [];

  if (report.dataset === 'ARCHIVE_DEMANDS') {
    const filteredArchive = archive.filter((r) => {
      if (routeFilter !== 'ALL' && !routeMatches(r.route, routeFilter)) return false;
      if (statusFilter !== 'ALL') {
        const isPunched = Boolean((r.sapObdNo || '').trim()) || r.status === 'SAP Punched';
        if (statusFilter === 'PUNCHED' && !isPunched) return false;
        if (statusFilter === 'UNPUNCHED' && isPunched) return false;
      }
      if (kw) {
        const hay = `${r.demandId} ${r.vehicleNo} ${r.route} ${r.partyName} ${r.drCode} ${r.agNo} ${r.productDescription} ${r.materialCode} ${r.sapObdNo}`.toLowerCase();
        if (!hay.includes(kw)) return false;
      }
      return true;
    });

    if (report.groupBy === 'NONE') {
      const demandIds = Array.from(new Set(filteredArchive.map((r) => r.demandId)));
      for (const did of demandIds) {
        const rowsForDid = filteredArchive.filter((r) => r.demandId === did);
        if (rowsForDid.length === 0) continue;
        const canonKey = did.trim().toUpperCase();
        const meta = demandMeta[did] || demandMeta[canonKey];
        const bags = rowsForDid.reduce((s, r) => s + (Number(r.qty) || 0), 0);
        const kg = rowsForDid.reduce(
          (s, r) => s + (Number(r.qty) || 0) * parseUnitWeightKg(r.productDescription, defaultBagWeightKg).kg,
          0
        );
        const mt = Math.round((kg / 1000) * 100) / 100;
        const distinctParties = new Set(rowsForDid.map((r) => r.drCode || r.partyName)).size;
        const hasObd = rowsForDid.some((r) => Boolean((r.sapObdNo || '').trim()) || r.status === 'SAP Punched');
        workingRows.push({
          id: did,
          primaryLabel: `${did} · ${rowsForDid[0].vehicleNo}`,
          secondaryLabel: rowsForDid[0].sapObdNo ? `OBD ${rowsForDid[0].sapObdNo}` : rowsForDid[0].colorCode,
          route: rowsForDid[0].route || '-',
          status: hasObd ? 'SAP Punched' : 'Planned',
          bags,
          mt,
          count: distinctParties,
          freight: Number(meta?.freightAmount) || 0,
          kantaMt: Number(meta?.kantaNetMt) || 0,
          customVals: meta?.customValues || {},
        });
      }
    } else {
      const buckets = new Map<
        string,
        { label: string; route: string; bags: number; kg: number; keys: Set<string>; freight: number; kantaMt: number }
      >();
      const seenDemandFreight = new Set<string>();
      for (const r of filteredArchive) {
        let gKey = '';
        let gLabel = '';
        if (report.groupBy === 'ROUTE') {
          gKey = (r.route || 'UNASSIGNED').trim().toUpperCase();
          gLabel = r.route || 'UNASSIGNED';
        } else if (report.groupBy === 'VEHICLE') {
          gKey = (r.vehicleNo || 'UNASSIGNED').trim().toUpperCase();
          gLabel = r.vehicleNo || 'UNASSIGNED';
        } else if (report.groupBy === 'PARTY') {
          gKey = (r.drCode || r.partyName || 'UNKNOWN').trim().toUpperCase();
          gLabel = `${r.partyName}${r.drCode ? ` (${r.drCode})` : ''}`;
        } else {
          gKey = (r.materialCode || r.productDescription || 'SKU').trim().toUpperCase();
          gLabel = `${r.productDescription} [${r.materialCode}]`;
        }
        const b = buckets.get(gKey) || {
          label: gLabel,
          route: r.route || '-',
          bags: 0,
          kg: 0,
          keys: new Set<string>(),
          freight: 0,
          kantaMt: 0,
        };
        const q = Number(r.qty) || 0;
        b.bags += q;
        b.kg += q * parseUnitWeightKg(r.productDescription, defaultBagWeightKg).kg;
        b.keys.add(r.demandId);
        const fKey = `${gKey}::${r.demandId.trim().toUpperCase()}`;
        if (!seenDemandFreight.has(fKey)) {
          seenDemandFreight.add(fKey);
          const canon = r.demandId.trim().toUpperCase();
          const meta = demandMeta[r.demandId] || demandMeta[canon];
          b.freight += Number(meta?.freightAmount) || 0;
          b.kantaMt += Number(meta?.kantaNetMt) || 0;
        }
        buckets.set(gKey, b);
      }
      for (const [k, b] of buckets.entries()) {
        workingRows.push({
          id: k,
          primaryLabel: b.label,
          secondaryLabel: `${b.keys.size} Demand(s)`,
          route: report.groupBy === 'ROUTE' ? b.label : b.route,
          status: 'Archived',
          bags: b.bags,
          mt: Math.round((b.kg / 1000) * 100) / 100,
          count: b.keys.size,
          freight: b.freight,
          kantaMt: Math.round(b.kantaMt * 100) / 100,
          customVals: {},
        });
      }
    }
  } else if (report.dataset === 'PENDING_ORDERS') {
    const filtered = cleanedData.filter((r) => {
      if (routeFilter !== 'ALL' && !routeMatches(r.route, routeFilter)) return false;
      if (statusFilter === 'CREDIT_BLOCKED' && !(r.creditBlock || '').trim() && !(Number(r.overdueDays) > 0)) {
        return false;
      }
      if (statusFilter === 'OK' && ((r.creditBlock || '').trim() || Number(r.overdueDays) > 0)) {
        return false;
      }
      if (kw) {
        const hay = `${r.salesOrder} ${r.drCode} ${r.agency} ${r.partyName} ${r.route} ${r.productCode} ${r.productDescription}`.toLowerCase();
        if (!hay.includes(kw)) return false;
      }
      return true;
    });

    if (report.groupBy === 'NONE') {
      for (const r of filtered) {
        const bags = Number(r.openQuantity) || 0;
        const mt =
          Math.round(((bags * parseUnitWeightKg(r.productDescription, defaultBagWeightKg).kg) / 1000) * 100) /
          100;
        workingRows.push({
          id: r.id,
          primaryLabel: `${r.partyName} (${r.drCode})`,
          secondaryLabel: `SO ${r.salesOrder} · ${r.productDescription}`,
          route: r.route || '-',
          status: (r.creditBlock || '').trim() ? `Hold: ${r.creditBlock}` : 'Open',
          bags,
          mt,
          count: 1,
          freight: 0,
          kantaMt: 0,
          customVals: {},
        });
      }
    } else {
      const buckets = new Map<string, { label: string; route: string; bags: number; kg: number; lines: number }>();
      for (const r of filtered) {
        let gKey = '';
        let gLabel = '';
        if (report.groupBy === 'ROUTE') {
          gKey = (r.route || 'UNASSIGNED').trim().toUpperCase();
          gLabel = r.route || 'UNASSIGNED';
        } else if (report.groupBy === 'PARTY' || report.groupBy === 'VEHICLE') {
          gKey = (r.drCode || r.partyName || 'PARTY').trim().toUpperCase();
          gLabel = `${r.partyName}${r.drCode ? ` (${r.drCode})` : ''}`;
        } else {
          gKey = (r.productCode || r.productDescription || 'SKU').trim().toUpperCase();
          gLabel = `${r.productDescription} [${r.productCode}]`;
        }
        const b = buckets.get(gKey) || { label: gLabel, route: r.route || '-', bags: 0, kg: 0, lines: 0 };
        const q = Number(r.openQuantity) || 0;
        b.bags += q;
        b.kg += q * parseUnitWeightKg(r.productDescription, defaultBagWeightKg).kg;
        b.lines += 1;
        buckets.set(gKey, b);
      }
      for (const [k, b] of buckets.entries()) {
        workingRows.push({
          id: k,
          primaryLabel: b.label,
          secondaryLabel: `${b.lines} Open Line(s)`,
          route: report.groupBy === 'ROUTE' ? b.label : b.route,
          status: 'Open',
          bags: b.bags,
          mt: Math.round((b.kg / 1000) * 100) / 100,
          count: b.lines,
          freight: 0,
          kantaMt: 0,
          customVals: {},
        });
      }
    }
  } else {
    // FG_STOCK
    const filtered = fgStock.filter((item) => {
      if (kw) {
        const hay = `${item.materialCode} ${item.productDescription} ${item.batchOrLocation || ''}`.toLowerCase();
        if (!hay.includes(kw)) return false;
      }
      return true;
    });

    if (report.groupBy === 'SKU') {
      const buckets = new Map<string, { label: string; bags: number; kg: number; lines: number }>();
      for (const item of filtered) {
        const key = (item.materialCode || item.productDescription).trim().toUpperCase();
        const b = buckets.get(key) || {
          label: `${item.productDescription} [${item.materialCode}]`,
          bags: 0,
          kg: 0,
          lines: 0,
        };
        const q = Number(item.stockQty) || 0;
        b.bags += q;
        b.kg += q * parseUnitWeightKg(item.productDescription, defaultBagWeightKg).kg;
        b.lines += 1;
        buckets.set(key, b);
      }
      for (const [k, b] of buckets.entries()) {
        workingRows.push({
          id: k,
          primaryLabel: b.label,
          secondaryLabel: `${b.lines} Batch(es)`,
          route: 'FG',
          status: b.bags > 0 ? 'In Stock' : 'Empty',
          bags: b.bags,
          mt: Math.round((b.kg / 1000) * 100) / 100,
          count: b.lines,
          freight: 0,
          kantaMt: 0,
          customVals: {},
        });
      }
    } else {
      for (const item of filtered) {
        const q = Number(item.stockQty) || 0;
        const mt =
          Math.round(((q * parseUnitWeightKg(item.productDescription, defaultBagWeightKg).kg) / 1000) * 100) /
          100;
        workingRows.push({
          id: item.id,
          primaryLabel: item.productDescription,
          secondaryLabel: `${item.materialCode}${item.batchOrLocation ? ` · ${item.batchOrLocation}` : ''}`,
          route: 'FG',
          status: q > 0 ? 'In Stock' : 'Empty',
          bags: q,
          mt,
          count: 1,
          freight: 0,
          kantaMt: 0,
          customVals: {},
        });
      }
    }
  }

  const finalFiltered = workingRows
    .filter((w) => w.bags >= minBags && w.mt >= minMt)
    .sort((a, b) => b.bags - a.bags);

  const columns: CustomReportColumn[] = [
    { key: 'primary', label: 'Primary', align: 'left' },
    { key: 'detail', label: 'Reference', align: 'left' },
    { key: 'route', label: 'Route', align: 'left' },
    { key: 'status', label: 'Status', align: 'left' },
    { key: 'bags', label: 'Bags', align: 'right' },
    { key: 'mt', label: 'MT', align: 'right' },
    { key: 'count', label: 'Count', align: 'right' },
  ];

  const showCustomCols = report.dataset === 'ARCHIVE_DEMANDS' && report.groupBy === 'NONE';
  if (showCustomCols) {
    for (const cf of activeReportFields) {
      columns.push({ key: `cf_${cf.id}`, label: cf.label, align: cf.type === 'number' ? 'right' : 'left' });
    }
  }
  if (hasFormula) {
    columns.push({ key: 'formula', label: formulaLabel, align: 'right' });
  }

  let totalBags = 0;
  let totalMt = 0;
  let formulaSum = 0;
  let anyFormulaNumeric = false;

  const rows: CustomReportResultRow[] = finalFiltered.map((w) => {
    totalBags += w.bags;
    totalMt += w.mt;

    const cells: Record<string, string | number> = {
      primary: w.primaryLabel,
      detail: w.secondaryLabel,
      route: w.route,
      status: w.status,
      bags: w.bags,
      mt: w.mt,
      count: w.count,
    };

    const vars: Record<string, number> = {
      bags: w.bags,
      qty: w.bags,
      mt: w.mt,
      count: w.count,
      freight: w.freight,
      kanta_mt: w.kantaMt,
    };

    if (showCustomCols) {
      for (const cf of activeReportFields) {
        const raw = w.customVals[cf.id] ?? cf.defaultValue ?? '';
        cells[`cf_${cf.id}`] = raw || '—';
        const num = raw !== '' && !Number.isNaN(Number(raw)) ? Number(raw) : 0;
        vars[cf.id.toLowerCase()] = num;
        vars[`cf_${cf.id.toLowerCase()}`] = num;
        const labelSlug = sanitizeVarName(cf.label);
        if (labelSlug) vars[labelSlug] = num;
      }
    }

    if (hasFormula) {
      const val = evaluateSafeFormula(formulaExpr, vars);
      cells.formula = val !== null ? val : '—';
      if (val !== null) {
        formulaSum += val;
        anyFormulaNumeric = true;
      }
    }

    return { id: w.id, cells };
  });

  return {
    columns,
    rows,
    totalBags,
    totalMt: Math.round(totalMt * 100) / 100,
    formulaTotal: anyFormulaNumeric ? Math.round(formulaSum * 100) / 100 : null,
  };
}

export function buildCustomReportCsv(result: CustomReportResult): string {
  const escape = (val: string | number | undefined): string => {
    const s = String(val ?? '');
    if (/[",\n\r]/.test(s)) {
      return `"${s.replace(/"/g, '""')}"`;
    }
    return s;
  };
  const header = result.columns.map((c) => escape(c.label)).join(',');
  const lines = result.rows.map((row) =>
    result.columns.map((c) => escape(row.cells[c.key])).join(',')
  );
  return [header, ...lines].join('\r\n');
}
