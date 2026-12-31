import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  Check,
  Copy,
  Download,
  ExternalLink,
  FileText,
  Layers,
  MessageSquareText,
  Pencil,
  Play,
  Plus,
  ShieldAlert,
  Sparkles,
  Trash2,
  Upload,
  Wrench,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  CustomBuilderConfig,
  CustomDemandFieldDef,
  CustomDemandFieldType,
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
  FgStockItem,
} from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  buildCustomReportCsv,
  createEmptyCustomBuilderConfig,
  createStarterCustomBuilderPresets,
  evaluateCustomRulesAcrossDemands,
  evaluateSafeFormula,
  normalizeCustomBuilderConfig,
  renderCustomTemplate,
  runCustomReport,
  TEMPLATE_VARIABLE_HELPERS,
} from '../utils/customBuilderEngine';
import {
  buildDemandMatrixFromArchiveIds,
  getDistinctDemandSummaries,
} from '../utils/demandEngine';
import { buildWhatsAppShareUrl } from '../utils/opsEngine';

interface SelfBuilderViewProps {
  config: CustomBuilderConfig;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  fgStock: FgStockItem[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg: number;
  onChangeConfig: (next: CustomBuilderConfig) => void;
  onOpenDemand?: (demandId: string) => void;
  onToast?: (tone: 'success' | 'info' | 'error' | 'warning', title: string, msg: string) => void;
}

type BuilderSection = 'fields' | 'rules' | 'templates' | 'reports';

function slugifyId(prefix: string, label: string): string {
  const base = (label || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 28);
  const rand = Math.random().toString(36).slice(2, 6);
  return `${prefix}_${base || 'item'}_${rand}`;
}

export const SelfBuilderView: React.FC<SelfBuilderViewProps> = React.memo(({
  config,
  archive,
  cleanedData,
  fgStock,
  demandMeta,
  defaultBagWeightKg,
  onChangeConfig,
  onOpenDemand,
  onToast,
}) => {
  const [section, setSection] = useState<BuilderSection>('fields');
  const importInputRef = useRef<HTMLInputElement | null>(null);

  // ---------- 1. Custom Field Form State ----------
  const [editingFieldId, setEditingFieldId] = useState<string | null>(null);
  const [fieldLabel, setFieldLabel] = useState('');
  const [fieldType, setFieldType] = useState<CustomDemandFieldType>('text');
  const [fieldOptionsCsv, setFieldOptionsCsv] = useState('');
  const [fieldDefault, setFieldDefault] = useState('');
  const [fieldPlaceholder, setFieldPlaceholder] = useState('');
  const [fieldShowHeader, setFieldShowHeader] = useState(true);
  const [fieldShowWhatsApp, setFieldShowWhatsApp] = useState(true);
  const [fieldShowReports, setFieldShowReports] = useState(true);

  const resetFieldForm = () => {
    setEditingFieldId(null);
    setFieldLabel('');
    setFieldType('text');
    setFieldOptionsCsv('');
    setFieldDefault('');
    setFieldPlaceholder('');
    setFieldShowHeader(true);
    setFieldShowWhatsApp(true);
    setFieldShowReports(true);
  };

  const handleSaveField = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanLabel = fieldLabel.trim();
    if (!cleanLabel) return;
    const options =
      fieldType === 'select'
        ? fieldOptionsCsv
            .split(',')
            .map((s) => s.trim())
            .filter(Boolean)
        : [];
    if (fieldType === 'select' && options.length === 0) {
      onToast?.('warning', 'Options Required', 'Dropdown select ke liye comma-separated options daalein.');
      return;
    }

    const nextField: CustomDemandFieldDef = {
      id: editingFieldId || slugifyId('cf', cleanLabel),
      label: cleanLabel,
      type: fieldType,
      options,
      defaultValue: fieldDefault.trim(),
      placeholder: fieldPlaceholder.trim(),
      showOnDemandHeader: fieldShowHeader,
      showInWhatsApp: fieldShowWhatsApp,
      showInReports: fieldShowReports,
      enabled: true,
    };

    const nextFields = editingFieldId
      ? config.customFields.map((f) => (f.id === editingFieldId ? { ...f, ...nextField } : f))
      : [...config.customFields, nextField];

    onChangeConfig({ ...config, customFields: nextFields });
    onToast?.('success', editingFieldId ? 'Field Updated' : 'Field Added', `"${cleanLabel}" saved and synced.`);
    resetFieldForm();
  };

  // ---------- 2. Custom Rule Form State ----------
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
  const [ruleName, setRuleName] = useState('');
  const [ruleMetric, setRuleMetric] = useState<CustomRuleMetric>('TOTAL_MT');
  const [ruleCustomFieldId, setRuleCustomFieldId] = useState('');
  const [ruleOperator, setRuleOperator] = useState<CustomRuleOperator>('GT');
  const [ruleValue, setRuleValue] = useState('35');
  const [ruleSeverity, setRuleSeverity] = useState<CustomRuleSeverity>('warn');
  const [ruleMessage, setRuleMessage] = useState('');
  const [showRuleAudit, setShowRuleAudit] = useState(true);

  const resetRuleForm = () => {
    setEditingRuleId(null);
    setRuleName('');
    setRuleMetric('TOTAL_MT');
    setRuleCustomFieldId('');
    setRuleOperator('GT');
    setRuleValue('35');
    setRuleSeverity('warn');
    setRuleMessage('');
  };

  const handleSaveRule = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanName = ruleName.trim();
    if (!cleanName) return;
    if (ruleMetric === 'CUSTOM_FIELD' && !ruleCustomFieldId) {
      onToast?.('warning', 'Select Custom Field', 'Pehle ek Custom Field select karein.');
      return;
    }
    const nextRule: CustomDispatchRule = {
      id: editingRuleId || slugifyId('cr', cleanName),
      name: cleanName,
      metric: ruleMetric,
      customFieldId: ruleMetric === 'CUSTOM_FIELD' ? ruleCustomFieldId : undefined,
      operator: ruleOperator,
      value: ruleOperator === 'IS_EMPTY' ? '' : ruleValue.trim(),
      severity: ruleSeverity,
      message: ruleMessage.trim() || cleanName,
      enabled: true,
    };
    const nextRules = editingRuleId
      ? config.customRules.map((r) => (r.id === editingRuleId ? { ...r, ...nextRule } : r))
      : [...config.customRules, nextRule];
    onChangeConfig({ ...config, customRules: nextRules });
    onToast?.('success', editingRuleId ? 'Rule Updated' : 'Rule Added', `"${cleanName}" active hai.`);
    resetRuleForm();
  };

  const ruleAuditRows = useMemo(() => {
    if (!showRuleAudit || config.customRules.length === 0) return [];
    return evaluateCustomRulesAcrossDemands({
      rules: config.customRules,
      archive,
      demandMeta,
      defaultBagWeightKg,
    });
  }, [showRuleAudit, config.customRules, archive, demandMeta, defaultBagWeightKg]);

  // ---------- 3. Custom Message Template Form State ----------
  const [editingTemplateId, setEditingTemplateId] = useState<string | null>(null);
  const [tplName, setTplName] = useState('');
  const [tplChannel, setTplChannel] = useState<CustomTemplateChannel>('whatsapp');
  const [tplBody, setTplBody] = useState(
    'Gaadi: {{vehicleNo}} ({{route}})\nTotal: {{totalBags}} Bags · {{totalMt}} MT\nDriver: {{driverName}} ({{driverMobile}})\n{{partiesList}}'
  );
  const [previewDemandId, setPreviewDemandId] = useState<string>('');
  const [copiedPreview, setCopiedPreview] = useState(false);

  const demandSummaries = useMemo(() => getDistinctDemandSummaries(archive), [archive]);
  const effectivePreviewDemandId =
    previewDemandId && demandSummaries.some((d) => d.demandId === previewDemandId)
      ? previewDemandId
      : demandSummaries[demandSummaries.length - 1]?.demandId || '';

  const previewMatrix = useMemo(() => {
    if (!effectivePreviewDemandId) return null;
    return buildDemandMatrixFromArchiveIds(archive, [effectivePreviewDemandId]);
  }, [archive, effectivePreviewDemandId]);

  const previewRenderedText = useMemo(() => {
    if (!previewMatrix) return '';
    const canonKey = previewMatrix.demandId.trim().toUpperCase();
    const meta = demandMeta[previewMatrix.demandId] || demandMeta[canonKey];
    const obdNo =
      archive.find((r) => r.demandId.trim().toUpperCase() === canonKey)?.sapObdNo || '';
    return renderCustomTemplate({
      template: tplBody,
      matrix: previewMatrix,
      meta,
      obdNo,
      customFields: config.customFields,
      defaultBagWeightKg,
    });
  }, [previewMatrix, tplBody, demandMeta, archive, config.customFields, defaultBagWeightKg]);

  const resetTemplateForm = () => {
    setEditingTemplateId(null);
    setTplName('');
    setTplChannel('whatsapp');
    setTplBody(
      'Gaadi: {{vehicleNo}} ({{route}})\nTotal: {{totalBags}} Bags · {{totalMt}} MT\nDriver: {{driverName}} ({{driverMobile}})\n{{partiesList}}'
    );
  };

  const handleSaveTemplate = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanName = tplName.trim();
    if (!cleanName || !tplBody.trim()) return;
    const nextTpl: CustomMessageTemplate = {
      id: editingTemplateId || slugifyId('ct', cleanName),
      name: cleanName,
      channel: tplChannel,
      body: tplBody,
      enabled: true,
    };
    const nextTemplates = editingTemplateId
      ? config.customTemplates.map((t) => (t.id === editingTemplateId ? { ...t, ...nextTpl } : t))
      : [...config.customTemplates, nextTpl];
    onChangeConfig({ ...config, customTemplates: nextTemplates });
    onToast?.('success', editingTemplateId ? 'Template Updated' : 'Template Added', `"${cleanName}" saved.`);
    resetTemplateForm();
  };

  // ---------- 4. Custom Report & Formula Builder State ----------
  const [editingReportId, setEditingReportId] = useState<string | null>(null);
  const [repName, setRepName] = useState('');
  const [repDataset, setRepDataset] = useState<CustomReportDataset>('ARCHIVE_DEMANDS');
  const [repGroupBy, setRepGroupBy] = useState<CustomReportGroupBy>('ROUTE');
  const [repRouteFilter, setRepRouteFilter] = useState('ALL');
  const [repStatusFilter, setRepStatusFilter] = useState('ALL');
  const [repKeyword, setRepKeyword] = useState('');
  const [repMinBags, setRepMinBags] = useState('');
  const [repMinMt, setRepMinMt] = useState('');
  const [repFormulaLabel, setRepFormulaLabel] = useState('');
  const [repFormulaExpr, setRepFormulaExpr] = useState('');
  const [activeReportId, setActiveReportId] = useState<string>('__DRAFT__');

  const draftReportDef: CustomReportViewDef = useMemo(
    () => ({
      id: editingReportId || '__DRAFT__',
      name: repName.trim() || 'Live Draft Report',
      dataset: repDataset,
      routeFilter: repRouteFilter.trim() || 'ALL',
      statusFilter: repStatusFilter,
      searchKeyword: repKeyword,
      minBags: repMinBags ? Number(repMinBags) || 0 : undefined,
      minMt: repMinMt ? Number(repMinMt) || 0 : undefined,
      groupBy: repGroupBy,
      formulaLabel: repFormulaLabel.trim(),
      formulaExpr: repFormulaExpr.trim(),
      enabled: true,
    }),
    [
      editingReportId,
      repName,
      repDataset,
      repRouteFilter,
      repStatusFilter,
      repKeyword,
      repMinBags,
      repMinMt,
      repGroupBy,
      repFormulaLabel,
      repFormulaExpr,
    ]
  );

  const formulaTestSample = useMemo(() => {
    const clean = repFormulaExpr.trim();
    if (!clean) return null;
    return evaluateSafeFormula(clean, {
      bags: 500,
      qty: 500,
      mt: 25,
      count: 4,
      freight: 15000,
      kanta_mt: 25.1,
    });
  }, [repFormulaExpr]);

  const runningReportDef: CustomReportViewDef = useMemo(() => {
    if (activeReportId !== '__DRAFT__') {
      const found = config.customReports.find((r) => r.id === activeReportId);
      if (found) return found;
    }
    return draftReportDef;
  }, [activeReportId, config.customReports, draftReportDef]);

  const reportResult = useMemo(
    () =>
      runCustomReport({
        report: runningReportDef,
        cleanedData,
        archive,
        fgStock,
        demandMeta,
        customFields: config.customFields,
        defaultBagWeightKg,
      }),
    [runningReportDef, cleanedData, archive, fgStock, demandMeta, config.customFields, defaultBagWeightKg]
  );

  const resetReportForm = () => {
    setEditingReportId(null);
    setRepName('');
    setRepDataset('ARCHIVE_DEMANDS');
    setRepGroupBy('ROUTE');
    setRepRouteFilter('ALL');
    setRepStatusFilter('ALL');
    setRepKeyword('');
    setRepMinBags('');
    setRepMinMt('');
    setRepFormulaLabel('');
    setRepFormulaExpr('');
    setActiveReportId('__DRAFT__');
  };

  const handleSaveReport = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanName = repName.trim();
    if (!cleanName) return;
    if (repFormulaExpr.trim() && formulaTestSample === null) {
      onToast?.('error', 'Formula Error', 'Formula syntax galat hai. Sirf +, -, *, /, (), aur variable names use karein.');
      return;
    }
    const nextRep: CustomReportViewDef = {
      ...draftReportDef,
      id: editingReportId || slugifyId('rep', cleanName),
      name: cleanName,
    };
    const nextReports = editingReportId
      ? config.customReports.map((r) => (r.id === editingReportId ? nextRep : r))
      : [...config.customReports, nextRep];
    onChangeConfig({ ...config, customReports: nextReports });
    setActiveReportId(nextRep.id);
    onToast?.('success', editingReportId ? 'Report Updated' : 'Report Saved', `"${cleanName}" saved.`);
    setEditingReportId(null);
  };

  // ---------- Config Import / Export / Starter Presets ----------
  const handleLoadStarterPresets = () => {
    const starter = createStarterCustomBuilderPresets();
    const fieldIds = new Set(config.customFields.map((f) => f.id));
    const ruleIds = new Set(config.customRules.map((r) => r.id));
    const tplIds = new Set(config.customTemplates.map((t) => t.id));
    const repIds = new Set(config.customReports.map((r) => r.id));

    const merged: CustomBuilderConfig = {
      customFields: [...config.customFields, ...starter.customFields.filter((f) => !fieldIds.has(f.id))],
      customRules: [...config.customRules, ...starter.customRules.filter((r) => !ruleIds.has(r.id))],
      customTemplates: [...config.customTemplates, ...starter.customTemplates.filter((t) => !tplIds.has(t.id))],
      customReports: [...config.customReports, ...starter.customReports.filter((r) => !repIds.has(r.id))],
    };
    onChangeConfig(merged);
    onToast?.('success', 'Starter Pack Loaded', 'Ready-to-use Fields, Rules, Templates aur Reports add ho gaye.');
  };

  const handleExportBuilderJson = () => {
    const payload = JSON.stringify(
      {
        app: 'GaadiDispatch_SelfBuilder',
        exportedAt: new Date().toISOString(),
        customBuilder: config,
      },
      null,
      2
    );
    const blob = new Blob([payload], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `GaadiDispatch_CustomBuilder_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    onToast?.('success', 'Config Exported', 'Custom Builder JSON download ho gaya.');
  };

  const handleImportBuilderJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const txt = await file.text();
      const parsed = JSON.parse(txt) as { customBuilder?: unknown };
      const normalized = normalizeCustomBuilderConfig(parsed?.customBuilder || parsed);
      const count =
        normalized.customFields.length +
        normalized.customRules.length +
        normalized.customTemplates.length +
        normalized.customReports.length;
      if (count === 0) {
        onToast?.('warning', 'Empty File', 'Is JSON me koi custom builder item nahi mila.');
        return;
      }
      onChangeConfig(normalized);
      onToast?.('success', 'Config Imported', `${count} custom item(s) restore ho gaye.`);
    } catch {
      onToast?.('error', 'Import Failed', 'Valid JSON file select karein.');
    }
  };

  const handleDownloadReportCsv = () => {
    const csv = buildCustomReportCsv(reportResult);
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${(runningReportDef.name || 'Custom_Report').replace(/[^a-zA-Z0-9_-]+/g, '_')}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const availableRoutes = useMemo(() => {
    const set = new Set<string>();
    archive.forEach((r) => r.route && set.add(r.route.trim().toUpperCase()));
    cleanedData.forEach((r) => r.route && set.add(r.route.trim().toUpperCase()));
    return Array.from(set).sort();
  }, [archive, cleanedData]);

  return (
    <div className="space-y-4">
      {/* Header Surface */}
      <div className="bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="min-w-0">
          <div className="flex items-center gap-2">
            <Wrench className="w-4 h-4 text-cyan-700 shrink-0" />
            <h1 className="text-base font-semibold text-slate-900">
              Self-Builder Studio (Future Requirements Manager)
            </h1>
          </div>
          <p className="text-xs text-slate-600 mt-0.5">
            Bina coding ke naye Demand Fields, Check Rules, WhatsApp Templates aur Formula Reports banayein — sabhi PC aur Cloud Sync par auto-save hota hai.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleLoadStarterPresets}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-cyan-900 bg-cyan-50 border border-cyan-300 hover:bg-cyan-100 rounded-md whitespace-nowrap"
          >
            <Sparkles className="w-3.5 h-3.5 text-cyan-700" />
            Load Starter Pack
          </button>
          <button
            type="button"
            onClick={() => importInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <Upload className="w-3.5 h-3.5" />
            Import JSON
          </button>
          <input
            ref={importInputRef}
            type="file"
            accept=".json"
            onChange={(e) => void handleImportBuilderJson(e)}
            className="hidden"
          />
          <button
            type="button"
            onClick={handleExportBuilderJson}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export JSON
          </button>
          {(config.customFields.length > 0 ||
            config.customRules.length > 0 ||
            config.customTemplates.length > 0 ||
            config.customReports.length > 0) && (
            <button
              type="button"
              onClick={() => onChangeConfig(createEmptyCustomBuilderConfig())}
              className="gd-ui-btn inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-red-700 bg-red-50 border border-red-200 hover:bg-red-100 rounded-md whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Clear All
            </button>
          )}
        </div>
      </div>

      {/* Sub-navigation Tabs */}
      <div className="bg-white border border-slate-200 rounded-lg p-1.5 flex flex-wrap gap-1.5">
        {[
          { id: 'fields' as const, label: 'Custom Fields', count: config.customFields.length, icon: Layers },
          { id: 'rules' as const, label: 'Validation Rules', count: config.customRules.length, icon: ShieldAlert },
          { id: 'templates' as const, label: 'Message Templates', count: config.customTemplates.length, icon: MessageSquareText },
          { id: 'reports' as const, label: 'Reports & Formulas', count: config.customReports.length, icon: BarChart3 },
        ].map((tab) => {
          const Icon = tab.icon;
          const active = section === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              onClick={() => setSection(tab.id)}
              className={`gd-subtab-btn inline-flex items-center gap-2 px-3 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap ${
                active
                  ? 'bg-slate-900 text-white'
                  : 'text-slate-700 hover:bg-slate-100'
              }`}
            >
              <Icon className="w-3.5 h-3.5" />
              <span>{tab.label}</span>
              <span
                className={`font-mono-num text-[11px] ${
                  active ? 'text-slate-300' : 'text-slate-500'
                }`}
              >
                {tab.count}
              </span>
            </button>
          );
        })}
      </div>

      {/* ==================== SECTION 1: CUSTOM FIELDS ==================== */}
      {section === 'fields' && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
          <form
            onSubmit={handleSaveField}
            className="lg:col-span-5 bg-white border border-slate-200 rounded-lg p-4 space-y-3"
          >
            <div className="flex items-center justify-between">
              <h2 className="text-sm font-semibold text-slate-900">
                {editingFieldId ? 'Edit Custom Field' : 'Add New Truck / Demand Field'}
              </h2>
              {editingFieldId && (
                <button
                  type="button"
                  onClick={resetFieldForm}
                  className="text-xs text-slate-500 hover:text-slate-800"
                >
                  Cancel Edit
                </button>
              )}
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Field Label (Name)
              </label>
              <input
                type="text"
                required
                value={fieldLabel}
                onChange={(e) => setFieldLabel(e.target.value)}
                placeholder="e.g. Tarpaulin Seal No / Weighbridge Name / Bilty No"
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-cyan-700"
              />
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Input Type
                </label>
                <select
                  value={fieldType}
                  onChange={(e) => setFieldType(e.target.value as CustomDemandFieldType)}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                >
                  <option value="text">Text</option>
                  <option value="number">Number</option>
                  <option value="date">Date</option>
                  <option value="select">Dropdown Options</option>
                  <option value="checkbox">Yes / No Toggle</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Default Value (Optional)
                </label>
                <input
                  type="text"
                  value={fieldDefault}
                  onChange={(e) => setFieldDefault(e.target.value)}
                  placeholder="Optional default"
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                />
              </div>
            </div>

            {fieldType === 'select' ? (
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Dropdown Options (Comma Separated)
                </label>
                <input
                  type="text"
                  value={fieldOptionsCsv}
                  onChange={(e) => setFieldOptionsCsv(e.target.value)}
                  placeholder="e.g. To-Pay, Paid, Monthly Contract"
                  className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-md"
                />
              </div>
            ) : (
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Hint / Placeholder
                </label>
                <input
                  type="text"
                  value={fieldPlaceholder}
                  onChange={(e) => setFieldPlaceholder(e.target.value)}
                  placeholder="e.g. Enter seal number..."
                  className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-md"
                />
              </div>
            )}

            <div className="space-y-1.5 pt-1 border-t border-slate-100 text-xs text-slate-700">
              <label className="flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={fieldShowHeader}
                  onChange={(e) => setFieldShowHeader(e.target.checked)}
                />
                Show inside Demand View Header &amp; Gate Pass Strip
              </label>
              <label className="flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={fieldShowWhatsApp}
                  onChange={(e) => setFieldShowWhatsApp(e.target.checked)}
                />
                Auto-include in WhatsApp Dispatch Slip
              </label>
              <label className="flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={fieldShowReports}
                  onChange={(e) => setFieldShowReports(e.target.checked)}
                />
                Show as Column in Custom Reports
              </label>
            </div>

            <button
              type="submit"
              className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-cyan-800 hover:bg-cyan-900 rounded-md"
            >
              <Plus className="w-3.5 h-3.5" />
              {editingFieldId ? 'Update Custom Field' : 'Add Custom Field'}
            </button>
          </form>

          <div className="lg:col-span-7 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex items-center justify-between">
              <h2 className="text-sm font-semibold text-slate-900">
                Active Custom Fields ({config.customFields.length})
              </h2>
              <span className="text-xs text-slate-500">
                Demand View ke Gate Pass editor me turant dikhenge
              </span>
            </div>

            {config.customFields.length === 0 ? (
              <div className="border border-dashed border-slate-200 rounded-lg px-4 py-8 text-center text-xs text-slate-500">
                Abhi koi custom field nahi bani hai. Left form se banayein ya upar "Load Starter Pack" dabayein.
              </div>
            ) : (
              <div className="divide-y divide-slate-100 border border-slate-200 rounded-md overflow-hidden">
                {config.customFields.map((f) => (
                  <div
                    key={f.id}
                    className="px-3 py-2.5 flex flex-wrap items-center justify-between gap-3 hover:bg-slate-50"
                  >
                    <div className="min-w-0">
                      <div className="flex items-center gap-2">
                        <span className="text-xs font-semibold text-slate-900">{f.label}</span>
                        <span className="text-[11px] font-mono-num text-slate-500">
                          {f.type} · {`{{cf:${f.id}}}`}
                        </span>
                      </div>
                      <div className="text-[11px] text-slate-500 mt-0.5">
                        {[
                          f.showOnDemandHeader ? 'Demand Header' : null,
                          f.showInWhatsApp ? 'WhatsApp Slip' : null,
                          f.showInReports ? 'Reports' : null,
                          f.options && f.options.length > 0 ? `Options: ${f.options.join(', ')}` : null,
                        ]
                          .filter(Boolean)
                          .join(' · ')}
                      </div>
                    </div>

                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() =>
                          onChangeConfig({
                            ...config,
                            customFields: config.customFields.map((x) =>
                              x.id === f.id ? { ...x, enabled: !x.enabled } : x
                            ),
                          })
                        }
                        className={`px-2 py-1 text-[11px] font-medium rounded border ${
                          f.enabled
                            ? 'bg-emerald-50 border-emerald-300 text-emerald-800'
                            : 'bg-slate-100 border-slate-300 text-slate-500'
                        }`}
                      >
                        {f.enabled ? 'Enabled' : 'Paused'}
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setEditingFieldId(f.id);
                          setFieldLabel(f.label);
                          setFieldType(f.type);
                          setFieldOptionsCsv((f.options || []).join(', '));
                          setFieldDefault(f.defaultValue || '');
                          setFieldPlaceholder(f.placeholder || '');
                          setFieldShowHeader(f.showOnDemandHeader);
                          setFieldShowWhatsApp(f.showInWhatsApp);
                          setFieldShowReports(f.showInReports);
                        }}
                        className="p-1.5 text-slate-600 hover:text-slate-900 border border-slate-200 rounded"
                        title="Edit field"
                      >
                        <Pencil className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          onChangeConfig({
                            ...config,
                            customFields: config.customFields.filter((x) => x.id !== f.id),
                          })
                        }
                        className="p-1.5 text-red-600 hover:text-red-800 border border-red-200 rounded"
                        title="Delete field"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {/* ==================== SECTION 2: VALIDATION RULES ==================== */}
      {section === 'rules' && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
          <form
            onSubmit={handleSaveRule}
            className="lg:col-span-5 bg-white border border-slate-200 rounded-lg p-4 space-y-3"
          >
            <div className="flex items-center justify-between">
              <h2 className="text-sm font-semibold text-slate-900">
                {editingRuleId ? 'Edit Check Rule' : 'Add Dispatch Check / Alert Rule'}
              </h2>
              {editingRuleId && (
                <button
                  type="button"
                  onClick={resetRuleForm}
                  className="text-xs text-slate-500 hover:text-slate-800"
                >
                  Cancel Edit
                </button>
              )}
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Rule Title
              </label>
              <input
                type="text"
                required
                value={ruleName}
                onChange={(e) => setRuleName(e.target.value)}
                placeholder="e.g. Heavy Truck > 35 MT / Missing Seal Check"
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-md"
              />
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Check What
                </label>
                <select
                  value={ruleMetric}
                  onChange={(e) => {
                    const next = e.target.value as CustomRuleMetric;
                    setRuleMetric(next);
                    if (next === 'MISSING_DRIVER' || next === 'MISSING_OBD') {
                      setRuleOperator('IS_EMPTY');
                    }
                  }}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                >
                  <option value="TOTAL_MT">Total Weight (MT)</option>
                  <option value="TOTAL_BAGS">Total Bags</option>
                  <option value="UTILIZATION_PCT">Truck Utilization (%)</option>
                  <option value="PARTY_COUNT">Party Stops Count</option>
                  <option value="MISSING_DRIVER">Driver Name</option>
                  <option value="MISSING_OBD">SAP OBD No</option>
                  <option value="CUSTOM_FIELD">Custom Field Value</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Severity
                </label>
                <select
                  value={ruleSeverity}
                  onChange={(e) => setRuleSeverity(e.target.value as CustomRuleSeverity)}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                >
                  <option value="warn">Warning Banner</option>
                  <option value="block">Critical Alert</option>
                  <option value="info">Info Reminder</option>
                </select>
              </div>
            </div>

            {ruleMetric === 'CUSTOM_FIELD' && (
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Target Custom Field
                </label>
                <select
                  value={ruleCustomFieldId}
                  onChange={(e) => setRuleCustomFieldId(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                >
                  <option value="">-- Select Custom Field --</option>
                  {config.customFields.map((cf) => (
                    <option key={cf.id} value={cf.id}>
                      {cf.label} ({cf.type})
                    </option>
                  ))}
                </select>
              </div>
            )}

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Condition
                </label>
                <select
                  value={ruleOperator}
                  onChange={(e) => setRuleOperator(e.target.value as CustomRuleOperator)}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                >
                  <option value="GT">Greater Than (&gt;)</option>
                  <option value="LT">Less Than (&lt;)</option>
                  <option value="EQ">Equals (=)</option>
                  <option value="CONTAINS">Contains Text</option>
                  <option value="IS_EMPTY">Is Empty / Missing</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Threshold / Value
                </label>
                <input
                  type="text"
                  disabled={ruleOperator === 'IS_EMPTY'}
                  value={ruleOperator === 'IS_EMPTY' ? '' : ruleValue}
                  onChange={(e) => setRuleValue(e.target.value)}
                  placeholder={ruleOperator === 'IS_EMPTY' ? 'Not needed' : 'e.g. 35'}
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md disabled:bg-slate-100"
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Alert Message Shown in Demand View
              </label>
              <input
                type="text"
                value={ruleMessage}
                onChange={(e) => setRuleMessage(e.target.value)}
                placeholder="e.g. 35 MT se upar permit check karein"
                className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-md"
              />
            </div>

            <button
              type="submit"
              className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-cyan-800 hover:bg-cyan-900 rounded-md"
            >
              <Plus className="w-3.5 h-3.5" />
              {editingRuleId ? 'Update Rule' : 'Save Rule'}
            </button>
          </form>

          <div className="lg:col-span-7 space-y-4">
            <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex items-center justify-between">
                <h2 className="text-sm font-semibold text-slate-900">
                  Saved Rules ({config.customRules.length})
                </h2>
                <button
                  type="button"
                  onClick={() => setShowRuleAudit((v) => !v)}
                  className="inline-flex items-center gap-1 text-xs font-medium text-cyan-800 hover:underline"
                >
                  <Play className="w-3 h-3" />
                  {showRuleAudit ? 'Hide Live Audit' : 'Run Live Audit'}
                </button>
              </div>

              {config.customRules.length === 0 ? (
                <div className="border border-dashed border-slate-200 rounded-lg px-4 py-6 text-center text-xs text-slate-500">
                  Koi rule set nahi hai. Left side se naya rule banayein.
                </div>
              ) : (
                <div className="divide-y divide-slate-100 border border-slate-200 rounded-md overflow-hidden">
                  {config.customRules.map((r) => (
                    <div
                      key={r.id}
                      className="px-3 py-2 flex flex-wrap items-center justify-between gap-3 hover:bg-slate-50"
                    >
                      <div className="min-w-0">
                        <div className="flex items-center gap-2">
                          <span
                            className={`text-[11px] font-semibold uppercase ${
                              r.severity === 'block'
                                ? 'text-red-700'
                                : r.severity === 'warn'
                                ? 'text-amber-700'
                                : 'text-sky-700'
                            }`}
                          >
                            {r.severity}
                          </span>
                          <span className="text-xs font-semibold text-slate-900">{r.name}</span>
                        </div>
                        <div className="text-[11px] text-slate-500 font-mono-num">
                          {r.metric} {r.operator} {r.value || '(empty)'} · {r.message}
                        </div>
                      </div>

                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() =>
                            onChangeConfig({
                              ...config,
                              customRules: config.customRules.map((x) =>
                                x.id === r.id ? { ...x, enabled: !x.enabled } : x
                              ),
                            })
                          }
                          className={`px-2 py-1 text-[11px] font-medium rounded border ${
                            r.enabled
                              ? 'bg-emerald-50 border-emerald-300 text-emerald-800'
                              : 'bg-slate-100 border-slate-300 text-slate-500'
                          }`}
                        >
                          {r.enabled ? 'Active' : 'Off'}
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setEditingRuleId(r.id);
                            setRuleName(r.name);
                            setRuleMetric(r.metric);
                            setRuleCustomFieldId(r.customFieldId || '');
                            setRuleOperator(r.operator);
                            setRuleValue(r.value);
                            setRuleSeverity(r.severity);
                            setRuleMessage(r.message);
                          }}
                          className="p-1.5 text-slate-600 hover:text-slate-900 border border-slate-200 rounded"
                        >
                          <Pencil className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            onChangeConfig({
                              ...config,
                              customRules: config.customRules.filter((x) => x.id !== r.id),
                            })
                          }
                          className="p-1.5 text-red-600 hover:text-red-800 border border-red-200 rounded"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>

            {showRuleAudit && config.customRules.length > 0 && (
              <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
                <h3 className="text-xs font-semibold text-slate-900">
                  Live Audit Across Saved Trucks ({ruleAuditRows.filter((r) => r.matches.length > 0).length} Flagged / {ruleAuditRows.length} Total)
                </h3>
                {ruleAuditRows.length === 0 ? (
                  <div className="text-xs text-slate-500">Abhi archive me koi demand nahi hai.</div>
                ) : (
                  <div className="max-h-60 overflow-y-auto divide-y divide-slate-100 border border-slate-200 rounded-md">
                    {ruleAuditRows.map((row) => (
                      <div
                        key={row.demandId}
                        className="px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-xs"
                      >
                        <div>
                          <span className="font-mono-num font-semibold text-slate-900">
                            {row.vehicleNo}
                          </span>{' '}
                          <span className="text-slate-500">
                            ({row.demandId} · {row.route} · {row.totalBags} bags · {row.totalMt.toFixed(2)} MT)
                          </span>
                          {row.matches.length > 0 ? (
                            <div className="text-[11px] text-amber-800 mt-0.5 flex flex-wrap items-center gap-2">
                              <AlertTriangle className="w-3 h-3 shrink-0 text-amber-600" />
                              {row.matches.map((m) => `${m.rule.name} [${m.actualLabel}]`).join(' · ')}
                            </div>
                          ) : (
                            <div className="text-[11px] text-emerald-700 mt-0.5">All rules OK</div>
                          )}
                        </div>
                        {onOpenDemand && (
                          <button
                            type="button"
                            onClick={() => onOpenDemand(row.demandId)}
                            className="px-2 py-1 text-[11px] font-medium text-blue-700 border border-blue-200 bg-blue-50 hover:bg-blue-100 rounded whitespace-nowrap"
                          >
                            Open Demand
                          </button>
                        )}
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      )}

      {/* ==================== SECTION 3: MESSAGE TEMPLATES ==================== */}
      {section === 'templates' && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
          <form
            onSubmit={handleSaveTemplate}
            className="lg:col-span-6 bg-white border border-slate-200 rounded-lg p-4 space-y-3"
          >
            <div className="flex items-center justify-between">
              <h2 className="text-sm font-semibold text-slate-900">
                {editingTemplateId ? 'Edit Slip / WhatsApp Template' : 'Create Custom Message Template'}
              </h2>
              {editingTemplateId && (
                <button
                  type="button"
                  onClick={resetTemplateForm}
                  className="text-xs text-slate-500 hover:text-slate-800"
                >
                  Cancel Edit
                </button>
              )}
            </div>

            <div className="grid grid-cols-3 gap-2.5">
              <div className="col-span-2">
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Template Name
                </label>
                <input
                  type="text"
                  required
                  value={tplName}
                  onChange={(e) => setTplName(e.target.value)}
                  placeholder="e.g. Driver Gate SMS / Party Dispatch Note"
                  className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-md"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Channel
                </label>
                <select
                  value={tplChannel}
                  onChange={(e) => setTplChannel(e.target.value as CustomTemplateChannel)}
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                >
                  <option value="whatsapp">WhatsApp</option>
                  <option value="driver">Driver Slip</option>
                  <option value="party">Party Update</option>
                  <option value="office">Office Group</option>
                </select>
              </div>
            </div>

            <div>
              <div className="text-[11px] font-medium text-slate-600 mb-1">
                Click any variable to insert into message:
              </div>
              <div className="flex flex-wrap gap-1">
                {TEMPLATE_VARIABLE_HELPERS.map((v) => (
                  <button
                    key={v.token}
                    type="button"
                    onClick={() => setTplBody((prev) => `${prev}${prev.endsWith(' ') || prev.endsWith('\n') || !prev ? '' : ' '}${v.token}`)}
                    className="px-2 py-0.5 text-[11px] font-mono-num bg-slate-100 hover:bg-slate-200 text-slate-800 border border-slate-200 rounded"
                  >
                    {v.label}
                  </button>
                ))}
                {config.customFields.map((cf) => (
                  <button
                    key={cf.id}
                    type="button"
                    onClick={() => setTplBody((prev) => `${prev}${prev.endsWith(' ') || prev.endsWith('\n') || !prev ? '' : ' '}{{cf:${cf.id}}}`)}
                    className="px-2 py-0.5 text-[11px] font-mono-num bg-cyan-50 hover:bg-cyan-100 text-cyan-900 border border-cyan-200 rounded"
                  >
                    + {cf.label}
                  </button>
                ))}
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Template Text
              </label>
              <textarea
                rows={7}
                value={tplBody}
                onChange={(e) => setTplBody(e.target.value)}
                className="w-full px-3 py-2 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-cyan-700"
              />
            </div>

            <button
              type="submit"
              className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-cyan-800 hover:bg-cyan-900 rounded-md"
            >
              <Plus className="w-3.5 h-3.5" />
              {editingTemplateId ? 'Update Template' : 'Save Template'}
            </button>
          </form>

          <div className="lg:col-span-6 space-y-4">
            {/* Live Preview */}
            <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <h2 className="text-sm font-semibold text-slate-900">Live Truck Preview</h2>
                <select
                  value={effectivePreviewDemandId}
                  onChange={(e) => setPreviewDemandId(e.target.value)}
                  className="px-2.5 py-1 text-xs border border-slate-300 rounded-md bg-white max-w-xs"
                >
                  {demandSummaries.length === 0 && <option value="">No Demands in Archive</option>}
                  {demandSummaries.map((d) => (
                    <option key={d.demandId} value={d.demandId}>
                      {d.vehicleNo} · {d.demandId} ({d.route})
                    </option>
                  ))}
                </select>
              </div>

              {previewMatrix ? (
                <>
                  <pre className="p-3 bg-slate-50 border border-slate-200 rounded-md text-xs font-mono-num whitespace-pre-wrap text-slate-800 max-h-56 overflow-y-auto">
                    {previewRenderedText}
                  </pre>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={async () => {
                        const ok = await copyTextToClipboard(previewRenderedText, 'Custom Template Preview');
                        if (ok) {
                          setCopiedPreview(true);
                          setTimeout(() => setCopiedPreview(false), 1600);
                        }
                      }}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
                    >
                      {copiedPreview ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5" />}
                      {copiedPreview ? 'Copied!' : 'Copy Message'}
                    </button>
                    <a
                      href={buildWhatsAppShareUrl(
                        (demandMeta[previewMatrix.demandId] || demandMeta[previewMatrix.demandId.toUpperCase()])?.driverMobile || '',
                        previewRenderedText
                      )}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md"
                    >
                      <ExternalLink className="w-3.5 h-3.5" />
                      Send on WhatsApp
                    </a>
                  </div>
                </>
              ) : (
                <div className="text-xs text-slate-500 border border-dashed border-slate-200 rounded-md p-4 text-center">
                  Preview dekhne ke liye kam se kam ek Demand create karein.
                </div>
              )}
            </div>

            {/* Saved Templates */}
            <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
              <h3 className="text-xs font-semibold text-slate-900">
                Saved Templates ({config.customTemplates.length}) — Demand View toolbar me direct available
              </h3>
              {config.customTemplates.length === 0 ? (
                <div className="text-xs text-slate-500">Koi saved template nahi hai.</div>
              ) : (
                <div className="divide-y divide-slate-100 border border-slate-200 rounded-md">
                  {config.customTemplates.map((t) => (
                    <div
                      key={t.id}
                      className="px-3 py-2 flex items-center justify-between gap-2 hover:bg-slate-50"
                    >
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-slate-900">{t.name}</div>
                        <div className="text-[11px] text-slate-500 truncate">
                          {t.channel.toUpperCase()} · {t.body.replace(/\n/g, ' ')}
                        </div>
                      </div>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => {
                            setEditingTemplateId(t.id);
                            setTplName(t.name);
                            setTplChannel(t.channel);
                            setTplBody(t.body);
                          }}
                          className="p-1.5 text-slate-600 hover:text-slate-900 border border-slate-200 rounded"
                        >
                          <Pencil className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            onChangeConfig({
                              ...config,
                              customTemplates: config.customTemplates.filter((x) => x.id !== t.id),
                            })
                          }
                          className="p-1.5 text-red-600 hover:text-red-800 border border-red-200 rounded"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* ==================== SECTION 4: CUSTOM REPORTS & FORMULAS ==================== */}
      {section === 'reports' && (
        <div className="space-y-4">
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
            <form
              onSubmit={handleSaveReport}
              className="lg:col-span-5 bg-white border border-slate-200 rounded-lg p-4 space-y-3"
            >
              <div className="flex items-center justify-between">
                <h2 className="text-sm font-semibold text-slate-900">
                  {editingReportId ? 'Edit Custom Report' : 'Build Custom Report / Formula View'}
                </h2>
                {editingReportId && (
                  <button
                    type="button"
                    onClick={resetReportForm}
                    className="text-xs text-slate-500 hover:text-slate-800"
                  >
                    New Report
                  </button>
                )}
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Report Title
                </label>
                <input
                  type="text"
                  required
                  value={repName}
                  onChange={(e) => {
                    setRepName(e.target.value);
                    setActiveReportId('__DRAFT__');
                  }}
                  placeholder="e.g. Route Dispatch + Handling Cost @12/Bag"
                  className="w-full px-3 py-1.5 text-xs border border-slate-300 rounded-md"
                />
              </div>

              <div className="grid grid-cols-2 gap-2.5">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Data Source
                  </label>
                  <select
                    value={repDataset}
                    onChange={(e) => {
                      setRepDataset(e.target.value as CustomReportDataset);
                      setActiveReportId('__DRAFT__');
                    }}
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                  >
                    <option value="ARCHIVE_DEMANDS">Saved Demands / Trucks</option>
                    <option value="PENDING_ORDERS">Pending Orders (SAP)</option>
                    <option value="FG_STOCK">FG Godown Stock</option>
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Group By
                  </label>
                  <select
                    value={repGroupBy}
                    onChange={(e) => {
                      setRepGroupBy(e.target.value as CustomReportGroupBy);
                      setActiveReportId('__DRAFT__');
                    }}
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                  >
                    <option value="NONE">Detailed Rows (No Grouping)</option>
                    <option value="ROUTE">Route-Wise</option>
                    <option value="VEHICLE">Vehicle-Wise</option>
                    <option value="PARTY">Party / Dealer-Wise</option>
                    <option value="SKU">Product / SKU-Wise</option>
                  </select>
                </div>
              </div>

              <div className="grid grid-cols-3 gap-2">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Route
                  </label>
                  <select
                    value={repRouteFilter}
                    onChange={(e) => {
                      setRepRouteFilter(e.target.value);
                      setActiveReportId('__DRAFT__');
                    }}
                    className="w-full px-2 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                  >
                    <option value="ALL">ALL Routes</option>
                    {availableRoutes.map((rt) => (
                      <option key={rt} value={rt}>
                        {rt}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Status
                  </label>
                  <select
                    value={repStatusFilter}
                    onChange={(e) => {
                      setRepStatusFilter(e.target.value);
                      setActiveReportId('__DRAFT__');
                    }}
                    className="w-full px-2 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                  >
                    <option value="ALL">All Status</option>
                    {repDataset === 'ARCHIVE_DEMANDS' && (
                      <>
                        <option value="PUNCHED">SAP Punched</option>
                        <option value="UNPUNCHED">Unpunched / Planned</option>
                      </>
                    )}
                    {repDataset === 'PENDING_ORDERS' && (
                      <>
                        <option value="OK">Clear Orders</option>
                        <option value="CREDIT_BLOCKED">Credit Hold / Overdue</option>
                      </>
                    )}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Min Bags
                  </label>
                  <input
                    type="number"
                    min={0}
                    value={repMinBags}
                    onChange={(e) => {
                      setRepMinBags(e.target.value);
                      setActiveReportId('__DRAFT__');
                    }}
                    placeholder="0"
                    className="w-full px-2 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md"
                  />
                </div>
              </div>

              <div className="grid grid-cols-2 gap-2.5">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Keyword Filter
                  </label>
                  <input
                    type="text"
                    value={repKeyword}
                    onChange={(e) => {
                      setRepKeyword(e.target.value);
                      setActiveReportId('__DRAFT__');
                    }}
                    placeholder="Party / SKU / Gaadi..."
                    className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Min Tonnage (MT)
                  </label>
                  <input
                    type="number"
                    min={0}
                    step={0.1}
                    value={repMinMt}
                    onChange={(e) => {
                      setRepMinMt(e.target.value);
                      setActiveReportId('__DRAFT__');
                    }}
                    placeholder="0"
                    className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md"
                  />
                </div>
              </div>

              {/* Calculated Formula Column */}
              <div className="pt-2 border-t border-slate-100 space-y-2">
                <div className="text-xs font-semibold text-slate-800">
                  Optional Calculated Formula Column
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <input
                    type="text"
                    value={repFormulaLabel}
                    onChange={(e) => {
                      setRepFormulaLabel(e.target.value);
                      setActiveReportId('__DRAFT__');
                    }}
                    placeholder="Column Label (e.g. Handling Rs)"
                    className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md"
                  />
                  <input
                    type="text"
                    value={repFormulaExpr}
                    onChange={(e) => {
                      setRepFormulaExpr(e.target.value);
                      setActiveReportId('__DRAFT__');
                    }}
                    placeholder="e.g. bags * 12 or mt * 850"
                    className="px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md"
                  />
                </div>
                <div className="flex flex-wrap items-center gap-1 text-[11px] text-slate-500">
                  <span>Vars:</span>
                  {['bags', 'mt', 'count', 'freight', 'kanta_mt'].map((v) => (
                    <button
                      key={v}
                      type="button"
                      onClick={() => {
                        setRepFormulaExpr((p) => (p ? `${p} ${v}` : v));
                        setActiveReportId('__DRAFT__');
                      }}
                      className="px-1.5 py-0.5 bg-slate-100 hover:bg-slate-200 rounded font-mono-num text-slate-800"
                    >
                      {v}
                    </button>
                  ))}
                  {repFormulaExpr.trim() && (
                    <span
                      className={`ml-auto font-mono-num ${
                        formulaTestSample === null ? 'text-red-600' : 'text-emerald-700'
                      }`}
                    >
                      {formulaTestSample === null
                        ? 'Syntax error'
                        : `Test (500b/25T) = ${formulaTestSample}`}
                    </span>
                  )}
                </div>
              </div>

              <button
                type="submit"
                className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-cyan-800 hover:bg-cyan-900 rounded-md"
              >
                <Plus className="w-3.5 h-3.5" />
                {editingReportId ? 'Update Saved Report' : 'Save Report View'}
              </button>
            </form>

            {/* Saved Reports + Live Output */}
            <div className="lg:col-span-7 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => setActiveReportId('__DRAFT__')}
                    className={`px-2.5 py-1 text-xs font-medium rounded border ${
                      activeReportId === '__DRAFT__'
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    Live Draft
                  </button>
                  {config.customReports.map((rp) => (
                    <div key={rp.id} className="inline-flex items-center">
                      <button
                        type="button"
                        onClick={() => setActiveReportId(rp.id)}
                        className={`px-2.5 py-1 text-xs font-medium rounded-l border ${
                          activeReportId === rp.id
                            ? 'bg-cyan-800 text-white border-cyan-800'
                            : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                        }`}
                      >
                        {rp.name}
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setEditingReportId(rp.id);
                          setRepName(rp.name);
                          setRepDataset(rp.dataset);
                          setRepGroupBy(rp.groupBy);
                          setRepRouteFilter(rp.routeFilter);
                          setRepStatusFilter(rp.statusFilter);
                          setRepKeyword(rp.searchKeyword);
                          setRepMinBags(rp.minBags ? String(rp.minBags) : '');
                          setRepMinMt(rp.minMt ? String(rp.minMt) : '');
                          setRepFormulaLabel(rp.formulaLabel || '');
                          setRepFormulaExpr(rp.formulaExpr || '');
                          setActiveReportId(rp.id);
                        }}
                        className="px-1.5 py-1 text-xs bg-white border-t border-b border-slate-300 text-slate-600 hover:text-slate-900"
                        title="Edit report"
                      >
                        <Pencil className="w-3 h-3" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          onChangeConfig({
                            ...config,
                            customReports: config.customReports.filter((x) => x.id !== rp.id),
                          });
                          if (activeReportId === rp.id) setActiveReportId('__DRAFT__');
                        }}
                        className="px-1.5 py-1 text-xs bg-white border border-slate-300 rounded-r text-red-600 hover:text-red-800"
                        title="Delete report"
                      >
                        <Trash2 className="w-3 h-3" />
                      </button>
                    </div>
                  ))}
                </div>

                <button
                  type="button"
                  onClick={handleDownloadReportCsv}
                  disabled={reportResult.rows.length === 0}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded disabled:opacity-40 whitespace-nowrap"
                >
                  <FileText className="w-3.5 h-3.5" />
                  Export CSV
                </button>
              </div>

              <div className="text-xs text-slate-600 flex flex-wrap items-center gap-3 font-mono-num">
                <span>Rows: {reportResult.rows.length}</span>
                <span>·</span>
                <span>Bags: {reportResult.totalBags.toLocaleString()}</span>
                <span>·</span>
                <span>MT: {reportResult.totalMt.toFixed(2)}</span>
                {reportResult.formulaTotal !== null && (
                  <>
                    <span>·</span>
                    <span className="font-semibold text-cyan-800">
                      {runningReportDef.formulaLabel || 'Formula'} Sum: {reportResult.formulaTotal.toLocaleString()}
                    </span>
                  </>
                )}
              </div>

              <div className="border border-slate-200 rounded-md overflow-x-auto max-h-[420px] overflow-y-auto">
                <table className="min-w-full text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 sticky top-0">
                    <tr>
                      {reportResult.columns.map((c) => (
                        <th
                          key={c.key}
                          className={`px-3 py-2 font-semibold text-slate-700 whitespace-nowrap ${
                            c.align === 'right' ? 'text-right' : 'text-left'
                          }`}
                        >
                          {c.label}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {reportResult.rows.length === 0 ? (
                      <tr>
                        <td
                          colSpan={reportResult.columns.length}
                          className="px-4 py-8 text-center text-slate-500"
                        >
                          Is filter ke mutabik koi row nahi mili.
                        </td>
                      </tr>
                    ) : (
                      reportResult.rows.map((row) => (
                        <tr key={row.id} className="hover:bg-slate-50">
                          {reportResult.columns.map((c) => (
                            <td
                              key={c.key}
                              className={`px-3 py-1.5 whitespace-nowrap ${
                                c.align === 'right'
                                  ? 'text-right font-mono-num text-slate-900'
                                  : 'text-left text-slate-800'
                              }`}
                            >
                              {typeof row.cells[c.key] === 'number'
                                ? (row.cells[c.key] as number).toLocaleString()
                                : String(row.cells[c.key] ?? '—')}
                            </td>
                          ))}
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
});
