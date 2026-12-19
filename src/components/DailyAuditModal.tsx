import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  ClipboardCheck,
  Info,
  X,
} from 'lucide-react';
import { DailyAuditIssue } from '../types/demand';

interface DailyAuditModalProps {
  open: boolean;
  onClose: () => void;
  issues: DailyAuditIssue[];
  dateLabel: string;
  onJumpToTab: (tabId: string, demandId?: string) => void;
}

export const DailyAuditModal: React.FC<DailyAuditModalProps> = ({
  open,
  onClose,
  issues,
  dateLabel,
  onJumpToTab,
}) => {
  const [filter, setFilter] = useState<'ALL' | 'error' | 'warning' | 'info'>('ALL');

  const counts = useMemo(() => {
    let error = 0;
    let warning = 0;
    let info = 0;
    for (const i of issues) {
      if (i.severity === 'error') error += 1;
      else if (i.severity === 'warning') warning += 1;
      else info += 1;
    }
    return { error, warning, info };
  }, [issues]);

  const visible = useMemo(() => {
    if (filter === 'ALL') return issues;
    return issues.filter((i) => i.severity === filter);
  }, [issues, filter]);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-2xl max-h-[88vh] flex flex-col overflow-hidden">
        <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between gap-3 bg-slate-50">
          <div className="min-w-0">
            <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
              <ClipboardCheck className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>Daily Dispatch Sanity &amp; Audit Check ({dateLabel})</span>
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Zero Freight, Over-Rate, Gate-OUT Pending POD, Negative FG, Expired Vehicles aur Overdue Aging check.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-md hover:bg-slate-200/70 shrink-0"
            aria-label="Close"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-4 py-2.5 border-b border-slate-200 bg-white flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-1.5 text-xs">
            <button
              type="button"
              onClick={() => setFilter('ALL')}
              className={`px-2.5 py-1 rounded-md font-semibold border ${
                filter === 'ALL'
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              All ({issues.length})
            </button>
            <button
              type="button"
              onClick={() => setFilter('error')}
              className={`px-2.5 py-1 rounded-md font-semibold border ${
                filter === 'error'
                  ? 'bg-red-700 text-white border-red-700'
                  : 'bg-red-50 text-red-900 border-red-200 hover:bg-red-100'
              }`}
            >
              Critical ({counts.error})
            </button>
            <button
              type="button"
              onClick={() => setFilter('warning')}
              className={`px-2.5 py-1 rounded-md font-semibold border ${
                filter === 'warning'
                  ? 'bg-amber-700 text-white border-amber-700'
                  : 'bg-amber-50 text-amber-900 border-amber-200 hover:bg-amber-100'
              }`}
            >
              Warnings ({counts.warning})
            </button>
            <button
              type="button"
              onClick={() => setFilter('info')}
              className={`px-2.5 py-1 rounded-md font-semibold border ${
                filter === 'info'
                  ? 'bg-blue-700 text-white border-blue-700'
                  : 'bg-blue-50 text-blue-900 border-blue-200 hover:bg-blue-100'
              }`}
            >
              Aging / Info ({counts.info})
            </button>
          </div>
        </div>

        <div className="p-4 overflow-y-auto space-y-2.5 flex-1">
          {visible.length === 0 ? (
            <div className="py-10 text-center space-y-2">
              <CheckCircle2 className="w-10 h-10 text-emerald-600 mx-auto" />
              <div className="text-sm font-bold text-slate-900">
                Sab Bilkul Clean Hai!
              </div>
              <div className="text-xs text-slate-500">
                Koi missing freight, negative FG stock, expired gaadi ya audit issue nahi mila.
              </div>
            </div>
          ) : (
            visible.map((issue) => (
              <div
                key={issue.id}
                className={`p-3 rounded-lg border flex flex-wrap items-center justify-between gap-2.5 ${
                  issue.severity === 'error'
                    ? 'bg-red-50/70 border-red-200'
                    : issue.severity === 'warning'
                    ? 'bg-amber-50/70 border-amber-200'
                    : 'bg-blue-50/60 border-blue-200'
                }`}
              >
                <div className="flex items-start gap-2.5 min-w-0 flex-1">
                  {issue.severity === 'error' ? (
                    <AlertCircle className="w-4 h-4 text-red-700 shrink-0 mt-0.5" />
                  ) : issue.severity === 'warning' ? (
                    <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
                  ) : (
                    <Info className="w-4 h-4 text-blue-700 shrink-0 mt-0.5" />
                  )}
                  <div className="min-w-0">
                    <div className="text-xs font-bold text-slate-900">
                      [{issue.category}] {issue.title}
                    </div>
                    <div className="text-[11px] text-slate-700 mt-0.5 break-words">
                      {issue.detail}
                    </div>
                  </div>
                </div>
                {issue.targetTab && (
                  <button
                    type="button"
                    onClick={() => {
                      onJumpToTab(issue.targetTab!, issue.demandId);
                      onClose();
                    }}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-semibold text-slate-900 bg-white border border-slate-300 hover:bg-slate-100 rounded-md shrink-0"
                  >
                    <span>Fix / Open</span>
                    <ArrowRight className="w-3 h-3" />
                  </button>
                )}
              </div>
            ))
          )}
        </div>

        <div className="px-4 py-2.5 border-t border-slate-200 bg-slate-50 flex items-center justify-end">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md"
          >
            Close
          </button>
        </div>
      </div>
    </div>
  );
};
