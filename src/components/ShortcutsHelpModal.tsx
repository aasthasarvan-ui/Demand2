import React from 'react';
import { Keyboard, X } from 'lucide-react';

interface ShortcutsHelpModalProps {
  open: boolean;
  onClose: () => void;
}

interface ShortcutItem {
  keys: string;
  action: string;
  detail: string;
}

const SHORTCUT_GROUPS: Array<{ title: string; items: ShortcutItem[] }> = [
  {
    title: 'Core Dispatch Actions & Quick Input',
    items: [
      { keys: 'Ctrl + Enter  /  Alt + G', action: '1. Generate Demand', detail: 'Create demand from typed Parties & Gaadi No' },
      { keys: 'Ctrl + Alt + W', action: 'Focus Gaadi Number', detail: 'Jump to Quick Input & focus Gaadi No field with truck suggestions (Enter → Rate)' },
      { keys: 'Ctrl + Alt + A', action: 'Focus Freight Rate', detail: 'Focus Gaadi Freight Rate beside Vehicle No (press B/M/F for ₹/Bag, ₹/MT, Fixed ₹, Enter → DR)' },
      { keys: 'Ctrl + Alt + Z', action: 'Focus Parties / DR Code', detail: 'Jump cursor directly into Parties (DR / AG / POS) box for fast code entry' },
      { keys: 'Ctrl + Alt + N', action: 'Queue All Unplanned Parties', detail: 'Append all remaining unplanned parties in Quick Input picker' },
      { keys: 'Ctrl + Alt + S', action: 'Fast Skipped Orders Drawer', detail: 'Open global Skipped/Unplanned orders drawer & + Add to truck in 1 click' },
      { keys: 'Ctrl + Alt + V', action: 'Master Sheet (Vehicle & DR/AG/Route)', detail: 'Open permanent Vehicle Directory & Party/Agency/Route master catalog' },
      { keys: 'Ctrl + S  /  Alt + S', action: '2. Save Edited Demand', detail: 'Save current Demand View edits into Archive' },
      { keys: 'Alt + P', action: '3. Preview Saved Demand', detail: 'Search & load saved Demand by Colour / Gaadi / ID' },
      { keys: 'Alt + L', action: '4. SAP Punch List', detail: 'Generate row-wise OBD_Punch_Sheet' },
      { keys: 'Alt + B  /  Ctrl + Alt + T', action: '5. Backup Archive / Instant Snapshot', detail: 'Open snapshots or instantly create & download colour Archive .xlsx' },
      { keys: 'Alt + D', action: '6. Deduct Archived Qty', detail: 'Subtract planned qty from Cleaned Data' },
      { keys: 'Alt + Backspace', action: '7. Delete Demand & Sync', detail: 'Remove Demand ID & rebuild all sheets (PIN guarded)' },
      { keys: 'Alt + Y', action: '8. Daily Summary', detail: 'Open vehicle-wise dispatch totals' },
      { keys: 'Alt + O', action: '9. Mark SAP OBD', detail: 'Record SAP OBD / Billing number' },
      { keys: 'Alt + R', action: '10. Remaining Balance', detail: 'Compare SAP Open vs Planned qty & + Add Skipped lines' },
      { keys: 'Alt + I', action: '11. Import Pending File', detail: 'Upload new SAP .xlsx / .xls / .csv file' },
      { keys: 'Alt + A', action: '12. Apply All & Sync', detail: 'Normalize IDs, Colour Codes & refresh views' },
      { keys: 'Alt + Shift + N', action: '18. Start New Dispatch Day', detail: 'Auto-backup & clear today Archive, preserve colour counter' },
      { keys: 'Alt + M', action: '19. Manual / POS Entry', detail: 'Open manual missing order / POS modal (syncs to Pending List & Master)' },
      { keys: 'Alt + Shift + 5', action: 'Manual Add to Active Truck', detail: 'Add missing party/SKU line directly inside active truck' },
      { keys: 'Alt + U', action: '20. Route-Wise Plan & FG', detail: 'Open Route-Wise truck planner' },
      { keys: 'Alt + X', action: '21. Manual Demand Excel', detail: 'Upload route Excel (FG500014 auto-map)' },
      { keys: 'Alt + Shift + Backspace', action: 'Clear Quick Input', detail: 'Reset Vehicle No, Parties & Route filter on Quick Input' },
      { keys: 'Ctrl + Alt + 1 .. 4', action: 'Jump to Draft 1 .. 4', detail: 'Switch directly between parallel Gaadi Draft Tabs' },
      { keys: 'Alt + [  /  Alt + ]', action: 'Prev / Next Draft Tab', detail: 'Cycle left or right across open Gaadi Draft Tabs' },
      { keys: 'Alt + =', action: 'New Draft Tab (+)', detail: 'Open a new parallel Gaadi Draft Tab (max 4)' },
    ],
  },
  {
    title: 'Demand View Inline Edit, Excel Print Setup, PDF & Copy Shortcuts',
    items: [
      { keys: 'Ctrl + P', action: 'Print A4 Sheet (Auto-Fit)', detail: 'Print Demand View with Full 1-Page / Half-Page 50% / Excel Page Setup' },
      { keys: 'Ctrl + Alt + P', action: 'Toggle Half-Page (50%) Print', detail: 'Switch between Half-Page 50% Auto-Fit (with cut line) & Full 1-Page A4' },
      { keys: 'Alt + Shift + 1', action: 'Excel Print Page Setup Bar', detail: 'Adjust Font pt, Row Padding px, Party/SKU widths, Dist Chl / Item # ON/OFF, Default & Margins' },
      { keys: 'Ctrl + Alt + L', action: 'Reset Print Page Setup (Default)', detail: 'Restore default Excel-style print widths, font, margins & Dist Chl / Item # visibility' },
      { keys: 'Alt + Shift + J', action: 'Download Demand PDF (.pdf)', detail: 'Export clean 1-Page / Half-Page A4 Demand PDF with Dist Chl, Item # & embedded QR' },
      { keys: 'Alt + /', action: 'Toggle Demand Tools Strip', detail: 'Expand or collapse extra action bar in Demand View' },
      { keys: 'Alt + Shift + 4', action: 'Add Party to Truck Bar', detail: 'Toggle quick AG / DR / SO append bar inside Demand View' },
      { keys: 'Alt + Shift + 6', action: 'Change Gaadi No', detail: 'Toggle vehicle rename input with saved Master suggestions' },
      { keys: 'Alt + Shift + 7  /  Ctrl + Alt + G', action: 'Driver / Gate Pass Strip', detail: 'Edit Driver Name, Mobile, Transporter, LR No & Cap MT' },
      { keys: 'Alt + Shift + H', action: 'Edit Demand Header', detail: 'Edit Vehicle No, Route, Date/Time, Plan Channel & POS Code' },
      { keys: 'Alt + N', action: 'Copy Next Uncopied SO', detail: 'Copies next amber NEXT -> SO and marks it DONE' },
      { keys: 'Alt + C', action: 'Copy All Sales Orders', detail: 'Copies all unique SOs in current view & marks them copied' },
      { keys: 'Alt + Shift + Z', action: 'Reset SO Copy Marks', detail: 'Clear green DONE highlight for active view Sales Orders' },
      { keys: 'Alt + Shift + K', action: 'Copy All DR Codes', detail: 'Copies all unique DR Codes (1 per line) from active sheet' },
      { keys: 'Alt + Shift + L', action: 'Copy SAP VL01N Grid', detail: 'Copies SO + Material + Qty + SLoc TSV grid for active demand' },
      { keys: 'Alt + Shift + 8  /  Ctrl + Alt + C', action: 'Copy Matrix Excel TSV', detail: 'Copies full Demand table ready to paste into Excel (or active SOs)' },
      { keys: 'Alt + Shift + 9', action: 'Copy Party Dispatch Update', detail: 'Copies party-wise dispatch update text for WhatsApp/dealer' },
      { keys: 'Alt + Shift + X', action: 'Download SAP .vbs Script', detail: 'Downloads Windows SAP GUI VL01N script for active demand' },
      { keys: 'Alt + Shift + Y', action: 'Copy WhatsApp Dispatch Slip', detail: 'Copies formatted truck slip with driver, party & bag breakup' },
      { keys: 'Alt + Shift + U', action: 'Lock / Unlock Demand Edits', detail: 'Toggle edit lock on active demand (PIN guarded unlock)' },
      { keys: 'Alt + Shift + S', action: 'Toggle Auto-Save ON/OFF', detail: 'Switch Demand View Auto-Save & Sync mode quickly' },
      { keys: 'Ctrl + Alt + R', action: 'Fair Ration Short Stock', detail: 'Evenly split short FG bags across dealers on active demand' },
      { keys: 'Alt + Shift + O', action: 'Borrow / Swap Stock', detail: 'Shift short SKU bags from another un-punched truck' },
      { keys: 'Alt + Shift + R', action: 'Resize / Split Truck', detail: 'What-if smaller truck simulator & overflow split' },
      { keys: 'Ctrl + Alt + M', action: 'Save Weekly Milk-Run Template', detail: 'Save active truck route & dealer sequence as 1-click Beat template' },
      { keys: 'Alt + Z', action: 'Undo Demand Edit', detail: 'Undo last cell, inline pencil, header, row or column edit' },
      { keys: 'Alt + Shift + E  /  Ctrl + Alt + E', action: 'Export Active Sheet (.xlsx)', detail: 'Download active view (Demand, Master Sheet, Punch, Tally, or MIS) .xlsx' },
      { keys: 'Alt + E', action: 'Export Workbook (.xlsx)', detail: 'Download complete multi-sheet formatted Excel' },
    ],
  },
  {
    title: 'Godown, Gate Queue, QR, MIS, Backups & System Utilities',
    items: [
      { keys: 'Alt + Q', action: 'Demand QR Card', detail: 'Open scannable QR card + PDF/Excel options for active Demand' },
      { keys: 'Alt + Shift + Q', action: 'Scan Demand QR', detail: 'Open Camera / Image QR Scanner for Gate, PDF & Excel download' },
      { keys: 'Alt + Shift + 3', action: 'Toggle Unique QR ON/OFF', detail: 'Show or hide 2D QR code badge on Demand sheets' },
      { keys: 'Ctrl + Alt + Q', action: 'New Empty Truck Gate Token', detail: 'Jump to Loading Floor & open Gate Queue Token # entry form' },
      { keys: 'Alt + T', action: 'A5 Driver Gate Challan', detail: 'Open printable A5 Driver Gate Pass with QR & Barcode' },
      { keys: 'Alt + Shift + A', action: 'Batch A5 Challans', detail: 'Print A5 Gate Challans for all archived trucks at once' },
      { keys: 'Alt + F', action: 'LIFO Reverse Loading Slip', detail: 'Open Godown SLoc grouped LIFO unloading-order loading slip' },
      { keys: 'Alt + V', action: 'VL06O Billing Reconciler', detail: 'Match SAP VL06O delivery/billed qty & 1-click Sync Mismatched Qty' },
      { keys: 'Alt + Shift + B', action: 'Paste Bulk SAP OBDs', detail: 'Paste SO + OBD columns from SAP to mark multiple demands' },
      { keys: 'Alt + Shift + 0', action: 'Export Monthly MIS (.xlsx)', detail: 'Download complete Route MT, Transporter & Party MIS workbook' },
      { keys: 'Ctrl + Alt + K', action: 'Cycle Role Desk Mode', detail: 'Switch quickly between BILLING, GODOWN & GATE workspace modes' },
      { keys: 'Ctrl + Alt + D', action: 'Download FG Stock Template', detail: 'Export FG_Stock_Template.xlsx with current SKUs' },
      { keys: 'Alt + W', action: 'WhatsApp Order Parser', detail: 'Paste dealer WhatsApp order text & auto-parse' },
      { keys: 'Alt + Shift + F', action: 'Pending Upload Diff', detail: 'View newly added, changed & removed SOs from last upload' },
      { keys: 'Alt + Shift + W', action: 'EOD Closing Wizard', detail: 'End-of-day variance check, Archive backup & shift handover' },
      { keys: 'Alt + Shift + C', action: 'Multi-PC Cloud Sync', detail: 'Open Google Workspace Join Code real-time sync modal' },
      { keys: 'Alt + Shift + V', action: 'Excel + VBA Macro Kit', detail: 'Open Excel VBA macro kit & sheet automation tools' },
      { keys: 'Ctrl + Alt + B', action: 'Download Full JSON Backup', detail: 'Export complete workspace backup (.json) with 1 keystroke' },
      { keys: 'Ctrl + Alt + O', action: 'Download Exact Offline HTML (.html)', detail: 'Download standalone .html copy (Sidebar & Backup modal also include Windows Portable & .exe Builder kits)' },
      { keys: 'Ctrl + Alt + H', action: 'Hard Reset Workspace', detail: 'Full fresh reset of orders, stock & CLR-001 (PIN guarded)' },
      { keys: 'Alt + K', action: 'Supervisor 4-Digit PIN Guard', detail: 'Set, change, or remove PIN protecting Reset, Delete & Unlock' },
      { keys: 'Alt + J', action: 'Open User Guide Modal', detail: 'Open 9-chapter operational manual inside app' },
      { keys: 'Alt + Shift + 2', action: 'Download User Guide PDF', detail: 'Instantly download GaadiDispatch_Complete_User_Guide.pdf' },
      { keys: 'Alt + Shift + T', action: 'Themes, Display & Size Control', detail: 'Switch ERP Light/Dark themes, UI Zoom, Sidebar width, Sub-Windows size & Default' },
      { keys: 'F8  /  Ctrl + Alt + \\', action: '1-Click SAP Latest Look (Fiori Horizon)', detail: 'Transform entire app into latest SAP S/4HANA Fiori Horizon view with T-Code bar & status strip' },
      { keys: 'F9  /  /  /  Ctrl + /', action: 'Universal SAP T-Code Search Box', detail: 'Focus SAP T-Code box directly in SAP Mode, or open instant T-Code Quick Jump in Standard & Excel Mode (ZQI01, VL01N, VL06O, MB52, VF04, /n...)' },
      { keys: 'Ctrl + Alt + X', action: '1-Click Excel Workbook View', detail: 'Switch entire app into Excel Ribbon, Formula Bar, Gridlines & Bottom Sheet Tabs' },
      { keys: 'Ctrl + Alt + 7', action: 'Laptop Comfort Fit (1366px / 1440px)', detail: 'Optimize all table row heights, button hit targets, sidebar width & top bar for laptop screens' },
      { keys: 'Ctrl + Alt + 0', action: 'Reset Actual Size (100%)', detail: 'Instantly reset UI Scale 100%, Sidebar 248px, Standard Modals, 1600px Page & Comfortable density' },
    ],
  },
  {
    title: 'All Sheets & Quick Navigation',
    items: [
      { keys: 'Alt + 1', action: 'Quick Input', detail: 'Main dispatch planning console & Gate Queue strip' },
      { keys: 'Alt + 2', action: 'Route-Wise Plan', detail: 'Route allocation vs FG stock' },
      { keys: 'Alt + 3  /  Ctrl + Alt + F', action: 'Live FG & Mill Pipeline', detail: 'FG Stock, Mill Pipeline, Pending Diff & Masters' },
      { keys: 'Alt + 4', action: 'Demand View', detail: 'Editable colour-coded truck matrix (inline Pencil on every cell)' },
      { keys: 'Alt + 5', action: 'Row-Wise Demand', detail: 'Flattened line-by-line view with per-line Edit' },
      { keys: 'Alt + 6', action: 'SAP Punch List', detail: 'VL10B / VL01N ready SAP entry list' },
      { keys: 'Alt + 7', action: 'Demand Archive', detail: 'All saved demands, OBD punch & VL06O reconciler' },
      { keys: 'Alt + 8  /  Ctrl + Alt + I', action: 'Cleaned Data (Pending Orders)', detail: 'Imported SAP pending orders table & Credit alerts' },
      { keys: 'Alt + 9', action: 'Loading Floor & Gate Queue', detail: 'Empty Truck Gate Token #1/#2/#3 board & Dock Stage guard' },
      { keys: 'Ctrl + Alt + J', action: 'Bay Sequence Planner & Autofit Print', detail: 'LIFO bay-wise loading plan, custom L1..Ln chips & single-page A4 landscape autofit slip' },
      { keys: 'Alt + 0  /  Ctrl + Alt + Y', action: 'Freight & Monthly MIS', detail: 'Transporter Ledger, Route MT, Party History & MIS Export' },
      { keys: 'Ctrl + Alt + V', action: 'Master Sheet (Veh / DR / AG)', detail: 'Dedicated Vehicle & Party/DR/Agency/Route master catalog' },
      { keys: 'Alt + Shift + G', action: 'All Demands Merged', detail: 'Consolidated multi-demand matrix sheet' },
      { keys: 'Alt + Shift + I', action: 'All Demands Individual', detail: 'All trucks stacked cleanly for multi-page B&W print' },
      { keys: 'Alt + Shift + D', action: 'Dispatch Register', detail: 'Combined Planned + Open dispatch register sheet' },
      { keys: 'Alt + Shift + P', action: 'Product Tally', detail: 'Godown SKU-wise bags & MT dispatch tally' },
      { keys: 'Alt + Shift + M', action: 'Partial Materials', detail: 'Stock cut & reduced quantity audit log' },
      { keys: 'Ctrl + K', action: 'Quick Search', detail: 'Global search across demands, SOs, DRs & vehicles' },
      { keys: 'F1  /  Alt + H  /  ?', action: 'Keyboard Shortcuts', detail: 'Open or close this complete shortcuts reference' },
    ],
  },
];

export const ShortcutsHelpModal: React.FC<ShortcutsHelpModalProps> = ({ open, onClose }) => {
  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4 no-print">
      <div className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-4xl w-full max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <Keyboard className="w-5 h-5 text-blue-700 shrink-0" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Complete Keyboard Shortcuts Reference (F1 / Alt+H)
              </h2>
              <p className="text-[11px] text-slate-500">
                Har action button, Sheet tab, Demand row/print/PDF tool, Master Sheet &amp; Fast Skipped Drawer ke liye 85+ shortcuts.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 text-slate-400 hover:text-slate-700 rounded"
            aria-label="Close shortcuts guide"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-5 overflow-y-auto flex-1 text-xs">
          {SHORTCUT_GROUPS.map((group) => (
            <div key={group.title} className="space-y-2">
              <h3 className="text-xs font-bold uppercase tracking-wide text-slate-700">
                {group.title}
              </h3>
              <div className="border border-slate-200 rounded-md divide-y divide-slate-100">
                {group.items.map((item) => (
                  <div
                    key={`${group.title}_${item.keys}`}
                    className="px-3.5 py-2 flex flex-wrap items-center justify-between gap-3 hover:bg-slate-50"
                  >
                    <div className="min-w-0">
                      <div className="font-semibold text-slate-900">{item.action}</div>
                      <div className="text-[11px] text-slate-500">{item.detail}</div>
                    </div>
                    <kbd className="px-2 py-1 text-[11px] font-mono-num font-semibold text-slate-800 bg-slate-100 border border-slate-300 rounded shadow-2xs whitespace-nowrap shrink-0">
                      {item.keys}
                    </kbd>
                  </div>
                ))}
              </div>
            </div>
          ))}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between text-xs">
          <span className="text-slate-500">
            Tip: Quick Input mein last-4-digit Gaadi No + Enter, Voice Mic, 1-Click Beats aur checkbox ordered selection use karein · Print Setup mein Dist Chl / Item # ON-OFF &amp; Default button milta hai.
          </span>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md"
          >
            Close (Esc)
          </button>
        </div>
      </div>
    </div>
  );
};
