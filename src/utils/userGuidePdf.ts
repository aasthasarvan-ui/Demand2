import { jsPDF } from 'jspdf';

export interface GuideSectionBlock {
  heading: string;
  steps: string[];
  tip?: string;
}

export interface GuideChapter {
  id: string;
  number: string;
  title: string;
  subtitle: string;
  blocks: GuideSectionBlock[];
}

export const USER_GUIDE_CHAPTERS: GuideChapter[] = [
  {
    id: 'overview',
    number: '01',
    title: 'Quick Overview & Role Desk Modes',
    subtitle: 'End-to-end dispatch workflow, free offline PWA app, aur Billing / Godown / Gate modes.',
    blocks: [
      {
        heading: '1. App Kya Karta Hai (End-to-End Dispatch Cycle)',
        steps: [
          'Morning Pending Orders Import: SAP VA05 / ZSD pending Excel/CSV (.xlsx, .xls, .xlsm, .csv) upload karein. App automatic DR Code, Column AA (POS), Column AB (Party Name), Agency No, Route, Open Qty, aur Credit-Block / Overdue Days warnings detect karta hai.',
          'Morning FG Stock + Daytime Mill Production: Opening Finished Goods (MB52) upload karein. Din bhar Mill Production Receipts & Scheduled Pipeline add karte rahein — nayi Pending file upload karne par bhi Live FG Stock kabhi reset nahi hota.',
          'Typed-Sequence & Route-Wise Demand Building: Gaadi loading order (e.g. "81 14 205") mein party sequence daalkar 1-click Colour-Coded Demand Matrix (CLR-001, CLR-002...) banayein, ya Route-Wise Multi-Truck Auto-Packer chalayein.',
          'SAP OBD Punch + Godown LIFO + Kanta + Freight MIS: VL10B / VL01N / .vbs script se SAP punch karein, LIFO slip se godown load karein, Kanta Guard weight check karein, QR Challan print karein aur Monthly MIS + Freight Excel nikaalein.',
        ],
        tip: 'Unique Colour Code sequence CLR-001 se lagataar badhta hai aur "18. Start New Dispatch Day" (Alt+Shift+N) par bhi repeat nahi hota jab tak aap Hard Reset na karein.',
      },
      {
        heading: '2. Role Desk Modes (Billing / Godown / Gate)',
        steps: [
          'Billing Mode (Full ERP): Sabhi 17 sheets khulti hain — Quick Input, Route Plan, Live FG & Mill, Demand View, Row-Wise, SAP Punch, Archive, Cleaned Data, Loading Floor, Freight & MIS.',
          'Godown Mode (Focused): Sirf Loading Floor + Gate Queue, Live FG & Mill Pipeline, Demand View, Product Tally aur Partial Materials dikhte hain.',
          'Gate Mode (Weighbridge & Security): Empty Truck Gate Queue reporting tokens, Loading Floor Kanta Guard, A5 QR Challans aur Freight Settlement Ledger focus rehta hai.',
        ],
        tip: 'Sidebar ke "All Tabs" button se Godown ya Gate mode mein bhi temporarily koi bhi ERP tab open kar sakte hain.',
      },
    ],
  },
  {
    id: 'morning',
    number: '02',
    title: 'Morning Setup, FG Re-Upload Math & Pending Sync',
    subtitle: 'Opening FG vs Daytime Mill, exact 200 -> 100 -> 300 FG re-upload logic, aur Smart Reconcile.',
    blocks: [
      {
        heading: '1. Morning First Step (Subah 9:00 AM)',
        steps: [
          'Top bar mein "Import Pending File" (Alt+I) click karke SAP Pending Orders Excel/CSV upload karein.',
          'Route Plan (Alt+2) ya Live FG & Mill (Alt+3) tab mein Opening FG Stock (MB52 / Excel) import karein. App upload ka exact timestamp (fgBaselineAt) note kar leta hai.',
          'FG Stock Deduction Mode select karein: "UNPUNCHED" (Recommended) — jab tak gaadi ka SAP OBD nahi banta, uska demand qty Reserved mein dikhega; SAP OBD punch hote hi woh Live FG se apne-aap release ho jayega.',
        ],
      },
      {
        heading: '2. Din Mein Naya FG Stock Upload Logic (Exact 200 -> 100 -> 300 Example)',
        steps: [
          'Morning State: Maan lijiye subah FG Stock 200 bags tha. Aapne 100 bags ki Demand #1 banayi -> Live Available Stock 200 - 100 = 100 bags dikha.',
          'SAP Billing + Naya Stock Add: Thodi der baad SAP mein 100 bags ki billing (invoice/OBD) ho gayi aur factory mein 200 naye bags ban kar SAP total FG Stock 300 ho gaya.',
          'Fresh 300 FG Upload Result: Jab aap fresh 300 bags ka FG Stock dubara upload karte hain, app naya baseline timestamp (fgBaselineAt) set karta hai aur Demand #1 (chahe Marked SAP Punched ho ya pre-upload timestamp ki ho) ko 300 se DUBARA MINUS NAHI karta — Live Stock poora 300 hi rehta hai.',
          'Nayi Demand ke Baad: Ab jab aap upload ke baad nayi Demand #2 (e.g. 120 bags) banate hain, toh sirf nayi Demand #2 hi subtract hogi aur Live Stock = 300 - 120 = 180 bags dikhega.',
        ],
        tip: 'Rule: Kisi bhi purani gaadi (pre-upload) ka qty sirf tab minus hoga agar aap manually uski demand "9. Mark OBD" ke bina naye timestamp par edit/save karein. Punched demands kabhi re-deduct nahi hotin.',
      },
      {
        heading: '3. Din Mein Dobara Fresh Pending Orders File Upload Karne Par',
        steps: [
          'Smart Reconcile Modal: Jab aap dobara Pending Orders upload karte hain aur Archive mein un-deducted demands maujood hain, app "Smart Pending Re-upload Reconciliation" popup kholta hai.',
          'Tick / Untick Rule: Jin trucks ki SAP Invoice/OBD ban chuki hai (SAP already minus kar chuka hai), unhe UNTICK chhod dein. Sirf Un-punched trucks ko TICK rakhein taaki app unki qty Cleaned Data se subtract karke double-booking rok sake.',
          'Pending Upload Diff (Alt+Shift+F): Har re-upload ke baad Diff Report dikhati hai kaun se naye SO add hue, kaun se SO cancel hue, aur kis order ki qty badhi/ghati.',
        ],
      },
    ],
  },
  {
    id: 'quick_input',
    number: '03',
    title: 'Quick Input, Gate Queue & Route Planner',
    subtitle: 'Typed sequence demand, FIFO, Credit alerts, WhatsApp order parser, aur Auto-Packer.',
    blocks: [
      {
        heading: '1. Quick Input (Alt+1) & Master Sheet (Ctrl+Alt+V) Auto-Fill',
        steps: [
          'Master Sheet (Ctrl+Alt+V): Permanent Vehicle Directory (Gaadi No, Transporter, Driver Mobile, Cap MT, Default Route) aur Party/DR/Agency/Route Master maintain karein — Pending File & Archive se 1-click Sync ya Excel Import/Export karein.',
          'Vehicle History Auto-Record & Suggestions: Kisi bhi Gaadi Number type karte hi (e.g. "1446") populated chips & Master capacity/driver autofill milte hain. Ctrl+Alt+W se seedha Gaadi No box focus hota hai.',
          'Live Party / DR / AG / POS Typeahead Suggestions: Parties box (ya Manual / Row Edit modals) mein type karte hi clickable Party suggestions dikhte hain; click karte hi us party ki Default Gaadi bhi auto-fill ho sakti hai.',
          'Gate Queue se 1-Click Load: Quick Input ke upar waiting "Gate Queue" strip (ya Loading Floor Alt+9) mein Token #1 gaadi par click karke Vehicle No aur Route auto-fill karein.',
          'Route, Channel & Target Truck: Route filter chunein, Channel mode chunein, aur Party Tokens ("81 14 205") ya Ctrl+Alt+N se sabhi unplanned parties queue karke Ctrl+Enter / Alt+G se Demand banayein.',
        ],
      },
      {
        heading: '2. WhatsApp Order Parser, Route-Wise Plan & Multi-Truck Auto-Packer',
        steps: [
          'WhatsApp Parser (Alt+W): Dealer ka WhatsApp message seedha paste karein — app Gaadi No, party code/name aur quantities parse karke Quick Input mein load kar deta hai.',
          'Route-Wise Plan (Alt+2): Har Route ke pending orders vs Live FG availability dekh kar FIFO allocation karein aur 1 click mein Demand banayein ya Route-wise separate sheets Excel download karein.',
          'Multi-Truck Auto-Packer (Alt+3 / Ctrl+Alt+F -> Auto-Packer): Zyada pending load hone par Route + Truck capacity (e.g. 16 MT) daalein — app automatic balanced trucks split karke multi-demand generate kar deta hai.',
        ],
      },
    ],
  },
  {
    id: 'demand_view',
    number: '04',
    title: 'Demand View Inline Edit, SO Highlighter & Stock Solutions',
    subtitle: 'Har cell par Pencil edit, Edit Header, SO copy progress, Fair Ration, Borrow & Truck Split.',
    blocks: [
      {
        heading: '1. Har Line aur Har Column Par Inline Pencil Edit',
        steps: [
          'Har Column Par Direct Pencil: Demand View table mein har row ke har column par chhota Pencil icon hota hai — Vehicle No, Route, AG No, DR Code, Sales Order, Party Name, aur Channel / POS Remark par seedha click karke inline badal sakte hain (Enter = Save, Esc = Cancel).',
          'Full Row Edit Modal & Header Edit: SR column mein "Edit" button poori row (sabhi party details + sabhi SKU quantities) ek saath edit karne deta hai. "Edit Header" (Alt+Shift+H) Vehicle No, Route, Date/Time, Plan Channel aur POS Code update karta hai.',
          'Quantity, Move & Undo: Har SKU bag cell directly editable hai. Rows ko Up/Down move karein, checkboxes select karke tail stops ko "Split to New Truck" karein, ya galti hone par "Undo" (Alt+Z) dabayein.',
          'Lock & Auto-Save: Auto-Save (Alt+Shift+S) ON hone par har badlaav apne-aap Archive aur Merged/Individual/Row-Wise sheets mein sync hota hai. Demand Lock/Unlock ke liye Alt+Shift+U use karein (Unlock par Supervisor PIN lagega).',
        ],
      },
      {
        heading: '2. Sales Order Copy Highlighter & SAP/WhatsApp Helpers',
        steps: [
          'NEXT -> & DONE Highlight: Jab aap kisi row ka SO copy karte hain, uspe green "DONE" badge aa jata hai aur agla uncopied order amber "NEXT ->" badge se highlight ho jata hai. Multiple SO waali row peela "MULTI SO" dikhati hai.',
          'Fast Copy Shortcuts: Alt+N agla uncopied SO copy karta hai; Alt+C saare SOs copy karta hai; Alt+Shift+Z copy marks reset karta hai; Alt+Shift+K saare unique DR Codes copy karta hai.',
          'WhatsApp Dispatch Slip & Party Update: Alt+Shift+Y se driver + party-wise loading slip copy karein ya "Send WhatsApp" se driver ke mobile par seedha bhejein.',
        ],
      },
      {
        heading: '3. Excel-Style Print Setup, Half-Page (50%) Auto-Fit & Fast Skipped Orders',
        steps: [
          'Half-Page (50%) Auto-Fit Print (Ctrl+Alt+P): Chhoti ya medium Demand ko paper ke upri aadhe (50%) hisse tak fit karne ke liye "Half Page (50%)" ON karein (saath mein dashed Cut/Fold line option PDF aur A4 Print dono mein milta hai).',
          'Excel Page Setup Customization (Alt+Shift+1 / Reset: Ctrl+Alt+L): Font Size (7-13pt), Row Padding (1-14px), Party Column Width, SKU Column Width, margins, orientation, bold numbers aur individual columns (Veh / Route / AG / DR / SO / Remark) Show/Hide apni marzi se set karein.',
          'Direct Demand PDF (.pdf) Export (Alt+Shift+J): Printer dialog ke bina seedhe formatted Full 1-Page ya Half-Page A4 Demand PDF download karein (with embedded QR code & weight summary).',
          'Fast Skipped Orders Drawer (Ctrl+Alt+S): Pending List ya Remaining Balance mein bache skipped orders ko 1 click ("+ Add" ya multi-select) se sidhe active gaadi ya nayi gaadi mein jodein.',
          'Manual Order -> Pending Orders Sync (Alt+M / Alt+Shift+5): Manual Demand Modal mein "Add / Update in Pending Orders" ON rehta hai taaki manual line Remaining Balance mein bhi turant sync rahe.',
        ],
      },
    ],
  },
  {
    id: 'sap_punch',
    number: '05',
    title: 'SAP OBD Punching, Bulk Paste & VL06O Reconciliation',
    subtitle: 'VL10B multi-select, VL01N grid, Windows .vbs script, Bulk OBD aur partial billing match.',
    blocks: [
      {
        heading: '1. SAP Punch List (Alt+6) Workflow',
        steps: [
          'Demand finalize hote hi "4. SAP Punch List" (Alt+L) kholein.',
          'VL10B Upload: "Copy SO List" (Alt+C) dabayein aur SAP VL10B Multiple Selection -> Upload from Clipboard (Shift+F12) use karein. Ek hi DR ke multiple SOs club karne ke liye sky-blue "Collective Delivery Clusters" helper use karein.',
          'VL01N Grid & .vbs Automation: Alt+Shift+L se SO + Material + Qty + SLoc TSV grid copy karein, ya Alt+Shift+X se Windows SAP GUI .vbs script download karke double-click karein.',
          'Rapid Punch Keys Modal: Mouse ke bina Space / Enter / Down Arrow se line-by-line auto-copy & progress track karein.',
        ],
      },
      {
        heading: '2. OBD Number Entry & VL06O Partial Dispatch Reconciliation (100 Planned vs 80 Billed Fix)',
        steps: [
          'Mark Single OBD (Alt+O) ya Bulk Paste OBDs (Alt+Shift+B): SAP se SO + OBD columns paste karke ek click mein sabhi matched demands ko "SAP Punched" mark karein.',
          'VL06O Partial Dispatch 20-Qty Difference Kyon Aata Tha & Kaise Sync Karein: Agar kisi DR ka order Pending 100 tha aur SAP VL06O mein sirf 80 delivery/bill bana, toh Archive Demand mein planned qty abhi bhi 100 likhi rehti hai (isliye 100 Planned - 80 SAP Billed = 20 Short Diff warning dikhti hai).',
          '1-Click "Sync -> SAP Billed Qty": Ab VL06O Reconciler (Alt+V) mein Mismatch rows ke saath seedha "Sync Checked -> SAP Billed Qty" button milta hai. Isse Archive Demand 100 se 80 par update ho jaati hai aur bache hue 20 bags automatically Remaining Balance / Skipped Orders (Ctrl+Alt+S) mein doosri gaadi ke liye free ho jaate hain.',
        ],
        tip: 'VL06O parser Open Quantity / Order Qty / Pending Qty jaise columns ko Delivery Qty se alag rakhta hai taaki 80 delivery kabhi 100 order qty se confuse na ho.',
      },
    ],
  },
  {
    id: 'qr_gate_challan',
    number: '06',
    title: 'Demand QR, Standalone Mode, Gate Queue & A5 Challans',
    subtitle: 'Portal-free QR Excel download, Camera scanner, Empty Truck Tokens, LIFO & Kanta Guard.',
    blocks: [
      {
        heading: '1. Standalone Demand QR Code (PDF + Excel, Zero Site Background)',
        steps: [
          'Demand View mein "Demand QR" (Alt+Q) click karke 2D scannable QR card banayein, ya Sheet QR ON/OFF (Alt+Shift+3) rakhein.',
          'Standalone QR Scan Result (?qrd=...): Jab koi phone camera ya QR app se code scan karta hai, toh app ka ERP portal / main site background mein BILKUL nahi khulta aur na hi site kholne ka koi button dikhta hai — sirf Demand PDF + Excel document view open hota hai.',
          'Scan hote hi formatted Demand PDF (.pdf) aur Demand Excel (.xlsx) download hoti hai, aur mobile/PC screen par live embedded A4 Demand PDF preview + 1-tap Download PDF / Download Excel buttons dikhte hain.',
          'QR Scanner Modal (Alt+Shift+Q): Office ya Gate PC par live Camera ya QR image/screenshot upload karke bhi kisi bhi Demand QR ko turant decode aur PDF/Excel download kar sakte hain.',
        ],
      },
      {
        heading: '2. Empty Truck Gate Queue, LIFO Slip & Kanta Tolerance Guard',
        steps: [
          'Empty Truck Gate Queue: Loading Floor (Alt+9) mein gate par khadi khaali gaadiyon ko Reporting Token #1, #2, #3 issue karein (Gaadi No, Transporter, Driver Mobile, Cap MT, Route) taaki FIFO order mein pehle aayi gaadi ko pehle load mile aur detention na lage.',
          'Godown LIFO Reverse Loading Slip (Alt+F): SLoc ke hisaab se grouped slip jismein sabse aakhiri drop party ko Step #1 par rakha jata hai taaki godown loader pehle andar rakhe.',
          'Dock Stage & Kanta Guard: PLANNED -> GATE IN -> LOADING -> KANTA -> OUT track karein. Kanta Net MT mein Planned MT se +/-250 kg se zyada antar hone par Red Guard alert aata hai aur "OUT" karne ke liye Override Reason zaroori hai.',
          'A5 Gate Challan (Alt+T) & Batch A5 (Alt+Shift+A): Code-39 Barcode + 2D QR wali A5 Driver Gate Pass print karein.',
        ],
      },
    ],
  },
  {
    id: 'freight_mis_excel',
    number: '07',
    title: 'Freight Settlement, Monthly MIS & Excel / JSON Backups',
    subtitle: 'Transporter billing ledger, Route MT analytics, 17-sheet workbook, VBA kit & backups.',
    blocks: [
      {
        heading: '1. Transporter Freight Ledger & Monthly MIS (Alt+0)',
        steps: [
          'Freight Ledger View: Sabhi dispatched demands ka Planned MT, Kanta Net MT, Base Freight (Per-MT ya Fixed master rate), Detention Hours/Charge aur Extra Adjustment track karein. Status: PENDING -> APPROVED -> SETTLED.',
          'Auto-Fill Rates: Vehicle Master mein rate save karne ke baad 1 click mein sabhi gaadiyon ke missing freight rates fill karein.',
          'Monthly MIS & Route Breakdown Report: Month filter chunein — (1) Transporter-Wise Freight Summary, (2) Route-Wise Dispatch MT & Share %, aur (3) Party-Wise Volume & Credit Alert ranking dekhein aur 4-sheet MIS Excel export karein.',
        ],
      },
      {
        heading: '2. Excel Export, VBA Macro Kit & Full Workspace Backup',
        steps: [
          'Export Workbook (Alt+E): Live =SUM() formulas, sheet tab colours, Route Summary, FG Stock Master aur Product Tally ke saath poori multi-sheet .xlsx download karein. Single Demand sheet ke liye Alt+Shift+E dabayein.',
          'Excel + VBA Macro Kit (Alt+Shift+V): Desktop Excel automation ke liye ready-made VBA macros copy/export karein.',
          'Snapshots & Full JSON Backup (Alt+B): Snapshot backups banayein, Archive .xlsx import/export karein, ya poora workspace (orders, masters, rates, SLOC, rules) ek .json file mein save/restore karein.',
        ],
      },
    ],
  },
  {
    id: 'cloud_pin_faq',
    number: '08',
    title: 'Cloud Sync, Supervisor PIN, EOD & Troubleshooting FAQ',
    subtitle: 'Multi-PC real-time join code, 4-digit PIN lock, EOD wizard aur A4 print / Excel tips.',
    blocks: [
      {
        heading: '1. Multi-PC Cloud Sync (Alt+Shift+C) & Supervisor PIN Guard (Alt+K)',
        steps: [
          'Cloud Sync: Google Sign-In karke Join Code (e.g. GD-7K4M9P) banayein. Godown aur Gate PC par wahi Join Code daalkar live data, Dock Stage, Gate Queue aur FG Stock sync rakhein.',
          'Supervisor 4-Digit PIN Guard (Alt+K): 4-digit PIN set karne ke baad bina PIN verification ke koi bhi operator Hard Reset, Clear Workspace/Archive, Delete Demand, Start New Day ya SAP Punched/Locked Demand Unlock nahi kar payega.',
        ],
      },
      {
        heading: '2. EOD Closing Wizard (Alt+Shift+W) & Printing / Import FAQ',
        steps: [
          'EOD Closing Wizard: Sham ko shift close karte waqt Un-punched Demands alert, Opening vs Closing FG Stock variance, Archive Excel backup aur WhatsApp Shift Handover text ek hi jagah milta hai.',
          'A4 1-Page Print Clean Spacing (Ctrl+P): Print mode mein Product Description automatic Product Code ke size mein wrap hoti hai aur kam rows par auto-scaled font & padding poora A4 page cleanly bharti hai.',
          'SAP Columns Supported: Credit Block, Credit Control, Billing Block, Credit Status, CMGST, FAKSK, Credit Hold, Overdue Days, Overdue Amount, Col AA (POS) aur Col AB (Party Name).',
          'Offline PWA & Demo Removal: Browser install button se PC par offline app install karein. Demo data hatane ke liye Sidebar mein "Remove Demo Data" dabayein (refresh par bhi wapas nahi aayega).',
        ],
      },
    ],
  },
  {
    id: 'shortcuts_ref',
    number: '09',
    title: 'Complete Keyboard Shortcuts Reference (All 85+ Keys)',
    subtitle: 'Har button, Tab, Demand row/print/PDF tool, Master Sheet, Skipped Drawer aur modal ka shortcut chart.',
    blocks: [
      {
        heading: '1. Core Dispatch Operations, Master Sheet & Fast Skipped Drawer',
        steps: [
          'Ctrl+Enter / Alt+G -> 1. Generate Demand | Ctrl+Alt+W -> Focus Gaadi No Input',
          'Ctrl+Alt+N -> Queue All Unplanned Parties | Ctrl+Alt+S -> Fast Skipped Orders Drawer (+ Add to Truck)',
          'Ctrl+Alt+V -> Open Master Sheet (Vehicle Directory + DR/AG/Route Master)',
          'Ctrl+S / Alt+S -> 2. Save Edited Demand | Alt+Shift+S -> Toggle Auto-Save ON/OFF',
          'Alt+P -> 3. Preview Saved Demand | Alt+L -> 4. Generate SAP Punch List',
          'Alt+B -> 5. Backup Archive Manager | Ctrl+Alt+T -> Instant Backup Snapshot + .xlsx',
          'Alt+D -> 6. Deduct Archived Qty | Alt+Backspace -> 7. Delete Demand & Sync (PIN guarded)',
          'Alt+Y -> 8. Daily Vehicle Summary | Alt+O -> 9. Mark SAP OBD | Alt+R -> 10. Remaining Balance',
          'Alt+I -> 11. Import SAP Pending File | Alt+A -> 12. Apply All & Sync Everything',
          'Alt+Shift+N -> 18. Start New Dispatch Day | Alt+Shift+Backspace -> Clear Quick Input',
          'Alt+M -> 19. Manual / POS Entry Modal | Alt+Shift+5 -> Add Manual Order to Active Truck',
          'Alt+U -> 20. Route-Wise Plan & FG Stock | Alt+X -> 21. Manual Demand Excel (FG500014)',
        ],
      },
      {
        heading: '2. Demand View Inline Edit, Excel Page Setup, Half-Page Print & Copy',
        steps: [
          'Ctrl+P -> Print A4 Sheet | Ctrl+Alt+P -> Toggle Half-Page (50%) Auto-Fit Print (with Cut Line)',
          'Alt+Shift+1 -> Excel Print Page Setup Bar (Font pt, Row px, Col Widths, Columns Show/Hide) | Ctrl+Alt+L -> Reset Page Setup',
          'Alt+Shift+J -> Download 1-Page / Half-Page Demand PDF (.pdf) | Alt+/ -> Toggle Demand Tools Strip',
          'Alt+Shift+4 -> Toggle Add Party Bar | Alt+Shift+6 -> Toggle Change Gaadi No',
          'Alt+Shift+7 / Ctrl+Alt+G -> Toggle Driver & Gate Pass Bar | Alt+Shift+H -> Edit Demand Header',
          'Alt+Shift+8 / Ctrl+Alt+C -> Copy Full Demand Matrix (Excel TSV) | Alt+Shift+9 -> Copy Party Dispatch Update',
          'Alt+N -> Copy Next Uncopied SO (Amber NEXT ->) | Alt+C -> Copy All Unique SOs',
          'Alt+Shift+Z -> Reset Copied SO Marks | Alt+Shift+K -> Copy All Unique DR Codes',
          'Alt+Shift+L -> Copy SAP VL01N TSV Grid | Alt+Shift+X -> Download SAP VL01N .vbs Script',
          'Alt+Shift+Y -> Copy Formatted WhatsApp Dispatch Slip | Ctrl+Alt+M -> Save Weekly Milk-Run Template',
          'Alt+Shift+U -> Lock / Unlock Active Demand (PIN guarded) | Alt+Z -> Undo Demand Edit',
          'Ctrl+Alt+R -> Fair Ration Short Stock | Alt+Shift+O -> Borrow Stock | Alt+Shift+R -> Resize/Split',
          'Alt+Shift+E / Ctrl+Alt+E -> Export Active Sheet (.xlsx) | Alt+E -> Export Full Workbook (.xlsx)',
        ],
      },
      {
        heading: '3. Godown, Gate Queue, QR, MIS, Role Desk & System Utilities',
        steps: [
          'Alt+Q -> Demand QR Card | Alt+Shift+Q -> Camera / Image QR Scanner | Alt+Shift+3 -> Toggle Sheet QR',
          'Ctrl+Alt+Q -> Jump to Loading Floor & Open New Empty Truck Gate Token Form',
          'Ctrl+Alt+K -> Cycle Role Desk Mode (BILLING -> GODOWN -> GATE)',
          'Alt+T -> A5 Driver Gate Challan (QR + Barcode) | Alt+Shift+A -> Batch A5 Challans (All Trucks)',
          'Alt+F -> LIFO Reverse Unloading-Order Loading Slip (Godown SLoc)',
          'Alt+V -> VL06O Billing Reconciliation Audit (+ Sync 80 vs 100 diff) | Alt+Shift+B -> Bulk Paste SAP OBDs',
          'Alt+Shift+0 -> Export Monthly MIS Excel Workbook (.xlsx) | Ctrl+Alt+D -> FG Stock Template (.xlsx)',
          'Alt+W -> WhatsApp Dealer Order Parser | Alt+Shift+F -> Pending Upload Diff Report',
          'Alt+Shift+W -> EOD Closing Wizard | Alt+Shift+C -> Multi-PC Cloud Sync',
          'Alt+Shift+V -> Excel + VBA Macro Kit | Ctrl+Alt+B -> Full JSON Backup | Ctrl+Alt+H -> Hard Reset',
          'Alt+K -> Supervisor 4-Digit PIN Guard | Alt+J -> Open User Guide | Alt+Shift+2 -> Download Guide PDF',
          'Alt+Shift+T -> Themes & Table Density | Ctrl+K -> Global Search | F1 / Alt+H / ? -> Shortcuts Help',
        ],
      },
      {
        heading: '4. All Workbook Tabs Navigation (Visible Badges on Sidebar & Top Tabs)',
        steps: [
          'Alt+1 -> Quick Input | Alt+2 -> Route-Wise Plan | Alt+3 / Ctrl+Alt+F -> Live FG & Mill Pipeline',
          'Alt+4 -> Demand View | Alt+5 -> Row-Wise Demand | Alt+6 -> SAP Punch List',
          'Alt+7 -> Demand Archive | Alt+8 / Ctrl+Alt+I -> Cleaned Data (Pending Orders)',
          'Alt+9 -> Loading Floor & Gate Queue | Alt+0 / Ctrl+Alt+Y -> Freight Ledger & Monthly MIS',
          'Ctrl+Alt+V -> Master Sheet (Vehicle Directory + DR/AG/Route Catalog)',
          'Alt+Shift+G -> All Demands Merged | Alt+Shift+I -> All Demands Individual',
          'Alt+Shift+D -> Dispatch Register | Alt+Shift+P -> Product Tally | Alt+Shift+M -> Partial Materials',
        ],
        tip: 'Ab har Sidebar Tab, Header Action Button, Quick Input Button aur Demand View Button ke upar uska Keyboard Shortcut likha hai — bina yaad kiye fast kaam karein.',
      },
    ],
  },
];

function toPdfAscii(input: string): string {
  return String(input || '')
    .replace(/[\u2014\u2013]/g, '-')
    .replace(/\u2192/g, '->')
    .replace(/\u2194/g, '<->')
    .replace(/\u2022/g, '*')
    .replace(/\u20B9/g, 'Rs.')
    .replace(/\u2026/g, '...')
    .replace(/\u2264/g, '<=')
    .replace(/\u2265/g, '>=')
    .replace(/\u2260/g, '!=')
    .replace(/\u2713|\u2714|\u2705/g, '[OK]')
    .replace(/\u232B/g, 'Backspace')
    .replace(/\u21E7/g, 'Shift')
    .replace(/\u00B1/g, '+/-')
    .replace(/[^\x20-\x7E\n\r]/g, '');
}

export function buildUserGuidePdfDoc(brandName = 'GaadiDispatch'): jsPDF {
  const cleanBrand = brandName.trim() || 'GaadiDispatch';
  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 14;
  const maxWidth = pageWidth - marginX * 2;
  let y = 18;
  let pageNo = 1;

  const drawFooter = (pNum: number) => {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(100, 116, 139);
    doc.line(marginX, pageHeight - 13, pageWidth - marginX, pageHeight - 13);
    doc.text(
      toPdfAscii(`${cleanBrand} - Complete Vehicle Demand, FG Pipeline & SAP OBD Operations Manual`),
      marginX,
      pageHeight - 8
    );
    doc.text(`Page ${pNum}`, pageWidth - marginX, pageHeight - 8, { align: 'right' });
  };

  const ensureSpace = (neededMm: number) => {
    if (y + neededMm > pageHeight - 18) {
      drawFooter(pageNo);
      doc.addPage();
      pageNo += 1;
      y = 16;
    }
  };

  // Cover Header Banner
  doc.setFillColor(30, 58, 138);
  doc.roundedRect(marginX, y, maxWidth, 28, 2, 2, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(16);
  doc.setTextColor(255, 255, 255);
  doc.text(toPdfAscii(`${cleanBrand} - Complete User Guide & SOP`), marginX + 5, y + 10.5);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9.5);
  doc.setTextColor(219, 234, 254);
  doc.text(
    toPdfAscii('Vehicle Demand Matrix, Live FG & Mill Pipeline, SAP OBD, Gate Queue, MIS & All 50+ Shortcuts'),
    marginX + 5,
    y + 17.5
  );
  doc.setFontSize(8.5);
  doc.text(
    toPdfAscii(
      `Generated: ${new Date().toLocaleDateString('en-IN', {
        day: '2-digit',
        month: 'short',
        year: 'numeric',
      })} | Offline PWA, Standalone QR & Multi-PC Cloud Sync Ready`
    ),
    marginX + 5,
    y + 23.5
  );
  y += 34;

  // Quick Index Table (supports 9 chapters cleanly: 5 left, 4 right)
  const leftCount = Math.ceil(USER_GUIDE_CHAPTERS.length / 2);
  const indexBoxH = 14 + leftCount * 5.2;
  doc.setFillColor(241, 245, 249);
  doc.roundedRect(marginX, y, maxWidth, indexBoxH, 1.5, 1.5, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text('QUICK CHAPTER INDEX (ALL 9 CHAPTERS)', marginX + 4, y + 6);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.2);
  doc.setTextColor(51, 65, 85);
  USER_GUIDE_CHAPTERS.forEach((ch, idx) => {
    const col = idx < leftCount ? 0 : 1;
    const row = col === 0 ? idx : idx - leftCount;
    const tx = marginX + 4 + col * 90;
    const ty = y + 12 + row * 5.2;
    const shortTitle = toPdfAscii(`${ch.number}. ${ch.title}`);
    doc.text(shortTitle.length > 48 ? `${shortTitle.slice(0, 46)}..` : shortTitle, tx, ty);
  });
  y += indexBoxH + 7;

  // Chapters
  for (const ch of USER_GUIDE_CHAPTERS) {
    ensureSpace(22);
    doc.setFillColor(239, 246, 255);
    doc.setDrawColor(191, 219, 254);
    doc.roundedRect(marginX, y, maxWidth, 13, 1.5, 1.5, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10.8);
    doc.setTextColor(30, 58, 138);
    doc.text(toPdfAscii(`CHAPTER ${ch.number}: ${ch.title}`), marginX + 3.5, y + 5.5);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.9);
    doc.setTextColor(71, 85, 105);
    doc.text(toPdfAscii(ch.subtitle), marginX + 3.5, y + 10.4);
    y += 16.5;

    for (const block of ch.blocks) {
      ensureSpace(14);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9.4);
      doc.setTextColor(15, 23, 42);
      doc.text(toPdfAscii(block.heading), marginX, y);
      y += 4.8;

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8.6);
      doc.setTextColor(30, 41, 59);

      for (const step of block.steps) {
        const cleanStep = toPdfAscii(step);
        const lines = doc.splitTextToSize(`* ${cleanStep}`, maxWidth - 4) as string[];
        ensureSpace(lines.length * 4.2 + 2);
        doc.text(lines, marginX + 2, y);
        y += lines.length * 4.05 + 1.15;
      }

      if (block.tip) {
        const tipLines = doc.splitTextToSize(
          `TIP: ${toPdfAscii(block.tip)}`,
          maxWidth - 8
        ) as string[];
        const boxH = tipLines.length * 4 + 4;
        ensureSpace(boxH + 3);
        doc.setFillColor(254, 249, 195);
        doc.setDrawColor(253, 224, 71);
        doc.roundedRect(marginX + 2, y, maxWidth - 4, boxH, 1, 1, 'FD');
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(8.1);
        doc.setTextColor(113, 63, 18);
        doc.text(tipLines, marginX + 4.5, y + 4.2);
        y += boxH + 3;
      } else {
        y += 1.5;
      }
    }
    y += 3;
  }

  drawFooter(pageNo);
  return doc;
}

export function downloadUserGuidePdf(brandName = 'GaadiDispatch'): void {
  const cleanBrand = brandName.trim() || 'GaadiDispatch';
  const safePrefix = cleanBrand.replace(/[^a-zA-Z0-9_-]/g, '_');
  const doc = buildUserGuidePdfDoc(cleanBrand);
  doc.save(`${safePrefix}_Complete_User_Guide.pdf`);
}
