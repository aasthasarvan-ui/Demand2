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
    subtitle: 'App architecture, free offline PWA hosting, aur Billing / Godown / Gate desk modes.',
    blocks: [
      {
        heading: '1. App Kya Karta Hai (End-to-End Dispatch Cycle)',
        steps: [
          'Morning Pending Orders Import: SAP VA05 / ZSD pending Excel/CSV upload karein. App automatic DR Code, Column AA (POS), Agency No, Route, Open Qty, aur Credit-Block alerts read karta hai.',
          'Morning FG Stock + Daytime Mill Production: Opening Finished Goods (MB52) upload karein. Din bhar Mill Production / Pipeline add karte rahein — Fresh Pending upload karne par bhi Live FG Stock kabhi reset nahi hota.',
          'Typed-Sequence Demand Building: Gaadi loading order (e.g. "81 14 205") mein party queue daalkar 1-click Colour-Coded Demand Matrix (CLR-001, CLR-002...) banayein.',
          'SAP OBD Punch + Godown + Kanta + Freight MIS: VL10B / VL01N / .vbs script se SAP punch karein, LIFO slip se godown load karein, Kanta weight lock karein aur Monthly MIS + Freight Excel nikaalein.',
        ],
        tip: 'Note: Colour sequence CLR-001 se lagataar aage badhta hai aur Start New Day par bhi repeat nahi hota jab tak aap Hard Reset na karein.',
      },
      {
        heading: '2. Role Desk Modes (Billing / Godown / Gate)',
        steps: [
          'Billing Mode (Full ERP): Sabhi 17 sheets khulti hain — Quick Input, Route Plan, SAP Punch, Freight, MIS aur Masters.',
          'Godown Mode (Focused): Sirf Loading Floor + Gate Queue, FG Pipeline, Demand View, Product Tally aur Partial Materials dikhte hain.',
          'Gate Mode (Weighbridge & Security): Gate Queue reporting tokens, Loading Floor Kanta Guard, A5 Challan Print aur Freight Ledger focus rehta hai.',
        ],
        tip: 'Sidebar ke "All Tabs" toggle se Godown/Gate mode mein bhi temporarily koi bhi sheet khol sakte hain.',
      },
    ],
  },
  {
    id: 'morning',
    number: '02',
    title: 'Morning Setup & Re-Upload Sync Logic',
    subtitle: 'SAP Pending Orders, Morning Opening FG Stock, aur din ke beech fresh re-upload ka exact logic.',
    blocks: [
      {
        heading: '1. Morning First Step (Subah 9:00 AM)',
        steps: [
          'Top bar mein "Import Pending File" click karke SAP Pending Orders (.xlsx/.xls/.csv) upload karein.',
          'Route Plan & FG tab (ya FG Pipeline Hub) mein jakar Morning Opening FG Stock (MB52 / Excel) import karein. Ye baseline poore din save rehta hai.',
          'FG Stock Deduction Mode select karein: "UNPUNCHED" (recommended) — yani abhi tak jin trucks ka SAP OBD nahi bana unka reserved stock automatically minus dikhega.',
        ],
      },
      {
        heading: '2. Din Mein Dobara Fresh Pending File Upload Karein Tab Kya Hota Hai?',
        steps: [
          'Scenario: Subah 10 SO (1000 bags) the aur stock 800 bags tha. 1 ghante baad 700 bags ki gaadi plan hui, phir 1500 bags naye orders SAP mein aaye aur 700 ka invoice katne ke baad aapne fresh Pending file + fresh FG stock upload kiya.',
          'Smart Reconcile Modal: Jab aap dobara Pending Orders upload karte hain aur purane Archived demands un-deducted hain, app "Smart Pending Re-upload Reconciliation" kholta hai.',
          'Rule — SAP Punched vs Un-punched: Jin trucks ka SAP Invoice/OBD ban chuka hai (SAP Punched), unhe UNTICK chhod dein (SAP ne already minus kar diya hai). Sirf Un-punched trucks ko TICK rakhein taaki app unhe double-book hone se rok sake.',
          'Fresh FG Stock Upload ke Baad Live FG Pipeline: Opening FG upload karte hi Live FG Pipeline Balance aur Current Demand Stock dono auto-recalculate ho jaate hain.',
        ],
        tip: 'Har naye upload par "Pending Diff" popup dikhata hai ki kaun se naye SO add hue, kaun cancel hue, aur kis party ki qty badhi/ghati.',
      },
    ],
  },
  {
    id: 'quick_input',
    number: '03',
    title: 'Quick Input, Route Plan & Short Stock Recovery',
    subtitle: 'Loading sequence demand banana, Credit-Block alerts, Fair Rationing, Borrow & Truck Split.',
    blocks: [
      {
        heading: '1. Quick Input Mein Demand Kaise Banayein',
        steps: [
          'Loading Floor Gate Queue se waiting gaadi par "Load to Quick Input" dabayein ya manually Gaadi Number type karein (Vehicle Master se capacity & transporter auto-fill hota hai).',
          'Route filter aur Channel (ALL / Standard / POS / Open Market / Self Pickup) chunein. "Oldest First (FIFO)" button purane orders upar laata hai.',
          'Party Tokens box mein AG No, DR Code, POS Code ya SO space/comma se loading sequence mein daalein (e.g. 81 14 205), ya neeche Party Picker se click karke add karein.',
          'Credit-Block Alert check karein: Agar kisi party ke SAP row mein Credit Block / Billing Block / Overdue Days hain, toh red "CREDIT BLOCK / OVERDUE" warning turant dikhegi.',
          '"1. Generate Demand" click karein — Demand View par Colour-Coded Editable Matrix ban jayega.',
        ],
      },
      {
        heading: '2. Stock Kam Padne Par 4 Smart Solutions (Demand View)',
        steps: [
          'Fair Rationing: Jab 1 SKU kam ho aur 3-4 parties maang rahi hon, "Fair Ration (Short)" button sabhi parties ko proportional bags baant deta hai aur cuts ko Partial Materials sheet mein record karta hai.',
          'Borrow / Swap Stock: Doosri un-punched evening gaadi se short material turant apni ready gaadi mein transfer karein.',
          'Hold for Mill Batch: Agar Mill Pipeline mein 1-2 ghante mein maal aane wala hai, "Hold for Mill Batch" toggle on karke ETA likh dein.',
          'Truck Resize / Split: Badi gaadi cancel hokar chhoti gaadi aane par "Resize Truck" simulator se tail stops ko nayi gaadi mein split karein.',
        ],
      },
    ],
  },
  {
    id: 'sap_punch',
    number: '04',
    title: 'SAP OBD Punching, Bulk Paste & VL06O Reconcile',
    subtitle: 'VL10B multi-select copy, VL01N grid, .vbs SAP GUI automation aur VL06O quantity audit.',
    blocks: [
      {
        heading: '1. SAP Punch List Workflow',
        steps: [
          'Demand View finalize hone ke baad "4. SAP Punch List" kholein.',
          'VL10B ke liye "Copy SO List" dabayein aur SAP Multiple Selection -> Upload from Clipboard (Shift+F12) use karein.',
          'Collectively club karne ke liye sky-blue "SAP Collective Delivery Clusters" banner ek hi DR ke multiple SOs ek saath copy karne deta hai.',
          'Automated SAP Entry: "SAP .vbs Script" download karke Windows SAP GUI par double-click karein ya "Rapid Punch Keys" (Space/Enter/Down Arrow) se ek-ek line punch karein.',
        ],
      },
      {
        heading: '2. OBD Number Wapas Chadhaana & Audit',
        steps: [
          'Single OBD: "9. Mark OBD" modal se Demand par OBD number save karein.',
          'Bulk OBD: SAP se SO + OBD columns copy karke "Paste Bulk OBDs" mein daalein — sabhi matched demands ek click mein SAP Punched ho jayengi.',
          'VL06O Reconcile: SAP Delivery/Billing report Excel upload karein — app Planned Qty vs SAP Billed Qty mismatch (short billing) turant pakad leta hai.',
          'Edit Lock Guard: SAP Punched aur Gate OUT demands automatically lock ho jaati hain taaki SAP se mismatch na ho. Supervisor PIN se hi unlock hoga.',
        ],
      },
    ],
  },
  {
    id: 'godown_gate',
    number: '05',
    title: 'Gate Queue, Godown LIFO & Kanta Guard',
    subtitle: 'Empty truck reporting tokens, LIFO unloading loading slip, weighbridge tolerance aur A5 QR Challan.',
    blocks: [
      {
        heading: '1. Empty Truck Gate Queue (Reporting Token Board)',
        steps: [
          'Loading Floor tab ke sabse upar "Empty Truck Gate Queue" panel milta hai.',
          'Jaise hi khali gaadi factory gate par report kare, Gaadi No, Transporter, Driver Mobile aur Cap (MT) daalkar Token #1, #2... issue karein.',
          'Waiting time live track hota hai. Dispatch planner 1 click mein "Load to Quick Input" dabakar FIFO queue ke hisaab se gaadi plan kar sakta hai.',
        ],
      },
      {
        heading: '2. Godown LIFO Loading Slip & Checklist',
        steps: [
          'Demand View mein "LIFO Loader Slip" click karein — Load Step #1 sabse aakhiri drop party hoti hai (ise truck mein sabse pehle andar load karwayein).',
          'Loading Floor par "Check Load" kholkar item-by-item tick mark lagayein aur "Hold" / "Gate In -> Loading -> Kanta -> Out" pipeline stage update karein.',
        ],
      },
      {
        heading: '3. Kanta Tolerance Guard & A5 Barcode Challan',
        steps: [
          'Demand View ya Loading Floor mein Kanta Net MT bharne par app Planned MT se variance check karta hai.',
          'Agar difference +/-150 kg ya +/-3 bags se zyada ho toh red Guard alert dikhta hai aur Kanta Override Reason bharna zaroori hota hai.',
          'A5 Challan (QR) ya Batch A5 se Code-39 barcode aur Scannable Demand QR wali gate slip print karein.',
        ],
      },
    ],
  },
  {
    id: 'freight_mis',
    number: '06',
    title: 'Freight Settlement & Monthly MIS Report',
    subtitle: 'Per-MT / Fixed transporter billing, detention tracking, Route MT aur Monthly MIS Excel export.',
    blocks: [
      {
        heading: '1. Freight Ledger Calculation',
        steps: [
          'Freight & Billing tab mein sabhi archived trucks ka Planned MT, Kanta Net MT, Base Freight, Detention Hours/Charge aur Extra Adjustment ek jagah milta hai.',
          'Vehicle Master mein rate save hone par "Auto-Fill Missing Rates from Master" ek click mein saari gaadiyon ka freight bhar deta hai.',
          'Har trip ka status PENDING -> APPROVED -> SETTLED karein aur Freight Bill No note karein.',
        ],
      },
      {
        heading: '2. Monthly MIS & Transporter Breakdown Report',
        steps: [
          'Freight & Billing tab mein "Monthly MIS & Route Report" view switch karein aur Month dropdown chunein (e.g. Current Month ya All Months).',
          'Ismein 3 executive tables milti hain: (1) Transporter-Wise Freight Summary (Trips, MT, Base+Detention, Settled vs Pending), (2) Route-Wise Dispatch MT & Share %, (3) Party-Wise Volume Ranking Credit Alerts ke saath.',
          '"Export MIS (.xlsx)" button se 4-sheet formatted Excel workbook download karein.',
        ],
      },
    ],
  },
  {
    id: 'sync_security',
    number: '07',
    title: 'Multi-PC Cloud Sync, EOD, PIN & Offline PWA',
    subtitle: 'Google Workspace Join Code sync, Supervisor 4-digit PIN security, JSON backup & offline Windows/Desktop install.',
    blocks: [
      {
        heading: '1. Multi-PC Real-Time Sync (Billing <-> Godown <-> Gate)',
        steps: [
          'Sidebar mein "Multi-PC Cloud Sync" par Google se Sign-In karein. Aapko ek Join Code (e.g. GD-7K4M9P) milega.',
          'Godown aur Gate PC par same Join Code daalkar Join karein — demands, dock stage, Gate Queue, Kanta weight aur Live FG stock real-time sync rahenge.',
        ],
      },
      {
        heading: '2. Supervisor 4-Digit PIN Guard',
        steps: [
          'Sidebar mein "Supervisor PIN" click karke apna 4-digit PIN set karein.',
          'PIN active hone par koi bhi operator galti se Hard Reset, Clear Workspace, Start New Day, Delete Demand ya Locked Demand Unlock bina Supervisor PIN ke nahi kar payega.',
        ],
      },
      {
        heading: '3. EOD Closing, Backups & Free Windows Desktop App (PWA)',
        steps: [
          'Din ke end mein "EOD Closing Wizard" chalayein — un-punched demands, FG variance check, Archive Excel backup aur WhatsApp Shift Handover 1-click mein milta hai.',
          'Full JSON Backup: Archive Backups -> Export Full Workspace (.json) se sab kuch (orders, masters, rates, SLOC, rules) ek file mein save rakhein.',
          'Windows Offline App Install: Browser URL bar mein Install icon (ya header mein "Install App") click karein — bina internet ke bhi billing/godown chalta rahega.',
        ],
      },
    ],
  },
  {
    id: 'troubleshooting',
    number: '08',
    title: 'Important Rules & Troubleshooting FAQ',
    subtitle: 'Common operator doubts, SAP column formats, aur print alignment tips.',
    blocks: [
      {
        heading: 'Aksar Pooche Jaane Waale Sawaal',
        steps: [
          'Print mein fonts chhote kyon nahi dikhte ab? Print A4 (1 Page) automatic product description wrap karta hai aur kam rows hone par breathing padding & font size badha kar clean A4 page bharta hai.',
          'Agar Excel file mein POS Column AA ho? Import automatic Col AA (DR/POS) aur Col AB (Party Name) detect karta hai aur POS channel mark karta hai.',
          'Credit Block columns kaun se naam support hote hain? Credit Block, Credit Control, Billing Block, Credit Status, CMGST, FAKSK, Credit Hold, Overdue Days aur Overdue Amount.',
          'Demo data kaise hatayein? Sidebar ya Quick Input mein "Remove Demo Data" dabayein (ya Supervisor PIN se Clear karein) — refresh par demo wapas nahi aayega.',
        ],
      },
    ],
  },
];

export function generateUserGuidePdfBlobUrl?: never;

export function buildUserGuidePdfDoc(): jsPDF {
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
      'GaadiDispatch - Vehicle Demand, FG Pipeline & SAP OBD Operations Manual',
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
  doc.text('GaadiDispatch — Complete User Guide & SOP', marginX + 5, y + 10.5);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9.5);
  doc.setTextColor(219, 234, 254);
  doc.text(
    'Vehicle Demand Matrix, Live FG & Mill Pipeline, SAP OBD Automation, Gate Queue & Monthly MIS',
    marginX + 5,
    y + 17.5
  );
  doc.setFontSize(8.5);
  doc.text(
    `Generated: ${new Date().toLocaleDateString('en-IN', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
    })} | Offline PWA & Multi-PC Cloud Sync Ready`,
    marginX + 5,
    y + 23.5
  );
  y += 35;

  // Quick Index Table
  doc.setFillColor(241, 245, 249);
  doc.roundedRect(marginX, y, maxWidth, 34, 1.5, 1.5, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text('QUICK CHAPTER INDEX', marginX + 4, y + 6);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(51, 65, 85);
  USER_GUIDE_CHAPTERS.forEach((ch, idx) => {
    const col = idx < 4 ? 0 : 1;
    const row = idx % 4;
    const tx = marginX + 4 + col * 90;
    const ty = y + 12 + row * 5.2;
    doc.text(`${ch.number}. ${ch.title}`, tx, ty);
  });
  y += 41;

  // Chapters
  for (const ch of USER_GUIDE_CHAPTERS) {
    ensureSpace(22);
    doc.setFillColor(239, 246, 255);
    doc.setDrawColor(191, 219, 254);
    doc.roundedRect(marginX, y, maxWidth, 12.5, 1.5, 1.5, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(11);
    doc.setTextColor(30, 58, 138);
    doc.text(`CHAPTER ${ch.number}: ${ch.title}`, marginX + 3.5, y + 5.5);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(71, 85, 105);
    doc.text(ch.subtitle, marginX + 3.5, y + 10.2);
    y += 16;

    for (const block of ch.blocks) {
      ensureSpace(14);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9.5);
      doc.setTextColor(15, 23, 42);
      doc.text(block.heading, marginX, y);
      y += 4.8;

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8.8);
      doc.setTextColor(30, 41, 59);

      for (const step of block.steps) {
        const lines = doc.splitTextToSize(`• ${step}`, maxWidth - 4) as string[];
        ensureSpace(lines.length * 4.2 + 2);
        doc.text(lines, marginX + 2, y);
        y += lines.length * 4.1 + 1.2;
      }

      if (block.tip) {
        const tipLines = doc.splitTextToSize(`TIP: ${block.tip}`, maxWidth - 8) as string[];
        const boxH = tipLines.length * 4 + 4;
        ensureSpace(boxH + 3);
        doc.setFillColor(254, 249, 195);
        doc.setDrawColor(253, 224, 71);
        doc.roundedRect(marginX + 2, y, maxWidth - 4, boxH, 1, 1, 'FD');
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(8.2);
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

export function downloadUserGuidePdf(): void {
  const doc = buildUserGuidePdfDoc();
  doc.save('GaadiDispatch_Complete_User_Guide.pdf');
}
