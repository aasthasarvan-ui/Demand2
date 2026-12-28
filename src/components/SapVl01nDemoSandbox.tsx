import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  BookOpen,
  Bot,
  Check,
  CheckCircle2,
  ClipboardCopy,
  ExternalLink,
  FastForward,
  Pause,
  PauseCircle,
  Play,
  RefreshCw,
  RotateCcw,
  SkipForward,
  StepForward,
  Truck,
  X,
} from 'lucide-react';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  applyDc10SplitsToQueuePayload,
  BatchSplitMode,
  FioriVl01nQueuePayload,
  loadBatchSplitModeSetting,
  loadPauseBeforePgiSetting,
  publishVl01nQueueToExtension,
  saveBatchSplitModeSetting,
  savePauseBeforePgiSetting,
} from '../utils/fioriVl01nExtension';

type SapScreenMode = 'INITIAL' | 'OVERVIEW' | 'ITEM_DETAILS' | 'HEADER';
type OverviewTab = 'Item Overview' | 'Picking' | 'Loading' | 'Shipment' | 'Status Overview';
type HeaderTab = 'Processing' | 'Texts' | 'Custom';
type AtpPolicy = 'FORCE_ATP' | 'SKIP_SHORT' | 'STRICT_STOP';

type ChallengeId =
  | 'partial_300_50'
  | 'multi_batch_104_96'
  | 'suffix_extra_sku'
  | 'short_atp_balance'
  | 'error_skip_retry'
  | 'full_so_pgi'
  | 'nestle_dc10';

interface DemoBatchLine {
  itemNo: string; // e.g. '900001', '900002'
  batch: string;
  sloc: string;
  delivQty: string; // string so empty '' leftover box can be simulated accurately
  pickedQty: string;
  available: number;
  sled: string;
  selected: boolean;
}

interface DemoSapItem {
  itemNo: string;
  material: string;
  description: string;
  uom: string;
  plant: string;
  sloc: string;
  itCa: string;
  delivQty: string; // main line deliv qty (e.g. '250' leftover or '300')
  pickedQty: string;
  available: number;
  batchExpanded: boolean;
  selected: boolean;
  batches: DemoBatchLine[];
}

interface DemoOrderDataset {
  salesOrder: string;
  fromItemDefault: string;
  partyCode: string;
  partyName: string;
  vehicleNo: string;
  demandId: string;
  distChl: string;
  demandLines: Array<{
    itemNo: string;
    materialCode: string;
    qty: number;
  }>;
  sapItems: DemoSapItem[];
  initialBatchExpanded?: boolean;
  errorOnLoad?: string;
}

interface BalanceEntry {
  key: string;
  demandId: string;
  salesOrder: string;
  materialCode: string;
  demandQty: number;
  punchedQty: number;
  remainingQty: number;
  obds: string[];
  status: 'PARTIAL' | 'DONE';
}

interface SkippedOrderEntry {
  id: string;
  salesOrder: string;
  partyCode: string;
  reason: string;
}

interface CapturedObdEntry {
  demandId: string;
  vehicleNo: string;
  salesOrder: string;
  obdNo: string;
  qtyText: string;
  isPartial: boolean;
}

interface DemoScriptStep {
  id: string;
  title: string;
  detail: string;
  focusTarget?: string;
  exec: () => void;
}

interface ChallengeMeta {
  id: ChallengeId;
  shortTitle: string;
  badge: string;
  badgeTone: 'amber' | 'blue' | 'emerald' | 'rose' | 'indigo';
  problemSummary: string;
  whatBotDoes: string;
  defaultAtpPolicy?: AtpPolicy;
  orders: DemoOrderDataset[];
}

const CHALLENGES: ChallengeMeta[] = [
  {
    id: 'partial_300_50',
    shortTitle: '1. Partial Batch Split (300→50)',
    badge: '6-Step Split',
    badgeTone: 'amber',
    problemSummary:
      'SO me 300 bags hain, demand sirf 50 bags ki hai. Seedha Overview par Batch expand (+) karke edit karne se Picking/Batch Split mismatch aata hai.',
    whatBotDoes:
      'Pehle (+) open ho to close → Line 10 select (bina + khole) → Batch Split click → 900001 ko 50 set → Back (F3) → Picking tab → (+) expand → 250 remainder box clear → Picked Qty 50 (Status C) → (+) close → Veh Out → PGI.',
    orders: [
      {
        salesOrder: 'PNL0103236',
        fromItemDefault: '',
        partyCode: 'DR11456',
        partyName: 'CHHABRA KHAD STORE, BALACHAUR .PB',
        vehicleNo: 'PB29M8377',
        demandId: 'PB29M8377_20261220',
        distChl: '03',
        demandLines: [{ itemNo: '10', materialCode: 'FG500014N08', qty: 50 }],
        initialBatchExpanded: true,
        sapItems: [
          {
            itemNo: '10',
            material: 'FG500014N08',
            description: 'CUSTOM FEED 50KG BHINDA DAIRY FARM',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '300',
            pickedQty: '',
            available: 300,
            batchExpanded: true,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'A620L062',
                sloc: '2100',
                delivQty: '300',
                pickedQty: '',
                available: 300,
                sled: '18.02.2027',
                selected: false,
              },
            ],
          },
        ],
      },
    ],
  },
  {
    id: 'multi_batch_104_96',
    shortTitle: '2. Multi-Batch FIFO (104+96→100)',
    badge: 'Batch Delete',
    badgeTone: 'blue',
    problemSummary:
      'SAP me 2 batch lines aa rahi hain (900001 = 104 bags, 900002 = 96 bags) aur demand 100 bags ki hai.',
    whatBotDoes:
      'Item 10 select → Batch Split → FIFO hisab se 900001 ko 100 set → extra batch 900002 select karke (-) Delete + Yes → Back → Picking (+) expand → 100 Picked Qty → (+) close → Veh Out → PGI.',
    orders: [
      {
        salesOrder: 'PNL0103241',
        fromItemDefault: '',
        partyCode: 'DR14434',
        partyName: 'GILL AGRO SERVICE CENTRE, MOGA .PB',
        vehicleNo: 'PB10GX4419',
        demandId: 'PB10GX4419_20261220',
        distChl: '03',
        demandLines: [{ itemNo: '10', materialCode: 'FG500024', qty: 100 }],
        initialBatchExpanded: false,
        sapItems: [
          {
            itemNo: '10',
            material: 'FG500024',
            description: 'SUPER MILK REPLACER 50KG BAG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '200',
            pickedQty: '',
            available: 200,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'B619K011',
                sloc: '2100',
                delivQty: '104',
                pickedQty: '',
                available: 104,
                sled: '12.01.2027',
                selected: false,
              },
              {
                itemNo: '900002',
                batch: 'B620L048',
                sloc: '2100',
                delivQty: '96',
                pickedQty: '',
                available: 96,
                sled: '25.02.2027',
                selected: false,
              },
            ],
          },
        ],
      },
    ],
  },
  {
    id: 'suffix_extra_sku',
    shortTitle: '3. SKU Variant + Extra Delete',
    badge: 'FG500014 ↔ N08',
    badgeTone: 'indigo',
    problemSummary:
      'Demand me SKU FG500014 hai par SAP me FG500014N08 hai, aur SO me 2 extra items (FG500015, FG500027) bhi hain jo is truck me nahi jaane.',
    whatBotDoes:
      'FG500014 ko FG500014N08 se auto-match karta hai (OBD rukta nahi), extra items 20 aur 30 ko select + (-) Delete + Yes se hatata hai, aur item 10 ka PGI kar deta hai.',
    orders: [
      {
        salesOrder: 'PNL0103255',
        fromItemDefault: '',
        partyCode: 'DR10982',
        partyName: 'SIDHU CATTLE FEED AGENCY, JAGRAON',
        vehicleNo: 'PB29M8377',
        demandId: 'PB29M8377_20261220',
        distChl: '03',
        demandLines: [{ itemNo: '10', materialCode: 'FG500014', qty: 40 }],
        initialBatchExpanded: false,
        sapItems: [
          {
            itemNo: '10',
            material: 'FG500014N08',
            description: 'CUSTOM FEED 50KG BHINDA DAIRY FARM (N08)',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '40',
            pickedQty: '',
            available: 40,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'A620N081',
                sloc: '2100',
                delivQty: '40',
                pickedQty: '',
                available: 40,
                sled: '15.03.2027',
                selected: false,
              },
            ],
          },
          {
            itemNo: '20',
            material: 'FG500015',
            description: 'CALF STARTER 50KG BAG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '25',
            pickedQty: '',
            available: 25,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'C618M022',
                sloc: '2100',
                delivQty: '25',
                pickedQty: '',
                available: 25,
                sled: '09.02.2027',
                selected: false,
              },
            ],
          },
          {
            itemNo: '30',
            material: 'FG500027',
            description: 'HEIFER RATION 50KG BAG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '10',
            pickedQty: '',
            available: 10,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'H617P005',
                sloc: '2100',
                delivQty: '10',
                pickedQty: '',
                available: 10,
                sled: '30.01.2027',
                selected: false,
              },
            ],
          },
        ],
      },
    ],
  },
  {
    id: 'short_atp_balance',
    shortTitle: '4. Stock Kam (7/10 → 3 Baaki)',
    badge: 'Balance & Re-OBD',
    badgeTone: 'emerald',
    problemSummary:
      'Demand 10 bags ki hai par SAP me stock sirf 7 available hai. Baad me 3 stock aane par ya OBD cancel karke SKU change (FG500024 → FG500025) hone par dubara OBD chahiye.',
    whatBotDoes:
      'Force OBD (ATP) policy par Bot 7 bags ka OBD bana kar Balance Ledger me "7/10 done · 3 baaki" save karta hai. Stock aane ya Cancel/SKU Swap ke baad 1-click Re-OBD chal jata hai.',
    defaultAtpPolicy: 'FORCE_ATP',
    orders: [
      {
        salesOrder: 'PNL0103274',
        fromItemDefault: '',
        partyCode: 'DR11209',
        partyName: 'MALWA DAIRY FEED MART, BARNALA',
        vehicleNo: 'PB03BE7120',
        demandId: 'PB03BE7120_20261220',
        distChl: '03',
        demandLines: [{ itemNo: '10', materialCode: 'FG500013', qty: 10 }],
        initialBatchExpanded: false,
        sapItems: [
          {
            itemNo: '10',
            material: 'FG500013',
            description: 'BYPASS PROTEIN FEED 50KG BAG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '7',
            pickedQty: '',
            available: 7,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'P620L009',
                sloc: '2100',
                delivQty: '7',
                pickedQty: '',
                available: 7,
                sled: '10.03.2027',
                selected: false,
              },
            ],
          },
        ],
      },
    ],
  },
  {
    id: 'error_skip_retry',
    shortTitle: '5. Error Auto-Skip & Retry',
    badge: 'No Stuck Queue',
    badgeTone: 'rose',
    problemSummary:
      'Truck me Order 1 par SAP error ([POS3203] / ATP zero / lock) aa gaya to pura truck queue ruk jata tha.',
    whatBotDoes:
      'Auto-Skip Err: ON par Bot Order 1 ko Skipped Orders list me dalta hai (1-click Retry button ke sath) aur bina ruke Order 2 ka OBD complete karta hai.',
    orders: [
      {
        salesOrder: 'PNL0103297',
        fromItemDefault: '',
        partyCode: 'DR11890',
        partyName: 'KISAN DAIRY COOP, LUDHIANA',
        vehicleNo: 'PB10FF9012',
        demandId: 'PB10FF9012_20261220',
        distChl: '03',
        demandLines: [{ itemNo: '10', materialCode: 'FG500019', qty: 30 }],
        errorOnLoad: '[POS3203] Only 0 BAG of material FG500019 available in SLoc 2100 (Order locked)',
        sapItems: [],
      },
      {
        salesOrder: 'PNL0103298',
        fromItemDefault: '',
        partyCode: 'DR12104',
        partyName: 'SANGATPUR FEED STORE, KHANNA',
        vehicleNo: 'PB10FF9012',
        demandId: 'PB10FF9012_20261220',
        distChl: '03',
        demandLines: [{ itemNo: '10', materialCode: 'FG500027', qty: 25 }],
        sapItems: [
          {
            itemNo: '10',
            material: 'FG500027',
            description: 'HEIFER RATION 50KG BAG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '25',
            pickedQty: '',
            available: 25,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'H620M018',
                sloc: '2100',
                delivQty: '25',
                pickedQty: '',
                available: 25,
                sled: '21.02.2027',
                selected: false,
              },
            ],
          },
        ],
      },
    ],
  },
  {
    id: 'full_so_pgi',
    shortTitle: '6. From Item #20 + Veh Out → PGI',
    badge: 'Clean End-to-End',
    badgeTone: 'blue',
    problemSummary:
      'Party ka item SO me line #20 se shuru hota hai, Custom tab me Vehicle No Out bharke Post Goods Issue se OBD number capture karna hai.',
    whatBotDoes:
      'Order + From Item 20 bharta hai → Overview Picking check → Header Hat icon → Custom Tab → Vehicle No Out → Post Goods Issue → PNL8126xxxx save & capture.',
    orders: [
      {
        salesOrder: 'PNL8126372',
        fromItemDefault: '20',
        partyCode: 'DR14434',
        partyName: 'CHAUDHARY AGRO CENTRE, PATIALA',
        vehicleNo: 'CLR-553',
        demandId: 'SELF_20261220_164233',
        distChl: '03',
        demandLines: [{ itemNo: '20', materialCode: 'FG500027', qty: 35 }],
        sapItems: [
          {
            itemNo: '20',
            material: 'FG500027',
            description: 'HEIFER RATION 50KG BAG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '35',
            pickedQty: '',
            available: 35,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'H620M099',
                sloc: '2100',
                delivQty: '35',
                pickedQty: '',
                available: 35,
                sled: '19.03.2027',
                selected: false,
              },
            ],
          },
        ],
      },
    ],
  },
  {
    id: 'nestle_dc10',
    shortTitle: '7. Nestle DC 10 Rule Split',
    badge: 'DC 10 Rule',
    badgeTone: 'indigo',
    problemSummary:
      'Nestle DC 10 me har party ka multiple OBD nahi banta: sirf FG500012, FG500001, FG500023, FG500039 aur FG500014N* wale SKUs ka 1-1 alag OBD banta hai, aur inke alawa baaki saare SKUs ek hi Single OBD me jate hain.',
    whatBotDoes:
      'Order load hote hi Bot check karta hai: special SKUs (FG500012, FG500014N08...) ke liye alag-alag OBDs aur baaki regular SKUs (FG500025 + FG500027) ko ek combined OBD me auto-group kar deta hai!',
    orders: [
      {
        salesOrder: 'PNL0104100',
        fromItemDefault: '',
        partyCode: 'DR10010',
        partyName: 'NESTLE INDIA LTD · INSTITUTIONAL (DC 10)',
        vehicleNo: 'PB10NH1010',
        demandId: 'PB10NH1010_20261220',
        distChl: '10',
        demandLines: [
          { itemNo: '10', materialCode: 'FG500012', qty: 50 },
          { itemNo: '20', materialCode: 'FG500014N08', qty: 40 },
          { itemNo: '30', materialCode: 'FG500025', qty: 60 },
          { itemNo: '40', materialCode: 'FG500027', qty: 30 },
        ],
        sapItems: [
          {
            itemNo: '10',
            material: 'FG500012',
            description: 'NESTLE SEPARATE SKU #1 · 50KG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '50',
            pickedQty: '',
            available: 50,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'N620D101',
                sloc: '2100',
                delivQty: '50',
                pickedQty: '',
                available: 50,
                sled: '20.03.2027',
                selected: false,
              },
            ],
          },
          {
            itemNo: '20',
            material: 'FG500014N08',
            description: 'NESTLE FG500014N* VARIANT · 50KG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '40',
            pickedQty: '',
            available: 40,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'N620D102',
                sloc: '2100',
                delivQty: '40',
                pickedQty: '',
                available: 40,
                sled: '25.03.2027',
                selected: false,
              },
            ],
          },
          {
            itemNo: '30',
            material: 'FG500025',
            description: 'NESTLE REGULAR FEED A · 50KG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '60',
            pickedQty: '',
            available: 60,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'N620D103',
                sloc: '2100',
                delivQty: '60',
                pickedQty: '',
                available: 60,
                sled: '28.03.2027',
                selected: false,
              },
            ],
          },
          {
            itemNo: '40',
            material: 'FG500027',
            description: 'NESTLE REGULAR FEED B · 50KG',
            uom: 'BAG',
            plant: '2100',
            sloc: '2100',
            itCa: 'TAN',
            delivQty: '30',
            pickedQty: '',
            available: 30,
            batchExpanded: false,
            selected: false,
            batches: [
              {
                itemNo: '900001',
                batch: 'N620D104',
                sloc: '2100',
                delivQty: '30',
                pickedQty: '',
                available: 30,
                sled: '30.03.2027',
                selected: false,
              },
            ],
          },
        ],
      },
    ],
  },
];

function cloneSapItems(items: DemoSapItem[]): DemoSapItem[] {
  return items.map((it) => ({
    ...it,
    batches: it.batches.map((b) => ({ ...b })),
  }));
}

function buildScenarioQueuePayload(ch: ChallengeMeta): FioriVl01nQueuePayload {
  const first = ch.orders[0];
  const raw: FioriVl01nQueuePayload = {
    app: 'GaadiDispatch-Fiori-VL01N',
    version: '1.0.0',
    generatedAt: new Date().toISOString(),
    focusDemandId: first.demandId,
    trucks: [
      {
        demandId: first.demandId,
        vehicleNo: first.vehicleNo,
        colorCode: 'DEMO',
        obdState: 'OPEN',
        orders: ch.orders.map((o) => {
          const minItm = Math.min(
            ...o.demandLines.map((l) => parseInt(l.itemNo, 10) || 10)
          );
          return {
            jobId: `${o.demandId}::${o.salesOrder}`,
            salesOrder: o.salesOrder,
            soKey: o.salesOrder,
            distChl: o.distChl,
            partyName: o.partyName,
            drCode: o.partyCode,
            agNo: '',
            route: 'DEMO',
            minItemNo: minItm,
            totalQty: o.demandLines.reduce((s, l) => s + l.qty, 0),
            sapTotalLinesOnOrder: Math.max(o.sapItems.length, o.demandLines.length),
            isPartialOrder:
              o.sapItems.length > o.demandLines.length ||
              o.sapItems.some(
                (si, idx) =>
                  o.demandLines[idx] &&
                  Number(si.delivQty) > o.demandLines[idx].qty
              ),
            partialLineCount: o.demandLines.length,
            lines: o.demandLines.map((l) => ({
              itemNo: l.itemNo,
              materialCode: l.materialCode,
              materialNorm: l.materialCode.toUpperCase(),
              productDescription: l.materialCode,
              qty: l.qty,
              openQty: o.sapItems.find((s) => s.itemNo === l.itemNo)?.available || l.qty,
              isPartial:
                (o.sapItems.find((s) => s.itemNo === l.itemNo)?.available || l.qty) >
                l.qty,
              sloc: '2100',
              plant: '2100',
            })),
          };
        }),
      },
    ],
  };
  return applyDc10SplitsToQueuePayload(raw, {});
}

interface SapVl01nDemoSandboxProps {
  standalone?: boolean;
  onClose?: () => void;
  onPublishedQueue?: (msg: string) => void;
}

export const SapVl01nDemoSandbox: React.FC<SapVl01nDemoSandboxProps> = ({
  standalone = false,
  onClose,
  onPublishedQueue,
}) => {
  const [selectedChallengeId, setSelectedChallengeId] = useState<ChallengeId>('partial_300_50');
  const challenge = useMemo(
    () => CHALLENGES.find((c) => c.id === selectedChallengeId) || CHALLENGES[0],
    [selectedChallengeId]
  );

  // Interactive toggles for scenario variations
  const [startPlusOpenToggle, setStartPlusOpenToggle] = useState(false);
  const [atpPolicy, setAtpPolicy] = useState<AtpPolicy>('FORCE_ATP');
  const [autoSkipErr, setAutoSkipErr] = useState(true);
  const [fastSpeed, setFastSpeed] = useState(false);
  const [pauseBeforePgi, setPauseBeforePgi] = useState<boolean>(() =>
    loadPauseBeforePgiSetting()
  );
  const [batchSplitMode, setBatchSplitMode] = useState<BatchSplitMode>(() =>
    loadBatchSplitModeSetting()
  );
  const [showCheatSheet, setShowCheatSheet] = useState(false);

  // SAP Screen State (genuine SAP WebGUI DOM state)
  const [orderIdx, setOrderIdx] = useState(0);
  const [screen, setScreen] = useState<SapScreenMode>('INITIAL');
  const [soInput, setSoInput] = useState('');
  const [fromItemInput, setFromItemInput] = useState('');
  const [shippingPointInput, setShippingPointInput] = useState('2100');
  const [overviewTab, setOverviewTab] = useState<OverviewTab>('Item Overview');
  const [headerTab, setHeaderTab] = useState<HeaderTab>('Processing');
  const [vehicleOutInput, setVehicleOutInput] = useState('');
  const [sapItems, setSapItems] = useState<DemoSapItem[]>(() =>
    cloneSapItems(challenge.orders[0].sapItems)
  );
  const [detailItemNo, setDetailItemNo] = useState('10');
  const [deleteConfirmModal, setDeleteConfirmModal] = useState<{
    open: boolean;
    target: 'OVERVIEW' | 'BATCH_SPLIT';
    itemNos: string[];
  } | null>(null);
  const [msgBar, setMsgBar] = useState<{
    tone: 'info' | 'success' | 'warning' | 'error';
    text: string;
  }>({
    tone: 'info',
    text: 'Enter Sales Order & Shipping Point (2100), then press Continue or Enter.',
  });

  // Custom scenario 4 interactive simulation state (restock / cancel + material swap)
  const [restockedAvailable, setRestockedAvailable] = useState<number | null>(null);
  const [swappedSkuMode, setSwappedSkuMode] = useState(false);

  // Scenario 7 (Nestle DC 10) interactive split mode
  const [dc10SplitMode, setDc10SplitMode] = useState<
    '2_MULTI_SKU' | '2_SINGLE_SKU_QTY' | '1_SINGLE_OBD'
  >('2_MULTI_SKU');

  // Bot Memory / Telemetry State (matches real extension panels)
  const [balanceLedger, setBalanceLedger] = useState<BalanceEntry[]>([]);
  const [skippedOrders, setSkippedOrders] = useState<SkippedOrderEntry[]>([]);
  const [capturedObds, setCapturedObds] = useState<CapturedObdEntry[]>([]);
  const [obdCounter, setObdCounter] = useState(81264901);

  // Step Runner State
  const [isPlaying, setIsPlaying] = useState(false);
  const [stepCursor, setStepCursor] = useState(0);
  const [focusTarget, setFocusTarget] = useState<string | null>(null);
  const [activeExplanation, setActiveExplanation] = useState<string>(
    'Ready: "Auto-Run Demo" dabayein ya "Step >" se ek-ek step live dekhein.'
  );
  const [extBridgeNotice, setExtBridgeNotice] = useState('');
  const resumedPgiCursorRef = useRef<number | null>(null);

  useEffect(() => {
    const onMessage = (ev: MessageEvent) => {
      if (ev.data && ev.data.source === 'GD_BOT_PAUSE_BEFORE_PGI') {
        setPauseBeforePgi(Boolean(ev.data.enabled));
      } else if (ev.data && ev.data.source === 'GD_BOT_BATCH_SPLIT_MODE') {
        setBatchSplitMode(ev.data.mode === 'with_picking_plus' ? 'with_picking_plus' : 'button_only');
      }
    };
    window.addEventListener('message', onMessage);
    return () => window.removeEventListener('message', onMessage);
  }, []);

  const currentOrder = useMemo(
    () => challenge.orders[orderIdx] || challenge.orders[0],
    [challenge, orderIdx]
  );

  // Reset helper
  const resetScenarioState = useCallback(
    (
      nextChallengeId?: ChallengeId,
      opts?: {
        keepRestock?: boolean;
        keepSwap?: boolean;
        preserveMemory?: boolean;
      }
    ) => {
      const targetCh =
        CHALLENGES.find((c) => c.id === (nextChallengeId || selectedChallengeId)) ||
        CHALLENGES[0];
      setIsPlaying(false);
      setStepCursor(0);
      resumedPgiCursorRef.current = null;
      setFocusTarget(null);
      setOrderIdx(0);
      setScreen('INITIAL');
      setSoInput('');
      setFromItemInput('');
      setShippingPointInput('2100');
      setOverviewTab('Item Overview');
      setHeaderTab('Processing');
      setVehicleOutInput('');
      setDeleteConfirmModal(null);

      const baseItems = cloneSapItems(targetCh.orders[0].sapItems);
      if (targetCh.id === 'partial_300_50' && baseItems[0]) {
        baseItems[0].batchExpanded = startPlusOpenToggle;
      }
      setSapItems(baseItems);
      setDetailItemNo(baseItems[0]?.itemNo || '10');
      if (!opts?.keepRestock) setRestockedAvailable(null);
      if (!opts?.keepSwap) setSwappedSkuMode(false);

      if (!opts?.preserveMemory) {
        setBalanceLedger([]);
        setSkippedOrders([]);
        setCapturedObds([]);
      }
      if (targetCh.defaultAtpPolicy && !nextChallengeId) {
        // keep user's chosen atp policy unless switching scenario
      } else if (targetCh.defaultAtpPolicy) {
        setAtpPolicy(targetCh.defaultAtpPolicy);
      }
      setMsgBar({
        tone: 'info',
        text: `VL01N Initial Screen Ready · Order ${targetCh.orders[0].salesOrder} (Demand: ${targetCh.orders[0].demandLines
          .map((l) => `${l.materialCode} x ${l.qty}`)
          .join(', ')})`,
      });
      setActiveExplanation(
        'Ready: "Auto-Run Demo" dabayein ya "Step >" se ek-ek SAP step live dekhein.'
      );
    },
    [selectedChallengeId, startPlusOpenToggle]
  );

  // Switch scenario cleanly
  const handleSelectChallenge = (id: ChallengeId) => {
    setSelectedChallengeId(id);
    const ch = CHALLENGES.find((c) => c.id === id) || CHALLENGES[0];
    setAtpPolicy(ch.defaultAtpPolicy || 'FORCE_ATP');
    resetScenarioState(id);
  };

  // Update batchExpanded on initial partial demo toggle if still at cursor 0
  useEffect(() => {
    if (selectedChallengeId === 'partial_300_50' && stepCursor === 0 && screen === 'INITIAL') {
      setSapItems((prev) =>
        prev.map((it, i) => (i === 0 ? { ...it, batchExpanded: startPlusOpenToggle } : it))
      );
    }
  }, [startPlusOpenToggle, selectedChallengeId, stepCursor, screen]);

  // Derived Picking / Overall Pick Status
  const detailItem = useMemo(
    () => sapItems.find((it) => it.itemNo === detailItemNo) || sapItems[0] || null,
    [sapItems, detailItemNo]
  );

  const overallPickStatus = useMemo(() => {
    if (sapItems.length === 0) return { code: 'A', label: 'Not Yet Picked' };
    let totalReq = 0;
    let totalPicked = 0;
    sapItems.forEach((it) => {
      if (it.batches.length > 0) {
        const subDeliv = it.batches.reduce((s, b) => s + (Number(b.delivQty) || 0), 0);
        const subPick = it.batches.reduce((s, b) => s + (Number(b.pickedQty) || 0), 0);
        const mainLeft = Number(it.delivQty) || 0;
        totalReq += subDeliv + (it.batchExpanded ? mainLeft : 0);
        totalPicked += subPick || Number(it.pickedQty) || 0;
      } else {
        totalReq += Number(it.delivQty) || 0;
        totalPicked += Number(it.pickedQty) || 0;
      }
    });
    if (totalPicked <= 0) return { code: 'A', label: 'Not Yet Picked' };
    if (totalPicked >= totalReq && totalReq > 0) return { code: 'C', label: 'Fully Picked' };
    return { code: 'B', label: 'Partially Picked' };
  }, [sapItems]);

  // Build ordered executable steps for the active challenge + toggles
  const scriptSteps = useMemo<DemoScriptStep[]>(() => {
    const ch = challenge;

    if (ch.id === 'partial_300_50') {
      const steps: DemoScriptStep[] = [
        {
          id: 'p1_so',
          title: 'Paste SO PNL0103236 & Enter',
          detail: 'Bot Initial Screen par Order:* me SO PNL0103236 dal kar Overview kholta hai.',
          focusTarget: 'so_input',
          exec: () => {
            setSoInput('PNL0103236');
            setScreen('OVERVIEW');
            setOverviewTab('Item Overview');
            setSapItems(() => {
              const items = cloneSapItems(ch.orders[0].sapItems);
              items[0].batchExpanded = startPlusOpenToggle;
              return items;
            });
            setMsgBar({
              tone: startPlusOpenToggle ? 'info' : 'success',
              text: startPlusOpenToggle
                ? 'Batch structure of item 10 displayed (View Details)'
                : 'Outbound Delivery Create: Overview loaded (1 item · 300 BAG).',
            });
          },
        },
      ];

      if (startPlusOpenToggle) {
        steps.push({
          id: 'p2_collapse',
          title: 'Collapse Open Batch Structure (+)',
          detail:
            'Item 10 ke neeche 900001 pehle se khula hai — Bot pehle "Main items" / (-) click karke 900001 collapse karta hai.',
          focusTarget: 'main_items_btn',
          exec: () => {
            setSapItems((prev) =>
              prev.map((it) => ({ ...it, batchExpanded: false, selected: false }))
            );
            setMsgBar({
              tone: 'info',
              text: 'Batch structure collapsed cleanly — ready to select Item 10.',
            });
          },
        });
      }

      steps.push(
        {
          id: 'p3_select_item',
          title: 'Select Item 10 Checkbox (Without +)',
          detail:
            'Ab (+) khole bina sirf Item 10 ka left checkbox tick kiya jata hai aur neeche "Batch Split" dabaya jata hai.',
          focusTarget: 'row_cb_10',
          exec: () => {
            setSapItems((prev) =>
              prev.map((it) =>
                it.itemNo === '10' ? { ...it, selected: true, batchExpanded: false } : it
              )
            );
            setDetailItemNo('10');
            setScreen('ITEM_DETAILS');
            setMsgBar({
              tone: 'info',
              text: 'Item Details → Batch Split open (Open qty: 0 BAG, Cumul.qty: 300 BAG).',
            });
          },
        },
        {
          id: 'p4_edit_batch',
          title: 'Batch 900001 Delivery Qty: 300 → 50',
          detail:
            'Batch Split table me 900001 ki Delivery Quantity 300 se badalkar demand ke hisab se 50 ki jati hai.',
          focusTarget: 'batch_deliv_900001',
          exec: () => {
            setSapItems((prev) =>
              prev.map((it) =>
                it.itemNo === '10'
                  ? {
                      ...it,
                      delivQty: '250', // SAP splits remaining 250 onto main row when returning!
                      batches: it.batches.map((b) =>
                        b.itemNo === '900001' ? { ...b, delivQty: '50' } : b
                      ),
                    }
                  : it
              )
            );
            setMsgBar({
              tone: 'info',
              text: 'Cumul.qty updated to 50 BAG (Open qty: 250 BAG).',
            });
          },
        },
        {
          id: 'p5_back_picking',
          title: 'Click Back (F3) → Open Picking Tab',
          detail:
            'WebGUI Back (F3) se Overview par wapas aakar "Picking" tab khola jata hai.',
          focusTarget: 'back_f3_btn',
          exec: () => {
            setScreen('OVERVIEW');
            setOverviewTab('Picking');
            setSapItems((prev) =>
              prev.map((it) =>
                it.itemNo === '10' ? { ...it, selected: false, batchExpanded: false } : it
              )
            );
            setMsgBar({
              tone: 'info',
              text: 'Returned to Overview → Picking tab (OvrllPickStatus: A).',
            });
          },
        },
        ...(batchSplitMode === 'with_picking_plus'
          ? [
              {
                id: 'p6_expand_picking',
                title: 'Expand (+) Button in Picking Tab',
                detail:
                  'Item 10 ke right side B... column ka (+) button click hota hai — SAP me Item 10 par 250 aur 900001 par 50 dikhta hai.',
                focusTarget: 'row_plus_10',
                exec: () => {
                  setSapItems((prev) =>
                    prev.map((it) => (it.itemNo === '10' ? { ...it, batchExpanded: true } : it))
                  );
                  setMsgBar({
                    tone: 'warning' as const,
                    text: 'OvrllPickStatus: B (Partially Picked) · Main row shows leftover 250 BAG.',
                  });
                },
              },
              {
                id: 'p7_pick_900001',
                title: 'Enter Picked Qty = 50 on 900001 Row',
                detail:
                  'PEHLE 900001 line me Picked Qty = 50 bhar kar Enter dabaya jata hai → 900001 ka status "C" ho jata hai.',
                focusTarget: 'pick_qty_900001',
                exec: () => {
                  setSapItems((prev) =>
                    prev.map((it) =>
                      it.itemNo === '10'
                        ? {
                            ...it,
                            batches: it.batches.map((b) =>
                              b.itemNo === '900001' ? { ...b, pickedQty: '50' } : b
                            ),
                          }
                        : it
                    )
                  );
                  setMsgBar({
                    tone: 'warning' as const,
                    text: '900001 Picked Qty = 50 (Status C). Ab upar row 10 ka Deliv. Qty box hatana hai.',
                  });
                },
              },
              {
                id: 'p7b_clear_upper',
                title: 'Clear Upper Row 10 Leftover Deliv. Qty Box',
                detail:
                  'PHIR upar wali main line (10) ka leftover Deliv. Qty box blank clear karke Enter dabaya jata hai.',
                focusTarget: 'deliv_qty_10',
                exec: () => {
                  setSapItems((prev) =>
                    prev.map((it) =>
                      it.itemNo === '10'
                        ? {
                            ...it,
                            delivQty: '',
                            pickedQty: '',
                          }
                        : it
                    )
                  );
                  setMsgBar({
                    tone: 'success' as const,
                    text: 'Upper row 10 leftover box cleared — ab (+) band karein.',
                  });
                },
              },
              {
                id: 'p8_close_plus',
                title: 'Close (+) Button on Item 10 (Status C)',
                detail:
                  'Ab (+) expand off kiya jata hai → OvrllPickStatus: C (Fully Picked) ho jata hai!',
                focusTarget: 'row_plus_10',
                exec: () => {
                  setSapItems((prev) =>
                    prev.map((it) => (it.itemNo === '10' ? { ...it, batchExpanded: false } : it))
                  );
                  setMsgBar({
                    tone: 'success' as const,
                    text: 'OvrllPickStatus: C (Fully Picked · 50 BAG) — Batch structure closed cleanly.',
                  });
                },
              },
            ]
          : [
              {
                id: 'p6_simple_no_expand',
                title: 'Picking Tab Checked (Simple Mode · No + Expand)',
                detail:
                  'Simple Mode ON hai — Bot (+) expand ya All items bilkul nahi dabayega. Seedha Batch Split button se 50 BAG save ho chuka hai.',
                focusTarget: 'main_items_btn',
                exec: () => {
                  setSapItems((prev) =>
                    prev.map((it) =>
                      it.itemNo === '10'
                        ? {
                            ...it,
                            batchExpanded: false,
                            delivQty: '',
                            pickedQty: '50',
                            batches: it.batches.map((b) =>
                              b.itemNo === '900001' ? { ...b, delivQty: '50', pickedQty: '50' } : b
                            ),
                          }
                        : it
                    )
                  );
                  setMsgBar({
                    tone: 'success' as const,
                    text: 'Simple Mode: (+) not expanded · Item 10 ready via Batch Split (50 BAG).',
                  });
                },
              },
            ]),
        {
          id: 'p9_header_veh',
          title: 'Open Header (Hat) → Custom → Vehicle No Out',
          detail:
            'Header Hat icon click → Custom tab → Vehicle No Out me PB29M8377 bhara jata hai.',
          focusTarget: 'veh_out_input',
          exec: () => {
            setScreen('HEADER');
            setHeaderTab('Custom');
            setVehicleOutInput('PB29M8377');
            setMsgBar({
              tone: 'info',
              text: 'Header → Custom: Vehicle No Out set to PB29M8377.',
            });
          },
        },
        {
          id: 'p10_pgi',
          title: 'Click Post Goods Issue → OBD Saved',
          detail:
            'Post Goods Issue dabane par SAP Outbound Delivery number PNL8126xxxx save hota hai aur Bot me auto-capture hota hai!',
          focusTarget: 'pgi_btn',
          exec: () => {
            const newObd = `PNL${obdCounter}`;
            setObdCounter((n) => n + 1);
            setCapturedObds((prev) => [
              {
                demandId: 'PB29M8377_20261220',
                vehicleNo: 'PB29M8377',
                salesOrder: 'PNL0103236',
                obdNo: newObd,
                qtyText: '50/300 BAG (Partial)',
                isPartial: true,
              },
              ...prev,
            ]);
            setBalanceLedger([
              {
                key: 'PB29M8377||PNL0103236||FG500014',
                demandId: 'PB29M8377_20261220',
                salesOrder: 'PNL0103236',
                materialCode: 'FG500014N08',
                demandQty: 50,
                punchedQty: 50,
                remainingQty: 0,
                obds: [newObd],
                status: 'DONE',
              },
            ]);
            setScreen('INITIAL');
            setSoInput('');
            setMsgBar({
              tone: 'success',
              text: `Outbound Delivery ${newObd} has been saved`,
            });
          },
        }
      );
      return steps;
    }

    if (ch.id === 'multi_batch_104_96') {
      return [
        {
          id: 'm1_so',
          title: 'Paste SO PNL0103241 → Overview',
          detail: 'Bot SO PNL0103241 dalta hai (SAP total 200 bags in 2 batches, Demand = 100 bags).',
          focusTarget: 'so_input',
          exec: () => {
            setSoInput('PNL0103241');
            setScreen('OVERVIEW');
            setOverviewTab('Item Overview');
            setSapItems(cloneSapItems(ch.orders[0].sapItems));
            setMsgBar({
              tone: 'info',
              text: 'Overview loaded: Item 10 FG500024 (200 BAG across batches 900001 & 900002).',
            });
          },
        },
        {
          id: 'm2_batch_split',
          title: 'Select Item 10 → Click Batch Split',
          detail: 'Item 10 select karke Batch Split kholte hain — 900001 (104) aur 900002 (96) dikhte hain.',
          focusTarget: 'batch_split_btn',
          exec: () => {
            setDetailItemNo('10');
            setScreen('ITEM_DETAILS');
            setMsgBar({
              tone: 'info',
              text: 'Batch Split open: 900001 = 104 BAG, 900002 = 96 BAG (Cumul.qty: 200).',
            });
          },
        },
        {
          id: 'm3_fifo_edit',
          title: 'FIFO Qty Edit: 900001 → 100, Select Extra 900002',
          detail:
            '100 bags pehli batch 900001 se poori ho rahi hain, isliye 900001 ko 100 set karke extra batch 900002 tick karte hain.',
          focusTarget: 'batch_deliv_900001',
          exec: () => {
            setSapItems((prev) =>
              prev.map((it) =>
                it.itemNo === '10'
                  ? {
                      ...it,
                      batches: it.batches.map((b) =>
                        b.itemNo === '900001'
                          ? { ...b, delivQty: '100' }
                          : { ...b, selected: true }
                      ),
                    }
                  : it
              )
            );
            setMsgBar({
              tone: 'info',
              text: '900001 edited to 100 BAG · Extra batch 900002 selected for deletion.',
            });
          },
        },
        {
          id: 'm4_delete_batch',
          title: 'Click (-) Delete Batch & Confirm Yes',
          detail:
            'Bottom toolbar se (-) Delete dabakar "Delete selected item → Yes" se extra batch 900002 delete hoti hai.',
          focusTarget: 'delete_line_btn',
          exec: () => {
            setDeleteConfirmModal({
              open: true,
              target: 'BATCH_SPLIT',
              itemNos: ['900002'],
            });
            setMsgBar({
              tone: 'warning',
              text: 'Dialog: Delete selected item 900002? (Yes / No)',
            });
          },
        },
        {
          id: 'm5_confirm_del',
          title: 'Dialog Confirmed (Yes) → Back to Picking',
          detail: '900002 delete hone ke baad Back (F3) → Overview → Picking tab open hota hai.',
          focusTarget: 'back_f3_btn',
          exec: () => {
            setDeleteConfirmModal(null);
            setSapItems((prev) =>
              prev.map((it) =>
                it.itemNo === '10'
                  ? {
                      ...it,
                      delivQty: '100',
                      batchExpanded: false,
                      batches: it.batches.filter((b) => b.itemNo !== '900002'),
                    }
                  : it
              )
            );
            setScreen('OVERVIEW');
            setOverviewTab('Picking');
            setMsgBar({
              tone: 'success',
              text: 'Batch 900002 deleted · Back on Overview Picking tab.',
            });
          },
        },
        {
          id: 'm6_pick_close',
          title: 'Expand (+) → Clear Leftover → Picked 100 → Close (+)',
          detail:
            'Picking me (+) kholkar leftover 100 clear hota hai, 900001 Picked Qty = 100 (Status C), phir (+) close!',
          focusTarget: 'pick_qty_900001',
          exec: () => {
            setSapItems((prev) =>
              prev.map((it) =>
                it.itemNo === '10'
                  ? {
                      ...it,
                      delivQty: '',
                      pickedQty: '',
                      batchExpanded: false,
                      batches: it.batches.map((b) => ({ ...b, pickedQty: '100' })),
                    }
                  : it
              )
            );
            setMsgBar({
              tone: 'success',
              text: 'OvrllPickStatus: C (Fully Picked 100 BAG) · (+) closed.',
            });
          },
        },
        {
          id: 'm7_pgi',
          title: 'Header Vehicle PB10GX4419 → Post Goods Issue',
          detail: 'Custom tab me Vehicle No Out bharke PGI → OBD PNL8126xxxx saved!',
          focusTarget: 'pgi_btn',
          exec: () => {
            const newObd = `PNL${obdCounter}`;
            setObdCounter((n) => n + 1);
            setCapturedObds((prev) => [
              {
                demandId: 'PB10GX4419_20261220',
                vehicleNo: 'PB10GX4419',
                salesOrder: 'PNL0103241',
                obdNo: newObd,
                qtyText: '100/200 BAG (1 Batch)',
                isPartial: true,
              },
              ...prev,
            ]);
            setScreen('INITIAL');
            setMsgBar({
              tone: 'success',
              text: `Outbound Delivery ${newObd} has been saved`,
            });
          },
        },
      ];
    }

    if (ch.id === 'suffix_extra_sku') {
      return [
        {
          id: 's1_so',
          title: 'Load SO PNL0103255 (3 Items in SAP)',
          detail:
            'Demand me sirf FG500014 (40 bags) hai. SAP me 3 items aaye: 10 FG500014N08 (40), 20 FG500015 (25), 30 FG500027 (10).',
          focusTarget: 'so_input',
          exec: () => {
            setSoInput('PNL0103255');
            setScreen('OVERVIEW');
            setOverviewTab('Item Overview');
            setSapItems(cloneSapItems(ch.orders[0].sapItems));
            setMsgBar({
              tone: 'info',
              text: 'Overview: 3 SO lines loaded. SKU FG500014 matched to SAP FG500014N08!',
            });
          },
        },
        {
          id: 's2_select_extra',
          title: 'Select Extra Unwanted Items (20 & 30)',
          detail:
            'Bot FG500014 ↔ FG500014N08 ko safe rakhta hai aur extra lines #20 (FG500015) aur #30 (FG500027) tick karta hai.',
          focusTarget: 'row_cb_20',
          exec: () => {
            setSapItems((prev) =>
              prev.map((it) => ({
                ...it,
                selected: it.itemNo === '20' || it.itemNo === '30',
              }))
            );
            setMsgBar({
              tone: 'warning',
              text: 'Extra lines #20 (FG500015) & #30 (FG500027) selected for removal.',
            });
          },
        },
        {
          id: 's3_delete_modal',
          title: 'Click (-) Delete Line → Confirm Yes',
          detail: 'Extra items delete modal me Yes dabane par #20 aur #30 SO se nikal jate hain.',
          focusTarget: 'delete_line_btn',
          exec: () => {
            setSapItems((prev) => prev.filter((it) => it.itemNo === '10'));
            setDeleteConfirmModal(null);
            setMsgBar({
              tone: 'success',
              text: '2 extra item(s) deleted. Remaining: #10 FG500014N08 (40 BAG).',
            });
          },
        },
        {
          id: 's4_picking',
          title: 'Picking Tab → Picked Qty 40 (Status C)',
          detail: 'Item 10 ke liye Picked Qty = 40 set hota hai → Overall Pick Status "C".',
          focusTarget: 'pick_qty_10',
          exec: () => {
            setOverviewTab('Picking');
            setSapItems((prev) =>
              prev.map((it) =>
                it.itemNo === '10'
                  ? {
                      ...it,
                      pickedQty: '40',
                      batches: it.batches.map((b) => ({ ...b, pickedQty: '40' })),
                    }
                  : it
              )
            );
            setMsgBar({
              tone: 'success',
              text: 'OvrllPickStatus: C (40 BAG Picked). Ready for Header → Veh Out.',
            });
          },
        },
        {
          id: 's5_pgi',
          title: 'Header Vehicle PB29M8377 → Post Goods Issue',
          detail: 'Vehicle Out dal kar PGI → OBD PNL8126xxxx saved!',
          focusTarget: 'pgi_btn',
          exec: () => {
            const newObd = `PNL${obdCounter}`;
            setObdCounter((n) => n + 1);
            setCapturedObds((prev) => [
              {
                demandId: 'PB29M8377_20261220',
                vehicleNo: 'PB29M8377',
                salesOrder: 'PNL0103255',
                obdNo: newObd,
                qtyText: '40 BAG (FG500014→N08)',
                isPartial: false,
              },
              ...prev,
            ]);
            setScreen('INITIAL');
            setMsgBar({
              tone: 'success',
              text: `Outbound Delivery ${newObd} has been saved`,
            });
          },
        },
      ];
    }

    if (ch.id === 'short_atp_balance') {
      const avail = restockedAvailable ?? 7;
      const matCode = swappedSkuMode ? 'FG500025' : 'FG500013';
      const steps: DemoScriptStep[] = [
        {
          id: 'a1_so',
          title: `Paste SO PNL0103274 (Demand 10, SAP ATP ${avail})`,
          detail: `Demand me 10 bags chahiye, par SAP me abhi sirf ${avail} bags (${matCode}) available dikh rahi hain.`,
          focusTarget: 'so_input',
          exec: () => {
            setSoInput('PNL0103274');
            setScreen('OVERVIEW');
            setOverviewTab('Item Overview');
            setSapItems([
              {
                itemNo: '10',
                material: matCode,
                description:
                  matCode === 'FG500025'
                    ? 'SWAPPED PREMIUM FEED 50KG'
                    : 'BYPASS PROTEIN FEED 50KG BAG',
                uom: 'BAG',
                plant: '2100',
                sloc: '2100',
                itCa: 'TAN',
                delivQty: String(avail),
                pickedQty: '',
                available: avail,
                batchExpanded: false,
                selected: false,
                batches: [
                  {
                    itemNo: '900001',
                    batch: 'P620L009',
                    sloc: '2100',
                    delivQty: String(avail),
                    pickedQty: '',
                    available: avail,
                    sled: '10.03.2027',
                    selected: false,
                  },
                ],
              },
            ]);
            setMsgBar({
              tone: avail < 10 ? 'warning' : 'success',
              text:
                avail < 10
                  ? `ATP Short: Only ${avail} BAG available for ${matCode} (Demand = 10 BAG). Policy: ${atpPolicy}`
                  : `Full Stock Ready: ${avail} BAG available for ${matCode}!`,
            });
          },
        },
      ];

      if (avail < 10 && atpPolicy === 'STRICT_STOP') {
        steps.push({
          id: 'a2_strict_stop',
          title: 'Strict Stop Policy → Bot Paused on Shortage',
          detail:
            'Strict (Stop) chuna gaya hai, isliye Bot 7/10 kam stock par ruk jata hai aur operator ko alert deta hai.',
          focusTarget: 'sap_msgbar',
          exec: () => {
            setMsgBar({
              tone: 'error',
              text: `STOPPED (Strict Policy): Demand 10 > SAP ATP ${avail} for ${matCode}. Switch to "Force OBD (ATP)" to punch ${avail}.`,
            });
          },
        });
        return steps;
      }

      if (avail < 10 && atpPolicy === 'SKIP_SHORT') {
        steps.push({
          id: 'a2_skip_short',
          title: 'Skip Short Policy → Added to Skipped + Balance',
          detail:
            'Skip Short chuna gaya hai — Bot is order ko skip karke 0/10 done -> 10 baaki Balance Ledger me note kar leta hai.',
          focusTarget: 'sap_msgbar',
          exec: () => {
            setSkippedOrders((prev) => [
              {
                id: `skip_${Date.now()}`,
                salesOrder: 'PNL0103274',
                partyCode: 'DR11209',
                reason: `Stock short (${avail}/10 BAG) — Skip Short policy`,
              },
              ...prev,
            ]);
            setBalanceLedger([
              {
                key: `PB03BE7120||PNL0103274||${matCode}`,
                demandId: 'PB03BE7120_20261220',
                salesOrder: 'PNL0103274',
                materialCode: matCode,
                demandQty: 10,
                punchedQty: 0,
                remainingQty: 10,
                obds: [],
                status: 'PARTIAL',
              },
            ]);
            setScreen('INITIAL');
            setMsgBar({
              tone: 'warning',
              text: `Skipped PNL0103274 (${avail}/10 stock). Saved to Balance Ledger: 0/10 done → 10 baaki.`,
            });
          },
        });
        return steps;
      }

      // FORCE_ATP or full restocked!
      const punchQty = avail >= 10 ? 3 : avail; // if restock (+3) happened after 7, remaining is 3; else 7
      const alreadyPunched = balanceLedger[0]?.punchedQty || 0;
      const effectiveQty = alreadyPunched > 0 && alreadyPunched < 10 ? 10 - alreadyPunched : avail;
      const totalDoneAfter = Math.min(10, alreadyPunched + effectiveQty);
      const remAfter = Math.max(0, 10 - totalDoneAfter);

      steps.push(
        {
          id: 'a2_pick_atp',
          title: `Force ATP → Pick Available ${effectiveQty} BAG (Status C)`,
          detail: `Bot available ${effectiveQty} BAG pick karke Header me Vehicle No Out PB03BE7120 set karta hai.`,
          focusTarget: 'pick_qty_10',
          exec: () => {
            setOverviewTab('Picking');
            setSapItems((prev) =>
              prev.map((it) => ({
                ...it,
                delivQty: String(effectiveQty),
                pickedQty: String(effectiveQty),
                batches: it.batches.map((b) => ({
                  ...b,
                  delivQty: String(effectiveQty),
                  pickedQty: String(effectiveQty),
                })),
              }))
            );
            setScreen('HEADER');
            setHeaderTab('Custom');
            setVehicleOutInput('PB03BE7120');
            setMsgBar({
              tone: 'info',
              text: `Picked ${effectiveQty} BAG & Vehicle PB03BE7120 filled.`,
            });
          },
        },
        {
          id: 'a3_pgi_balance',
          title: `Post Goods Issue → Balance: ${totalDoneAfter}/10 Done, ${remAfter} Baaki`,
          detail:
            remAfter > 0
              ? `PGI ke baad ${effectiveQty} bags ka OBD save hua, aur Balance Card me "${totalDoneAfter}/10 done → ${remAfter} baaki" record ho gaya!`
              : `Remaining ${effectiveQty} bags ka bhi OBD ban gaya! Total 10/10 complete (0 baaki).`,
          focusTarget: 'pgi_btn',
          exec: () => {
            const newObd = `PNL${obdCounter}`;
            setObdCounter((n) => n + 1);
            setCapturedObds((prev) => [
              {
                demandId: 'PB03BE7120_20261220',
                vehicleNo: 'PB03BE7120',
                salesOrder: 'PNL0103274',
                obdNo: newObd,
                qtyText: `${effectiveQty}/10 BAG (${matCode})`,
                isPartial: remAfter > 0,
              },
              ...prev,
            ]);
            setBalanceLedger((prev) => {
              const oldObds = prev[0]?.obds || [];
              return [
                {
                  key: `PB03BE7120||PNL0103274||${matCode}`,
                  demandId: 'PB03BE7120_20261220',
                  salesOrder: 'PNL0103274',
                  materialCode: matCode,
                  demandQty: 10,
                  punchedQty: totalDoneAfter,
                  remainingQty: remAfter,
                  obds: [...oldObds, newObd],
                  status: remAfter === 0 ? 'DONE' : 'PARTIAL',
                },
              ];
            });
            setScreen('INITIAL');
            setMsgBar({
              tone: 'success',
              text: `Outbound Delivery ${newObd} has been saved (${totalDoneAfter}/10 done · ${remAfter} baaki)`,
            });
          },
        }
      );
      void punchQty;
      return steps;
    }

    if (ch.id === 'error_skip_retry') {
      return [
        {
          id: 'e1_order1_fail',
          title: 'Order 1 (PNL0103297) Hits SAP Error [POS3203]',
          detail:
            'Bot pehla order PNL0103297 dalta hai par SAP error deta hai: SLoc 2100 me stock/lock error.',
          focusTarget: 'sap_msgbar',
          exec: () => {
            setOrderIdx(0);
            setSoInput('PNL0103297');
            setScreen('INITIAL');
            setMsgBar({
              tone: 'error',
              text: '[POS3203] Only 0 BAG of material FG500019 available in SLoc 2100 (Order locked)',
            });
          },
        },
        {
          id: 'e2_auto_skip',
          title: autoSkipErr
            ? 'Auto-Skip Err: ON → Skip Order 1 & Load Order 2'
            : 'Auto-Skip Err: OFF → Bot Stops Here',
          detail: autoSkipErr
            ? 'Order 1 ko Skipped Orders me dal kar Bot automatically agle order PNL0103298 par jump karta hai!'
            : 'Auto-Skip OFF hone se Bot ruk gaya — Retry ya Auto-Skip ON karein.',
          focusTarget: 'so_input',
          exec: () => {
            if (!autoSkipErr) {
              setMsgBar({
                tone: 'error',
                text: 'Paused on Order PNL0103297 because Auto-Skip Err is OFF.',
              });
              return;
            }
            setSkippedOrders([
              {
                id: 'skip_3297',
                salesOrder: 'PNL0103297',
                partyCode: 'DR11890',
                reason: '[POS3203] Only 0 BAG available in SLoc 2100',
              },
            ]);
            setOrderIdx(1);
            setSoInput('PNL0103298');
            setScreen('OVERVIEW');
            setOverviewTab('Picking');
            setSapItems(cloneSapItems(ch.orders[1].sapItems));
            setMsgBar({
              tone: 'info',
              text: 'Auto-Skipped PNL0103297 → Order 2/2 (PNL0103298 · FG500027 x 25) loaded cleanly!',
            });
          },
        },
        ...(autoSkipErr
          ? [
              {
                id: 'e3_order2_pgi',
                title: 'Pick 25 BAG → Vehicle PB10FF9012 → PGI Order 2',
                detail: 'Order 2 PNL0103298 bina kisi rukawat ke Pick + Veh Out + PGI complete karta hai.',
                focusTarget: 'pgi_btn',
                exec: () => {
                  const newObd = `PNL${obdCounter}`;
                  setObdCounter((n) => n + 1);
                  setCapturedObds((prev) => [
                    {
                      demandId: 'PB10FF9012_20261220',
                      vehicleNo: 'PB10FF9012',
                      salesOrder: 'PNL0103298',
                      obdNo: newObd,
                      qtyText: '25 BAG (FG500027)',
                      isPartial: false,
                    },
                    ...prev,
                  ]);
                  setScreen('INITIAL');
                  setSoInput('');
                  setMsgBar({
                    tone: 'success',
                    text: `Outbound Delivery ${newObd} has been saved (1 Skipped · 1 Completed)`,
                  });
                },
              },
            ]
          : []),
      ];
    }

    if (ch.id === 'nestle_dc10') {
      if (dc10SplitMode === '1_SINGLE_OBD') {
        return [
          {
            id: 'n1_reg_so',
            title: 'Party SO PNL0104100 (Sirf Regular SKUs: FG500025 + FG500027)',
            detail:
              'Is party ke order me FG500012 / 001 / 023 / 039 / 014N* me se koi code nahi hai — isliye Bot split nahi karega, ek hi Single OBD banayega!',
            focusTarget: 'so_input',
            exec: () => {
              setSoInput('PNL0104100');
              setScreen('OVERVIEW');
              setOverviewTab('Item Overview');
              setSapItems(cloneSapItems(ch.orders[0].sapItems.slice(2)));
              setMsgBar({
                tone: 'info',
                text: 'DC 10 Rule: No special SKUs found → Combining FG500025 (60) + FG500027 (30) into 1 Single OBD!',
              });
            },
          },
          {
            id: 'n2_reg_pick',
            title: 'Picking Tab → Dono Regular SKUs Picked (60 + 30 = 90 BAG)',
            detail: 'Picking tab par FG500025 (60) aur FG500027 (30) dono pick hokar Status C banta hai.',
            focusTarget: 'pick_qty_30',
            exec: () => {
              setOverviewTab('Picking');
              setSapItems((prev) =>
                prev.map((it) => ({
                  ...it,
                  pickedQty: it.delivQty,
                  batches: it.batches.map((b) => ({ ...b, pickedQty: b.delivQty })),
                }))
              );
              setMsgBar({
                tone: 'success',
                text: 'OvrllPickStatus: C (90 BAG Fully Picked · Combined 1 OBD).',
              });
            },
          },
          {
            id: 'n3_reg_pgi',
            title: 'Header Veh PB10NH1010 → Post Goods Issue (1 Single OBD)',
            detail: 'Dono regular SKUs ek hi single OBD me save & sync ho gaye!',
            focusTarget: 'pgi_btn',
            exec: () => {
              const newObd = `PNL${obdCounter}`;
              setObdCounter((n) => n + 1);
              setCapturedObds((prev) => [
                {
                  demandId: 'PB10NH1010_20261220',
                  vehicleNo: 'PB10NH1010',
                  salesOrder: 'PNL0104100',
                  obdNo: newObd,
                  qtyText: '90 BAG (FG500025+FG500027 · 1 OBD)',
                  isPartial: false,
                },
                ...prev,
              ]);
              setScreen('INITIAL');
              setSoInput('');
              setMsgBar({
                tone: 'success',
                text: `Outbound Delivery ${newObd} saved (DC 10 Single OBD · No Split Needed)`,
              });
            },
          },
        ];
      }

      if (dc10SplitMode === '2_SINGLE_SKU_QTY') {
        return [
          {
            id: 'nq1_so',
            title: 'OBD 1/2 · Load DC 10 SO (FG500012 = 200 BAG → Manual 100+100)',
            detail:
              'Manual 1-SKU Qty Split: ek hi SKU FG500012 (200 BAG) ko 2 OBDs (100 + 100) me baanta gaya.',
            focusTarget: 'so_input',
            exec: () => {
              setSoInput('PNL0104100');
              setScreen('OVERVIEW');
              setOverviewTab('Item Overview');
              setSapItems([
                {
                  ...cloneSapItems(ch.orders[0].sapItems)[0],
                  delivQty: '200',
                  available: 200,
                  batches: [
                    {
                      ...cloneSapItems(ch.orders[0].sapItems)[0].batches[0],
                      delivQty: '200',
                      available: 200,
                    },
                  ],
                },
              ]);
              setMsgBar({
                tone: 'info',
                text: 'DC 10 Split Plan [OBD 1/2]: #10 FG500012 open 200 BAG → target 100 BAG.',
              });
            },
          },
          {
            id: 'nq2_split_100',
            title: 'OBD 1/2 · Batch Split (200 → 100) → Picking 100 → Veh Out',
            detail: 'Item 10 ko Batch Split + Picking 100 karke Vehicle PB10NH1010 fill hota hai.',
            focusTarget: 'pick_qty_10',
            exec: () => {
              setOverviewTab('Picking');
              setSapItems((prev) =>
                prev.map((it) => ({
                  ...it,
                  delivQty: '100',
                  pickedQty: '100',
                  batches: it.batches.map((b) => ({
                    ...b,
                    delivQty: '100',
                    pickedQty: '100',
                  })),
                }))
              );
              setScreen('HEADER');
              setHeaderTab('Custom');
              setVehicleOutInput('PB10NH1010');
              setMsgBar({
                tone: 'success',
                text: 'OBD 1/2 Picked 100 BAG · Vehicle PB10NH1010 filled.',
              });
            },
          },
          {
            id: 'nq3_pgi_1',
            title: 'OBD 1/2 · Post Goods Issue → First 100 BAG Saved',
            detail: 'Pehla 100 BAG OBD save ho gaya — ab OBD 2/2 bachi hui 100 BAG ke liye chalega.',
            focusTarget: 'pgi_btn',
            exec: () => {
              const obd1 = `PNL${obdCounter}`;
              setObdCounter((n) => n + 1);
              setCapturedObds((prev) => [
                {
                  demandId: 'PB10NH1010_20261220',
                  vehicleNo: 'PB10NH1010',
                  salesOrder: 'PNL0104100',
                  obdNo: obd1,
                  qtyText: '100/200 BAG (OBD 1/2)',
                  isPartial: true,
                },
                ...prev,
              ]);
              setScreen('INITIAL');
              setSoInput('');
              setMsgBar({
                tone: 'success',
                text: `OBD 1/2 Saved: ${obd1} (100 BAG). Loading OBD 2/2...`,
              });
            },
          },
          {
            id: 'nq4_load_2',
            title: 'OBD 2/2 · Re-Enter Same SO (Remaining 100 BAG) → PGI',
            detail: 'Remaining 100 BAG pick karke PGI → Dono OBDs (100 + 100) complete!',
            focusTarget: 'pgi_btn',
            exec: () => {
              const obd2 = `PNL${obdCounter}`;
              setObdCounter((n) => n + 1);
              setCapturedObds((prev) => [
                {
                  demandId: 'PB10NH1010_20261220',
                  vehicleNo: 'PB10NH1010',
                  salesOrder: 'PNL0104100',
                  obdNo: obd2,
                  qtyText: '100/200 BAG (OBD 2/2)',
                  isPartial: false,
                },
                ...prev,
              ]);
              setScreen('INITIAL');
              setSoInput('');
              setMsgBar({
                tone: 'success',
                text: `OBD 2/2 Saved: ${obd2} — Nestle DC 10 (100 + 100) complete!`,
              });
            },
          },
        ];
      }

      // Default ('2_MULTI_SKU'): Mixed Auto Rule -> 3 OBDs (OBD1: FG500012, OBD2: FG500014N08, OBD3: FG500025 + FG500027 Combined)
      return [
        {
          id: 'nm1_so_1',
          title: 'OBD 1/3 · Load SO (FG500012, FG500014N08, FG500025, FG500027)',
          detail:
            'Auto DC10 Rule detected: FG500012 (Separate OBD 1/3), FG500014N08 (Separate OBD 2/3), aur FG500025 + FG500027 (Combined OBD 3/3).',
          focusTarget: 'so_input',
          exec: () => {
            setSoInput('PNL0104100');
            setScreen('OVERVIEW');
            setOverviewTab('Item Overview');
            setSapItems(cloneSapItems(ch.orders[0].sapItems));
            setMsgBar({
              tone: 'info',
              text: 'OBD 1/3 Active: Keeping ONLY #10 FG500012 (50 BAG). Deleting #20, #30, #40...',
            });
          },
        },
        {
          id: 'nm2_obd1_pgi',
          title: 'OBD 1/3 · Keep #10 FG500012 (50), Delete Others → PGI',
          detail:
            'Bot #20, #30, #40 delete karke #10 FG500012 (50 BAG) ko pick + Veh Out + PGI karta hai → OBD 1 Saved!',
          focusTarget: 'pgi_btn',
          exec: () => {
            const obd1 = `PNL${obdCounter}`;
            setObdCounter((n) => n + 1);
            setCapturedObds((prev) => [
              {
                demandId: 'PB10NH1010_20261220',
                vehicleNo: 'PB10NH1010',
                salesOrder: 'PNL0104100',
                obdNo: obd1,
                qtyText: 'OBD 1/3 · FG500012 (50) [Separate]',
                isPartial: true,
              },
              ...prev,
            ]);
            setScreen('INITIAL');
            setSoInput('');
            setMsgBar({
              tone: 'success',
              text: `OBD 1/3 Saved: ${obd1} (FG500012 · 50 BAG). Loading OBD 2/3 (FG500014N08)...`,
            });
          },
        },
        {
          id: 'nm3_so_2',
          title: 'OBD 2/3 · Re-Load SO (From #20) → Keep FG500014N08 Only',
          detail:
            'FG500014N* rule match: Bot #30 & #40 ko ab delete rakh kar sirf #20 FG500014N08 (40 BAG) OBD 2/3 me pick karta hai!',
          focusTarget: 'from_item_input',
          exec: () => {
            setSoInput('PNL0104100');
            setFromItemInput('20');
            setScreen('OVERVIEW');
            setOverviewTab('Picking');
            setSapItems([
              {
                ...cloneSapItems(ch.orders[0].sapItems)[1],
                pickedQty: '40',
                batches: [
                  {
                    ...cloneSapItems(ch.orders[0].sapItems)[1].batches[0],
                    pickedQty: '40',
                  },
                ],
              },
            ]);
            setMsgBar({
              tone: 'info',
              text: 'OBD 2/3 Active: #20 FG500014N08 (40 BAG picked · Status C).',
            });
          },
        },
        {
          id: 'nm4_obd2_pgi',
          title: 'OBD 2/3 · Post Goods Issue → FG500014N08 Separate OBD Saved',
          detail: 'FG500014N08 ka alag OBD save ho gaya — ab baaki saare SKUs (#30 + #40) ek OBD me jayenge!',
          focusTarget: 'pgi_btn',
          exec: () => {
            const obd2 = `PNL${obdCounter}`;
            setObdCounter((n) => n + 1);
            setCapturedObds((prev) => [
              {
                demandId: 'PB10NH1010_20261220',
                vehicleNo: 'PB10NH1010',
                salesOrder: 'PNL0104100',
                obdNo: obd2,
                qtyText: 'OBD 2/3 · FG500014N08 (40) [Separate]',
                isPartial: true,
              },
              ...prev,
            ]);
            setScreen('INITIAL');
            setSoInput('');
            setFromItemInput('');
            setMsgBar({
              tone: 'success',
              text: `OBD 2/3 Saved: ${obd2} (FG500014N08). Loading OBD 3/3 (Combined Regular SKUs)...`,
            });
          },
        },
        {
          id: 'nm5_so_3',
          title: 'OBD 3/3 · Combine Baaki SKUs (FG500025 + FG500027) in 1 OBD',
          detail:
            'In codes ke alawa baaki dono regular SKUs (#30 FG500025 = 60 aur #40 FG500027 = 30) ek saath EK single OBD me pick hote hain!',
          focusTarget: 'pick_qty_30',
          exec: () => {
            setSoInput('PNL0104100');
            setFromItemInput('30');
            setScreen('OVERVIEW');
            setOverviewTab('Picking');
            setSapItems(
              cloneSapItems(ch.orders[0].sapItems.slice(2)).map((it) => ({
                ...it,
                pickedQty: it.delivQty,
                batches: it.batches.map((b) => ({ ...b, pickedQty: b.delivQty })),
              }))
            );
            setMsgBar({
              tone: 'info',
              text: 'OBD 3/3 Active: Keeping BOTH #30 FG500025 (60) + #40 FG500027 (30) together (Status C).',
            });
          },
        },
        {
          id: 'nm6_obd3_pgi',
          title: 'OBD 3/3 · Post Goods Issue → Combined OBD Saved (3/3 Done)',
          detail:
            'Tino OBDs complete: FG500012 (alag), FG500014N08 (alag), aur FG500025+FG500027 (ek combined single OBD)!',
          focusTarget: 'pgi_btn',
          exec: () => {
            const obd3 = `PNL${obdCounter}`;
            setObdCounter((n) => n + 1);
            setCapturedObds((prev) => [
              {
                demandId: 'PB10NH1010_20261220',
                vehicleNo: 'PB10NH1010',
                salesOrder: 'PNL0104100',
                obdNo: obd3,
                qtyText: 'OBD 3/3 · FG500025+FG500027 (90) [Combined]',
                isPartial: false,
              },
              ...prev,
            ]);
            setScreen('INITIAL');
            setSoInput('');
            setFromItemInput('');
            setMsgBar({
              tone: 'success',
              text: `OBD 3/3 Saved: ${obd3} — Nestle DC 10 Auto-Rule (2 Separate + 1 Combined) 100% Complete!`,
            });
          },
        },
      ];
    }

    // Challenge 6: full_so_pgi
    return [
      {
        id: 'f1_so_from',
        title: 'Fill Order PNL8126372 + From Item: 20',
        detail:
          'Is party ka item #20 se shuru hota hai, isliye Bot Order ke neeche "From item" me 20 bhar kar Enter karta hai.',
        focusTarget: 'from_item_input',
        exec: () => {
          setSoInput('PNL8126372');
          setFromItemInput('20');
          setScreen('OVERVIEW');
          setOverviewTab('Item Overview');
          setSapItems(cloneSapItems(ch.orders[0].sapItems));
          setMsgBar({
            tone: 'info',
            text: 'Overview loaded starting from Item #20 (FG500027 · 35 BAG).',
          });
        },
      },
      {
        id: 'f2_picking',
        title: 'Picking Tab → Picked Qty 35 (Status C)',
        detail: 'Picking tab par Item 20 ki Picked Qty 35 confirm hoti hai → Status C.',
        focusTarget: 'pick_qty_20',
        exec: () => {
          setOverviewTab('Picking');
          setSapItems((prev) =>
            prev.map((it) => ({
              ...it,
              pickedQty: '35',
              batches: it.batches.map((b) => ({ ...b, pickedQty: '35' })),
            }))
          );
          setMsgBar({
            tone: 'success',
            text: 'OvrllPickStatus: C (Fully Picked · 35 BAG).',
          });
        },
      },
      {
        id: 'f3_header',
        title: 'Header (Hat) → Custom → Vehicle No Out: CLR-553',
        detail: 'Header me jakar Custom tab ke Vehicle No Out box me CLR-553 fill hota hai.',
        focusTarget: 'veh_out_input',
        exec: () => {
          setScreen('HEADER');
          setHeaderTab('Custom');
          setVehicleOutInput('CLR-553');
          setMsgBar({
            tone: 'info',
            text: 'Vehicle No Out filled: CLR-553.',
          });
        },
      },
      {
        id: 'f4_pgi',
        title: 'Post Goods Issue → Saved OBD PNL8126xxxx',
        detail: 'Post Goods Issue dabte hi OBD save aur GaadiDispatch app me auto-sync ho jata hai!',
        focusTarget: 'pgi_btn',
        exec: () => {
          const newObd = `PNL${obdCounter}`;
          setObdCounter((n) => n + 1);
          setCapturedObds((prev) => [
            {
              demandId: 'SELF_20261220_164233',
              vehicleNo: 'CLR-553',
              salesOrder: 'PNL8126372',
              obdNo: newObd,
              qtyText: '35 BAG (#20)',
              isPartial: false,
            },
            ...prev,
          ]);
          setScreen('INITIAL');
          setSoInput('');
          setFromItemInput('');
          setMsgBar({
            tone: 'success',
            text: `Outbound Delivery ${newObd} has been saved`,
          });
        },
      },
    ];
  }, [
    challenge,
    startPlusOpenToggle,
    batchSplitMode,
    atpPolicy,
    autoSkipErr,
    restockedAvailable,
    swappedSkuMode,
    dc10SplitMode,
    obdCounter,
    balanceLedger,
  ]);

  // Ref to keep latest scriptSteps inside timer without resetting timer unnecessarily
  const scriptStepsRef = useRef(scriptSteps);
  scriptStepsRef.current = scriptSteps;

  const executeStepAt = useCallback((idx: number) => {
    const steps = scriptStepsRef.current;
    if (idx < 0 || idx >= steps.length) {
      setIsPlaying(false);
      return;
    }
    const step = steps[idx];
    setFocusTarget(step.focusTarget || null);
    setActiveExplanation(`${idx + 1}/${steps.length} · ${step.title}: ${step.detail}`);
    step.exec();
    setStepCursor(idx + 1);
    if (idx + 1 >= steps.length) {
      setIsPlaying(false);
    }
  }, []);

  useEffect(() => {
    if (!isPlaying) return;
    const steps = scriptStepsRef.current;
    if (stepCursor >= steps.length) {
      setIsPlaying(false);
      return;
    }
    const nextStep = steps[stepCursor];
    if (
      pauseBeforePgi &&
      nextStep?.focusTarget === 'pgi_btn' &&
      resumedPgiCursorRef.current !== stepCursor
    ) {
      setIsPlaying(false);
      setFocusTarget('pgi_btn');
      setMsgBar({
        tone: 'warning',
        text: '⏸ PAUSED BEFORE PGI (Verify Mode): SAP entries check karein → sahi ho to "Step" ya "Post Goods Issue" dabayein!',
      });
      setActiveExplanation(
        `⏸ Paused @ PGI (${stepCursor + 1}/${steps.length}): Optional Verify Mode ON hai — sab check karke "Step" ya "Auto-Run" se PGI complete karein.`
      );
      return;
    }
    const delay = fastSpeed ? 550 : 1250;
    const t = window.setTimeout(() => {
      resumedPgiCursorRef.current = null;
      executeStepAt(stepCursor);
    }, delay);
    return () => window.clearTimeout(t);
  }, [isPlaying, stepCursor, fastSpeed, pauseBeforePgi, executeStepAt]);

  const handleTogglePlay = () => {
    if (isPlaying) {
      setIsPlaying(false);
      return;
    }
    if (stepCursor >= scriptSteps.length) {
      resetScenarioState(selectedChallengeId, {
        keepRestock: true,
        keepSwap: true,
        preserveMemory: true,
      });
      window.setTimeout(() => setIsPlaying(true), 80);
      return;
    }
    if (pauseBeforePgi && scriptSteps[stepCursor]?.focusTarget === 'pgi_btn') {
      resumedPgiCursorRef.current = stepCursor;
    }
    setIsPlaying(true);
  };

  // Manual interactive handlers on the SAP WebGUI DOM (so user or REAL Chrome/Edge extension can click them!)
  const handleManualEnterOrder = () => {
    const typed = soInput.trim().toUpperCase();
    const matchOrder =
      challenge.orders.find((o) => o.salesOrder.toUpperCase() === typed) ||
      currentOrder;
    if (matchOrder.errorOnLoad && (!typed || typed === matchOrder.salesOrder)) {
      setMsgBar({ tone: 'error', text: matchOrder.errorOnLoad });
      return;
    }
    const oIdx = challenge.orders.indexOf(matchOrder);
    if (oIdx >= 0) setOrderIdx(oIdx);
    setScreen('OVERVIEW');
    setOverviewTab('Item Overview');
    const items = cloneSapItems(matchOrder.sapItems);
    if (challenge.id === 'short_atp_balance' && items[0]) {
      const avail = restockedAvailable ?? 7;
      items[0].material = swappedSkuMode ? 'FG500025' : 'FG500013';
      items[0].available = avail;
      items[0].delivQty = String(avail);
      if (items[0].batches[0]) {
        items[0].batches[0].available = avail;
        items[0].batches[0].delivQty = String(avail);
      }
    }
    setSapItems(items);
    setMsgBar({
      tone: 'info',
      text: `Outbound Delivery Create: Overview loaded (${matchOrder.salesOrder}).`,
    });
  };

  const handleToggleExpandItem = (itemNo: string) => {
    setSapItems((prev) =>
      prev.map((it) =>
        it.itemNo === itemNo ? { ...it, batchExpanded: !it.batchExpanded } : it
      )
    );
  };

  const handleClickMainItems = () => {
    setSapItems((prev) => prev.map((it) => ({ ...it, batchExpanded: false })));
    setMsgBar({ tone: 'info', text: 'Main items displayed (Batch structures collapsed).' });
  };

  const handleClickBatchSplitToolbar = () => {
    const sel = sapItems.find((it) => it.selected) || sapItems[0];
    if (!sel) {
      setMsgBar({ tone: 'warning', text: 'Select at least one line item first.' });
      return;
    }
    setDetailItemNo(sel.itemNo);
    setScreen('ITEM_DETAILS');
    setMsgBar({
      tone: 'info',
      text: `Item Details → Batch Split opened for Item ${sel.itemNo}.`,
    });
  };

  const handleBackFromSubscreen = () => {
    setScreen('OVERVIEW');
    setMsgBar({ tone: 'info', text: 'Returned to Outbound Delivery Create: Overview.' });
  };

  const handleDeleteToolbarClick = (fromScreen: 'OVERVIEW' | 'BATCH_SPLIT') => {
    if (fromScreen === 'OVERVIEW') {
      const sel = sapItems.filter((it) => it.selected).map((it) => it.itemNo);
      if (sel.length === 0) {
        setMsgBar({ tone: 'warning', text: 'Select item row(s) first before clicking Delete (-).' });
        return;
      }
      setDeleteConfirmModal({ open: true, target: 'OVERVIEW', itemNos: sel });
    } else if (detailItem) {
      const selB = detailItem.batches.filter((b) => b.selected).map((b) => b.itemNo);
      if (selB.length === 0) {
        setMsgBar({ tone: 'warning', text: 'Select batch split line (9000xx) first.' });
        return;
      }
      setDeleteConfirmModal({ open: true, target: 'BATCH_SPLIT', itemNos: selB });
    }
  };

  const handleConfirmDeleteYes = () => {
    if (!deleteConfirmModal) return;
    if (deleteConfirmModal.target === 'OVERVIEW') {
      const removeSet = new Set(deleteConfirmModal.itemNos);
      setSapItems((prev) => prev.filter((it) => !removeSet.has(it.itemNo)));
      setMsgBar({
        tone: 'success',
        text: `Deleted item(s): ${deleteConfirmModal.itemNos.join(', ')}`,
      });
    } else {
      const removeSet = new Set(deleteConfirmModal.itemNos);
      setSapItems((prev) =>
        prev.map((it) =>
          it.itemNo === detailItemNo
            ? { ...it, batches: it.batches.filter((b) => !removeSet.has(b.itemNo)) }
            : it
        )
      );
      setMsgBar({
        tone: 'success',
        text: `Deleted batch split line(s): ${deleteConfirmModal.itemNos.join(', ')}`,
      });
    }
    setDeleteConfirmModal(null);
  };

  const handleManualPgi = () => {
    if (!vehicleOutInput.trim()) {
      setMsgBar({
        tone: 'warning',
        text: 'Vehicle No Out missing! Open Header (Hat) → Custom → fill Vehicle No Out.',
      });
      return;
    }
    const newObd = `PNL${obdCounter}`;
    setObdCounter((n) => n + 1);
    setCapturedObds((prev) => [
      {
        demandId: currentOrder.demandId,
        vehicleNo: vehicleOutInput.trim(),
        salesOrder: currentOrder.salesOrder,
        obdNo: newObd,
        qtyText: 'Manual PGI',
        isPartial: false,
      },
      ...prev,
    ]);
    setScreen('INITIAL');
    setSoInput('');
    setFromItemInput('');
    setVehicleOutInput('');
    setMsgBar({
      tone: 'success',
      text: `Outbound Delivery ${newObd} has been saved`,
    });
  };

  // Interactive Scenario 4 helpers: Stock Arrival (+3) & Cancelled OBD -> Material Swap
  const handleSimulateRestock3 = () => {
    setRestockedAvailable(10);
    setIsPlaying(false);
    setStepCursor(0);
    setScreen('INITIAL');
    setSoInput('');
    setMsgBar({
      tone: 'info',
      text: 'Stock Arrived (+3 BAG): SAP ATP now shows 3/10 remaining ready for Re-OBD!',
    });
    setActiveExplanation(
      'Ab +3 stock aa gaya! "Auto-Run Demo" ya "Step >" dabayein to Bot baki 3 bags ka Re-OBD banayega.'
    );
  };

  const handleSimulateCancelAndSwapSku = () => {
    setSwappedSkuMode(true);
    setRestockedAvailable(10);
    setBalanceLedger([]);
    setCapturedObds([]);
    setIsPlaying(false);
    setStepCursor(0);
    setScreen('INITIAL');
    setSoInput('');
    setMsgBar({
      tone: 'warning',
      text: 'OBD Cancelled in SAP & SKU changed FG500013 → FG500025! Queue ready for fresh OBD.',
    });
    setActiveExplanation(
      'OBD cancel + SKU swap (FG500025) ho gaya — ab fresh Re-OBD chala kar check karein.'
    );
  };

  const handleRetrySkipped = (entry: SkippedOrderEntry) => {
    setSkippedOrders((prev) => prev.filter((s) => s.id !== entry.id));
    setOrderIdx(0);
    setSoInput(entry.salesOrder);
    setScreen('OVERVIEW');
    setOverviewTab('Picking');
    setSapItems([
      {
        itemNo: '10',
        material: 'FG500019',
        description: 'MILK BOOSTER 50KG BAG',
        uom: 'BAG',
        plant: '2100',
        sloc: '2100',
        itCa: 'TAN',
        delivQty: '30',
        pickedQty: '30',
        available: 30,
        batchExpanded: false,
        selected: false,
        batches: [
          {
            itemNo: '900001',
            batch: 'M620L004',
            sloc: '2100',
            delivQty: '30',
            pickedQty: '30',
            available: 30,
            sled: '14.03.2027',
            selected: false,
          },
        ],
      },
    ]);
    setScreen('HEADER');
    setHeaderTab('Custom');
    setVehicleOutInput('PB10FF9012');
    setMsgBar({
      tone: 'success',
      text: `Retry ${entry.salesOrder}: Stock unlocked! Vehicle PB10FF9012 filled — click Post Goods Issue.`,
    });
  };

  const handleLoadQueueToRealBot = () => {
    const payload = buildScenarioQueuePayload(challenge);
    publishVl01nQueueToExtension(payload, true);
    const json = JSON.stringify(payload, null, 2);
    void copyTextToClipboard(json);
    const msg = `Scenario "${challenge.shortTitle}" ka Queue Chrome/Edge Extension me load & clipboard par copy ho gaya!`;
    setExtBridgeNotice(msg);
    onPublishedQueue?.(msg);
    window.setTimeout(() => setExtBridgeNotice(''), 5000);
  };

  const focusClass = (id: string) =>
    focusTarget === id
      ? 'ring-2 ring-amber-500 ring-offset-1 bg-amber-50 transition-all'
      : '';

  const cumulQty = useMemo(() => {
    if (!detailItem) return 0;
    return detailItem.batches.reduce((s, b) => s + (Number(b.delivQty) || 0), 0);
  }, [detailItem]);

  const openQtyInDetail = useMemo(() => {
    if (!detailItem) return 0;
    return Math.max(0, detailItem.available - cumulQty);
  }, [detailItem, cumulQty]);

  return (
    <div
      className={
        standalone
          ? 'min-h-screen w-full bg-[#f5f6f7] flex flex-col text-slate-900'
          : 'flex flex-col h-full w-full bg-[#f5f6f7] text-slate-900 overflow-hidden'
      }
    >
      {/* Top Demo Controls Bar (Outside SAP Shell so WebGUI heuristic top >= 46px sees genuine SAP chrome) */}
      <div className="bg-slate-900 text-white px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 border-b border-slate-700 shrink-0">
        <div className="flex flex-wrap items-center gap-2 min-w-0">
          <span className="inline-flex items-center gap-1.5 font-bold text-xs text-sky-300">
            <Bot className="w-4 h-4 text-sky-400" />
            SAP VL01N Interactive Live Demo Sandbox
          </span>
          <span className="text-[10.5px] text-slate-300 hidden md:inline">
            · Off-hours / Bina Office SAP ke saare OBD cases live check karein
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={() => setShowCheatSheet((v) => !v)}
            className={`inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded border transition-colors ${
              showCheatSheet
                ? 'bg-amber-600 text-white border-amber-400'
                : 'bg-slate-800 hover:bg-slate-700 text-amber-300 border-slate-600'
            }`}
            title="Kis case me kya setting rakhein aur Bot chalane ka sahi rule dekhein"
          >
            <BookOpen className="w-3.5 h-3.5" />
            Cheat Sheet
          </button>
          <button
            type="button"
            onClick={handleLoadQueueToRealBot}
            className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-emerald-700 hover:bg-emerald-600 text-white rounded border border-emerald-500/60 transition-colors"
            title="Is demo scenario ka queue aapke asli Chrome/Edge Extension me load karein"
          >
            <ClipboardCopy className="w-3.5 h-3.5" />
            Load Queue to Real Bot
          </button>
          {!standalone && (
            <a
              href="?sap-vl01n-demo=1"
              target="_blank"
              rel="noopener noreferrer"
              onClick={() => handleLoadQueueToRealBot()}
              className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-indigo-600 hover:bg-indigo-500 text-white rounded border border-indigo-400/60 transition-colors"
              title="Naye browser tab me khol kar Alt+Shift+B se asli Extension se chalayein"
            >
              <ExternalLink className="w-3.5 h-3.5" />
              New Tab (Test Real v7.4 Bot)
            </a>
          )}
          {onClose && (
            <button
              type="button"
              onClick={onClose}
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold bg-slate-800 hover:bg-slate-700 text-slate-200 rounded border border-slate-600"
            >
              <X className="w-3.5 h-3.5" />
              Close
            </button>
          )}
        </div>
      </div>

      {/* Collapsible Quick Cheat Sheet Banner inside Demo */}
      {showCheatSheet && (
        <div className="bg-emerald-950 text-emerald-50 px-4 py-2.5 border-b border-emerald-800 text-[11px] space-y-1.5 shrink-0">
          <div className="flex items-center justify-between gap-2">
            <span className="font-bold text-emerald-300 flex items-center gap-1.5">
              <BookOpen className="w-3.5 h-3.5" />
              Quick Cheat Sheet · Kis Case Me Kya Setting Rakhein
            </span>
            <button
              type="button"
              onClick={() => setShowCheatSheet(false)}
              className="text-emerald-200 hover:text-white underline text-[10.5px]"
            >
              Hide
            </button>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2 text-[10.5px]">
            <div className="bg-white/10 rounded p-2">
              <strong className="text-amber-300">Pause @ PGI (Optional):</strong> ON par Bot Vehicle No Out fill karke PGI se pehle rukega taaki aap check kar sakein (Default saved across refresh).
            </div>
            <div className="bg-white/10 rounded p-2">
              <strong className="text-emerald-300">Normal / Kam Stock (7/10):</strong> Force OBD (ATP) + Auto-Skip ON + Ignore Done ON. Baki qty Balance me save hogi.
            </div>
            <div className="bg-white/10 rounded p-2">
              <strong className="text-sky-300">Partial Batch (300→50):</strong> (+) band karke select → Batch Split → Back → Picking (+) expand → 250 box clear + 50 Picked → (+) close → PGI.
            </div>
            <div className="bg-white/10 rounded p-2">
              <strong className="text-indigo-300">Nestle DC 10 &amp; Re-OBD:</strong> FG500012/001/023/039/014N* alag OBDs; baaki sab 1 Single OBD. Cancelled OBD par Re-OBD dabayein.
            </div>
          </div>
        </div>
      )}

      {/* Challenge Scenario Selector Strip */}
      <div className="bg-white border-b border-slate-200 px-3.5 py-2 flex flex-wrap items-center gap-1.5 shrink-0">
        {CHALLENGES.map((c) => {
          const active = c.id === selectedChallengeId;
          return (
            <button
              key={c.id}
              type="button"
              onClick={() => handleSelectChallenge(c.id)}
              className={`px-2.5 py-1.5 rounded-md text-[11px] font-semibold border transition-colors flex items-center gap-1.5 ${
                active
                  ? 'bg-[#0070f2] text-white border-[#0057c2]'
                  : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
              }`}
            >
              <span>{c.shortTitle}</span>
              <span
                className={`text-[9.5px] px-1.5 py-0.5 rounded font-mono-num ${
                  active ? 'bg-white/20 text-white' : 'bg-white text-slate-600 border border-slate-200'
                }`}
              >
                {c.badge}
              </span>
            </button>
          );
        })}
      </div>

      {/* Player & Problem Context Bar */}
      <div className="bg-slate-50 border-b border-slate-200 px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 shrink-0">
        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={handleTogglePlay}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-bold text-white transition-colors ${
              isPlaying
                ? 'bg-amber-600 hover:bg-amber-700'
                : 'bg-emerald-700 hover:bg-emerald-800'
            }`}
          >
            {isPlaying ? <Pause className="w-3.5 h-3.5" /> : <Play className="w-3.5 h-3.5" />}
            {isPlaying
              ? 'Pause Demo'
              : stepCursor >= scriptSteps.length
              ? 'Replay Auto Demo'
              : 'Auto-Run Live Demo'}
          </button>

          <button
            type="button"
            disabled={isPlaying || stepCursor >= scriptSteps.length}
            onClick={() => executeStepAt(stepCursor)}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-md text-xs font-semibold bg-white border border-slate-300 text-slate-800 hover:bg-slate-100 disabled:opacity-45"
          >
            <StepForward className="w-3.5 h-3.5 text-blue-700" />
            Step ({Math.min(stepCursor + 1, scriptSteps.length)}/{scriptSteps.length})
          </button>

          <button
            type="button"
            onClick={() => resetScenarioState()}
            className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-md text-xs font-semibold bg-white border border-slate-300 text-slate-700 hover:bg-slate-100"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Reset
          </button>

          <button
            type="button"
            onClick={() => setFastSpeed((f) => !f)}
            className={`inline-flex items-center gap-1 px-2 py-1.5 rounded-md text-[11px] font-semibold border ${
              fastSpeed
                ? 'bg-blue-50 border-blue-300 text-blue-800'
                : 'bg-white border-slate-300 text-slate-700'
            }`}
          >
            <FastForward className="w-3 h-3" />
            {fastSpeed ? 'Speed: Fast' : 'Speed: Normal'}
          </button>

          {selectedChallengeId === 'partial_300_50' && (
            <label className="inline-flex items-center gap-1.5 px-2 py-1 rounded bg-white border border-amber-300 text-[11px] font-semibold text-amber-950 cursor-pointer">
              <input
                type="checkbox"
                checked={startPlusOpenToggle}
                onChange={(e) => setStartPlusOpenToggle(e.target.checked)}
                className="rounded border-amber-400"
              />
              Start with (+) already expanded
            </label>
          )}
        </div>

        <div className="text-[11px] font-medium text-slate-700 bg-white border border-slate-200 rounded px-2.5 py-1 max-w-2xl">
          <span className="font-bold text-blue-800">Live Action: </span>
          {activeExplanation}
        </div>
      </div>

      {extBridgeNotice && (
        <div className="bg-emerald-700 text-white text-xs font-semibold px-4 py-1.5 flex items-center justify-between">
          <span>{extBridgeNotice}</span>
          <button type="button" onClick={() => setExtBridgeNotice('')} className="underline text-[11px]">
            OK
          </button>
        </div>
      )}

      {/* Main Workspace Split: Left = Authentic SAP S/4HANA Cloud VL01N WebGUI, Right = Bot HUD & Challenge State */}
      <div className="flex-1 min-h-0 grid grid-cols-1 lg:grid-cols-12 overflow-hidden">
        {/* LEFT (8/12): AUTHENTIC SAP S/4HANA CLOUD WEBGUI DOM */}
        <div className="lg:col-span-8 flex flex-col min-h-0 border-r border-slate-300 bg-white overflow-auto">
          {/* SAP Shell Header (#shell-header height 42px so real extension knows header icons vs WebGUI Back) */}
          <div
            id="shell-header"
            className="sapUshellShellHead h-[42px] bg-[#354a5f] text-white px-3.5 flex items-center justify-between shrink-0 select-none"
          >
            <div className="flex items-center gap-3">
              <span className="font-black tracking-tight text-sm bg-white/10 px-2 py-0.5 rounded">
                SAP
              </span>
              <span className="text-xs font-semibold text-sky-200">S/4HANA Cloud</span>
              <span className="text-xs font-semibold text-white">
                {screen === 'INITIAL'
                  ? 'Create Outbound Delivery with Order Reference'
                  : screen === 'ITEM_DETAILS'
                  ? 'Outbound Delivery Create: Item Details'
                  : screen === 'HEADER'
                  ? 'Outbound Delivery Create: Header'
                  : 'Outbound Delivery Create: Overview'}
              </span>
            </div>
            <div className="text-[11px] font-mono-num text-slate-200">
              {standalone
                ? 'Press Alt+Shift+B to test real Chrome Extension'
                : 'Interactive VL01N Simulator'}
            </div>
          </div>

          {/* SAP Menu Strip */}
          <div className="bg-[#eff4f9] border-b border-slate-200 px-3 py-1 flex flex-wrap items-center gap-4 text-[11px] text-[#0854a0] font-medium shrink-0">
            <span>Outbound Delivery ▾</span>
            <span>Edit ▾</span>
            <span>Goto ▾</span>
            <span>Extras ▾</span>
            <span>Environment ▾</span>
            <span>System ▾</span>
            <span>Help ▾</span>
          </div>

          {/* SAP WebGUI Action Toolbar (top >= 46px for real Back (F3) / Header Hat / PGI heuristics!) */}
          <div className="bg-[#f7f7f7] border-b border-slate-300 px-3 py-1.5 flex flex-wrap items-center gap-1.5 shrink-0">
            {screen !== 'INITIAL' && (
              <>
                <button
                  type="button"
                  title="Back (F3)"
                  aria-label="Back (F3)"
                  onClick={handleBackFromSubscreen}
                  className={`px-2 h-7 rounded border border-[#0854a0]/40 bg-white hover:bg-[#ebf3ff] text-[#0854a0] text-xs font-semibold inline-flex items-center gap-1 ${focusClass(
                    'back_f3_btn'
                  )}`}
                >
                  <span>◀ Back (F3)</span>
                </button>
                <button
                  type="button"
                  title="Display Header Details"
                  aria-label="Header Details"
                  onClick={() => {
                    setScreen('HEADER');
                    setHeaderTab('Custom');
                    setMsgBar({
                      tone: 'info',
                      text: 'Outbound Delivery Header opened (Custom tab active).',
                    });
                  }}
                  className={`px-2 h-7 rounded border border-[#0854a0]/40 bg-white hover:bg-[#ebf3ff] text-[#0854a0] text-xs font-semibold inline-flex items-center gap-1 ${focusClass(
                    'header_btn'
                  )}`}
                >
                  <span aria-hidden="true">🎓</span>
                  <span className="sr-only">Header Details</span>
                </button>
                <button
                  type="button"
                  onClick={handleManualPgi}
                  className={`px-2.5 h-7 rounded border border-[#0854a0] bg-white hover:bg-[#ebf3ff] text-[#0854a0] text-xs font-bold ${focusClass(
                    'pgi_btn'
                  )}`}
                >
                  Post Goods Issue
                </button>
              </>
            )}
            {screen === 'INITIAL' && (
              <button
                type="button"
                onClick={handleManualEnterOrder}
                className="px-3 h-7 rounded border border-[#0854a0] bg-[#0854a0] hover:bg-[#06417c] text-white text-xs font-semibold"
              >
                Continue (Enter)
              </button>
            )}
          </div>

          {/* SAP Screen Body */}
          <div className="flex-1 p-4 space-y-4 bg-white overflow-auto">
            {screen === 'INITIAL' && (
              <div className="max-w-xl border border-slate-200 rounded bg-[#fafafa] p-4 space-y-3">
                <div className="text-xs font-bold text-slate-700 border-b border-slate-200 pb-1.5">
                  VL01N · Selection Criteria
                </div>
                <table className="w-full text-xs">
                  <tbody>
                    <tr>
                      <td className="py-1.5 pr-3 w-36 text-right font-medium text-slate-700">
                        <label htmlFor="sap-shipping-pt">Shipping Point:*</label>
                      </td>
                      <td className="py-1.5">
                        <input
                          id="sap-shipping-pt"
                          aria-label="Shipping Point"
                          value={shippingPointInput}
                          onChange={(e) => setShippingPointInput(e.target.value)}
                          className="w-28 h-6 px-2 border border-slate-400 bg-white font-mono-num text-xs"
                        />
                      </td>
                    </tr>
                    <tr>
                      <td className="py-1.5 pr-3 text-right font-medium text-slate-700">
                        <label htmlFor="sap-selection-date">Selection Date:</label>
                      </td>
                      <td className="py-1.5">
                        <input
                          id="sap-selection-date"
                          aria-label="Selection Date"
                          defaultValue="20.12.2026"
                          className="w-32 h-6 px-2 border border-slate-400 bg-white font-mono-num text-xs"
                        />
                      </td>
                    </tr>
                    <tr>
                      <td className="py-1.5 pr-3 text-right font-medium text-slate-700">
                        <label htmlFor="sap-order-input">Order:*</label>
                      </td>
                      <td className="py-1.5">
                        <input
                          id="sap-order-input"
                          name="LV50C-VBELN"
                          aria-label="Order:*"
                          title="Sales Order"
                          value={soInput}
                          onChange={(e) => setSoInput(e.target.value)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') handleManualEnterOrder();
                          }}
                          placeholder={currentOrder.salesOrder}
                          className={`w-44 h-6 px-2 border border-slate-500 bg-white font-mono-num text-xs ${focusClass(
                            'so_input'
                          )}`}
                        />
                      </td>
                    </tr>
                    <tr>
                      <td className="py-1.5 pr-3 text-right font-medium text-slate-700">
                        <label htmlFor="sap-from-item">From item:</label>
                      </td>
                      <td className="py-1.5 flex items-center gap-2">
                        <input
                          id="sap-from-item"
                          name="LV50C-ABPOS"
                          aria-label="From item"
                          value={fromItemInput}
                          onChange={(e) => setFromItemInput(e.target.value)}
                          placeholder={currentOrder.fromItemDefault || '10'}
                          className={`w-20 h-6 px-2 border border-slate-400 bg-white font-mono-num text-xs ${focusClass(
                            'from_item_input'
                          )}`}
                        />
                        <span className="text-[11px] text-slate-500">To item:</span>
                        <input
                          aria-label="To item"
                          className="w-20 h-6 px-2 border border-slate-300 bg-white font-mono-num text-xs"
                        />
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            )}

            {screen === 'OVERVIEW' && (
              <div className="space-y-3">
                {/* Document Top Meta */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs bg-[#f9fafb] border border-slate-200 rounded p-2.5">
                  <div className="flex items-center gap-2">
                    <span className="text-slate-600 w-28">Outbound Deliv.:</span>
                    <input
                      readOnly
                      value=""
                      className="w-32 h-6 px-2 border border-slate-300 bg-slate-100 font-mono-num text-xs"
                    />
                  </div>
                  <div className="flex items-center gap-2">
                    <span className="text-slate-600 w-28">Document Date:</span>
                    <input
                      readOnly
                      value="20.12.2026"
                      className="w-28 h-6 px-2 border border-slate-300 bg-white font-mono-num text-xs"
                    />
                  </div>
                  <div className="sm:col-span-2 flex flex-wrap items-center gap-2">
                    <span className="text-slate-600 w-28">Ship-to Party:</span>
                    <input
                      readOnly
                      value={currentOrder.partyCode}
                      className="w-24 h-6 px-2 border border-slate-300 bg-white font-mono-num text-xs font-semibold"
                    />
                    <span className="text-slate-700 font-medium">{currentOrder.partyName}</span>
                  </div>
                </div>

                {/* SAP Overview Tabs */}
                <div className="flex flex-wrap items-center gap-4 border-b border-slate-300 text-xs">
                  {(
                    [
                      'Item Overview',
                      'Picking',
                      'Loading',
                      'Shipment',
                      'Status Overview',
                    ] as OverviewTab[]
                  ).map((tab) => {
                    const active = overviewTab === tab;
                    return (
                      <div
                        key={tab}
                        role="tab"
                        aria-selected={active}
                        tabIndex={0}
                        onClick={() => setOverviewTab(tab)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter' || e.key === ' ') setOverviewTab(tab);
                        }}
                        className={`pb-1.5 cursor-pointer select-none border-b-2 transition-colors ${
                          active
                            ? 'border-[#0854a0] text-[#0854a0] font-bold'
                            : 'border-transparent text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        {tab}
                      </div>
                    );
                  })}
                </div>

                {/* Picking Status Banner on Picking tab */}
                {overviewTab === 'Picking' ? (
                  <div className="flex flex-wrap items-center gap-6 bg-[#f9fafb] border border-slate-200 rounded px-3 py-2 text-xs">
                    <div className="flex items-center gap-2">
                      <span className="text-slate-600">Pick Date/Time:</span>
                      <span className="font-mono-num border border-slate-300 bg-white px-2 py-0.5">
                        20.12.2026
                      </span>
                    </div>
                    <div className="flex items-center gap-2">
                      <span className="text-slate-600">OvrllPickStatus:</span>
                      <span
                        className={`font-mono-num font-bold px-2 py-0.5 border ${
                          overallPickStatus.code === 'C'
                            ? 'bg-emerald-50 border-emerald-400 text-emerald-900'
                            : overallPickStatus.code === 'B'
                            ? 'bg-amber-50 border-amber-400 text-amber-900'
                            : 'bg-white border-slate-300 text-slate-800'
                        }`}
                      >
                        {overallPickStatus.code}
                      </span>
                      <span className="font-medium text-slate-700">{overallPickStatus.label}</span>
                    </div>
                  </div>
                ) : (
                  <div className="flex flex-wrap items-center gap-6 bg-[#f9fafb] border border-slate-200 rounded px-3 py-2 text-xs">
                    <div>
                      Planned GI: <span className="font-mono-num font-semibold">20.12.2026</span>
                    </div>
                    <div>
                      Shipping Pt: <span className="font-mono-num font-semibold">{shippingPointInput}</span>
                    </div>
                    <div>
                      SO Ref: <span className="font-mono-num font-semibold">{currentOrder.salesOrder}</span>
                    </div>
                  </div>
                )}

                {/* Authentic SAP ALV Grid Table */}
                <div className="border border-slate-300 rounded overflow-x-auto">
                  <div className="bg-[#f2f4f5] px-2.5 py-1 text-[11px] font-semibold text-slate-700 border-b border-slate-300">
                    {sapItems.some((i) => i.batchExpanded)
                      ? `Batch Structure for Item ${sapItems.find((i) => i.batchExpanded)?.itemNo || '10'}`
                      : overviewTab === 'Picking'
                      ? 'Picking Items'
                      : 'All Items'}
                  </div>
                  <table className="w-full text-xs border-collapse font-mono-num">
                    <thead>
                      <tr className="bg-[#eff4f9] text-slate-700 border-b border-slate-300 text-left">
                        <th className="w-8 px-2 py-1.5 border-r border-slate-200 text-center">Sel</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">Itm</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">Material</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">SLoc</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">Deliv. Qty</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">Un</th>
                        {overviewTab === 'Picking' && (
                          <th className="px-2 py-1.5 border-r border-slate-200">Picked Qty</th>
                        )}
                        <th className="px-2 py-1.5 border-r border-slate-200">Batch</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">B...</th>
                        <th className="px-2 py-1.5">Description</th>
                      </tr>
                    </thead>
                    <tbody>
                      {sapItems.map((it) => (
                        <React.Fragment key={it.itemNo}>
                          <tr
                            className={`border-b border-slate-200 ${
                              it.selected ? 'bg-amber-50' : 'bg-white hover:bg-slate-50'
                            }`}
                          >
                            <td className="px-2 py-1 border-r border-slate-200 text-center">
                              <input
                                type="checkbox"
                                aria-label={`Select item ${it.itemNo}`}
                                checked={it.selected}
                                onChange={() =>
                                  setSapItems((prev) =>
                                    prev.map((x) =>
                                      x.itemNo === it.itemNo
                                        ? { ...x, selected: !x.selected }
                                        : x
                                    )
                                  )
                                }
                                className={focusClass(`row_cb_${it.itemNo}`)}
                              />
                            </td>
                            <td className="px-2 py-1 border-r border-slate-200 font-semibold text-[#0854a0]">
                              {it.itemNo}
                            </td>
                            <td className="px-2 py-1 border-r border-slate-200 font-semibold text-[#0854a0]">
                              {it.material}
                            </td>
                            <td className="px-2 py-1 border-r border-slate-200">{it.sloc}</td>
                            <td className="px-1.5 py-1 border-r border-slate-200">
                              <input
                                aria-label={`Deliv. Qty ${it.itemNo}`}
                                value={it.delivQty}
                                onChange={(e) => {
                                  const val = e.target.value;
                                  setSapItems((prev) =>
                                    prev.map((x) =>
                                      x.itemNo === it.itemNo ? { ...x, delivQty: val } : x
                                    )
                                  );
                                }}
                                className="w-16 h-6 px-1.5 border border-slate-400 bg-white text-right text-xs"
                              />
                            </td>
                            <td className="px-2 py-1 border-r border-slate-200">{it.uom}</td>
                            {overviewTab === 'Picking' && (
                              <td className="px-1.5 py-1 border-r border-slate-200">
                                {it.batchExpanded ? (
                                  <span className="text-slate-400 text-[10px]">split</span>
                                ) : (
                                  <input
                                    aria-label={`Picked Qty ${it.itemNo}`}
                                    value={it.pickedQty || it.batches[0]?.pickedQty || ''}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      setSapItems((prev) =>
                                        prev.map((x) =>
                                          x.itemNo === it.itemNo
                                            ? {
                                                ...x,
                                                pickedQty: val,
                                                batches: x.batches.map((b, bi) =>
                                                  bi === 0 ? { ...b, pickedQty: val } : b
                                                ),
                                              }
                                            : x
                                        )
                                      );
                                    }}
                                    className={`w-16 h-6 px-1.5 border border-slate-400 bg-white text-right text-xs ${focusClass(
                                      `pick_qty_${it.itemNo}`
                                    )}`}
                                  />
                                )}
                              </td>
                            )}
                            <td className="px-2 py-1 border-r border-slate-200 text-slate-600">
                              {!it.batchExpanded && it.batches.length === 1
                                ? it.batches[0].batch
                                : ''}
                            </td>
                            <td className="px-2 py-1 border-r border-slate-200 text-center">
                              <button
                                type="button"
                                title={
                                  it.batchExpanded
                                    ? 'Collapse Batch Split (-)'
                                    : 'Expand Batch Split (+)'
                                }
                                aria-label={
                                  it.batchExpanded
                                    ? 'Collapse Batch Split'
                                    : 'Expand Batch Split'
                                }
                                onClick={() => handleToggleExpandItem(it.itemNo)}
                                className={`w-6 h-6 rounded border border-[#0854a0]/50 bg-white hover:bg-[#ebf3ff] text-[#0854a0] font-bold text-xs inline-flex items-center justify-center ${focusClass(
                                  `row_plus_${it.itemNo}`
                                )}`}
                              >
                                {it.batchExpanded ? '−' : '+'}
                              </button>
                            </td>
                            <td className="px-2 py-1 font-sans text-slate-700 truncate max-w-[200px]">
                              {it.description}
                            </td>
                          </tr>

                          {/* Expanded Batch Sub-Rows (900001, 900002...) */}
                          {it.batchExpanded &&
                            it.batches.map((b) => (
                              <tr
                                key={`${it.itemNo}_${b.itemNo}`}
                                className="border-b border-slate-200 bg-slate-50/70"
                              >
                                <td className="px-2 py-1 border-r border-slate-200 text-center">
                                  <input
                                    type="checkbox"
                                    aria-label={`Select sub-item ${b.itemNo}`}
                                    checked={b.selected}
                                    onChange={() =>
                                      setSapItems((prev) =>
                                        prev.map((x) =>
                                          x.itemNo === it.itemNo
                                            ? {
                                                ...x,
                                                batches: x.batches.map((sb) =>
                                                  sb.itemNo === b.itemNo
                                                    ? { ...sb, selected: !sb.selected }
                                                    : sb
                                                ),
                                              }
                                            : x
                                        )
                                      )
                                    }
                                  />
                                </td>
                                <td className="px-2 py-1 border-r border-slate-200 text-[#0854a0] pl-4">
                                  {b.itemNo}
                                </td>
                                <td className="px-2 py-1 border-r border-slate-200">{it.material}</td>
                                <td className="px-2 py-1 border-r border-slate-200">{b.sloc}</td>
                                <td className="px-1.5 py-1 border-r border-slate-200">
                                  <input
                                    aria-label={`Deliv. Qty ${b.itemNo}`}
                                    value={b.delivQty}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      setSapItems((prev) =>
                                        prev.map((x) =>
                                          x.itemNo === it.itemNo
                                            ? {
                                                ...x,
                                                batches: x.batches.map((sb) =>
                                                  sb.itemNo === b.itemNo
                                                    ? { ...sb, delivQty: val }
                                                    : sb
                                                ),
                                              }
                                            : x
                                        )
                                      );
                                    }}
                                    className="w-16 h-6 px-1.5 border border-slate-400 bg-white text-right text-xs"
                                  />
                                </td>
                                <td className="px-2 py-1 border-r border-slate-200">{it.uom}</td>
                                {overviewTab === 'Picking' && (
                                  <td className="px-1.5 py-1 border-r border-slate-200">
                                    <input
                                      aria-label={`Picked Qty ${b.itemNo}`}
                                      value={b.pickedQty}
                                      onChange={(e) => {
                                        const val = e.target.value;
                                        setSapItems((prev) =>
                                          prev.map((x) =>
                                            x.itemNo === it.itemNo
                                              ? {
                                                  ...x,
                                                  batches: x.batches.map((sb) =>
                                                    sb.itemNo === b.itemNo
                                                      ? { ...sb, pickedQty: val }
                                                      : sb
                                                  ),
                                                }
                                              : x
                                          )
                                        );
                                      }}
                                      className={`w-16 h-6 px-1.5 border border-slate-400 bg-white text-right text-xs ${focusClass(
                                        `pick_qty_${b.itemNo}`
                                      )}`}
                                    />
                                  </td>
                                )}
                                <td className="px-2 py-1 border-r border-slate-200">{b.batch}</td>
                                <td className="px-2 py-1 border-r border-slate-200" />
                                <td className="px-2 py-1 font-sans text-slate-500">
                                  Batch Split Row · Avail {b.available}
                                </td>
                              </tr>
                            ))}
                        </React.Fragment>
                      ))}
                    </tbody>
                  </table>
                </div>

                {/* SAP Overview Bottom Toolbar */}
                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <button
                    type="button"
                    title="Delete item"
                    aria-label="Delete item (-)"
                    onClick={() => handleDeleteToolbarClick('OVERVIEW')}
                    className={`w-7 h-7 rounded border border-[#0854a0]/50 bg-white hover:bg-[#ebf3ff] text-[#0854a0] font-bold text-xs ${focusClass(
                      'delete_line_btn'
                    )}`}
                  >
                    −
                  </button>
                  <button
                    type="button"
                    onClick={handleClickBatchSplitToolbar}
                    className={`px-3 h-7 rounded border border-[#0854a0] bg-white hover:bg-[#ebf3ff] text-[#0854a0] text-xs font-semibold ${focusClass(
                      'batch_split_btn'
                    )}`}
                  >
                    Batch Split
                  </button>
                  <button
                    type="button"
                    onClick={handleClickMainItems}
                    className={`px-3 h-7 rounded border border-[#0854a0] bg-white hover:bg-[#ebf3ff] text-[#0854a0] text-xs font-semibold ${focusClass(
                      'main_items_btn'
                    )}`}
                  >
                    Main items
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setMsgBar({ tone: 'info', text: 'All items displayed in Overview grid.' })
                    }
                    className="px-3 h-7 rounded border border-[#0854a0] bg-white hover:bg-[#ebf3ff] text-[#0854a0] text-xs font-semibold"
                  >
                    All items
                  </button>
                </div>
              </div>
            )}

            {screen === 'ITEM_DETAILS' && detailItem && (
              <div className="space-y-3">
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs bg-[#f9fafb] border border-slate-200 rounded p-2.5">
                  <div>
                    Item: <span className="font-mono-num font-bold">{detailItem.itemNo}</span>
                  </div>
                  <div>
                    Item Category: <span className="font-mono-num font-bold">{detailItem.itCa}</span>
                  </div>
                  <div className="col-span-2">
                    Material: <span className="font-mono-num font-bold">{detailItem.material}</span>{' '}
                    <span className="text-slate-600">{detailItem.description}</span>
                  </div>
                </div>

                {/* Item Details Tabs (NO Item Overview tab, matching real VL01N!) */}
                <div className="flex flex-wrap items-center gap-4 border-b border-slate-300 text-xs">
                  {['Processing', 'Material', 'Batch Split', 'Picking', 'Loading and Shipment'].map(
                    (tab) => {
                      const active = tab === 'Batch Split';
                      return (
                        <div
                          key={tab}
                          role="tab"
                          aria-selected={active}
                          className={`pb-1.5 border-b-2 ${
                            active
                              ? 'border-[#0854a0] text-[#0854a0] font-bold'
                              : 'border-transparent text-slate-600'
                          }`}
                        >
                          {tab}
                        </div>
                      );
                    }
                  )}
                </div>

                <div className="flex flex-wrap items-center gap-6 bg-[#f9fafb] border border-slate-200 rounded px-3 py-2 text-xs">
                  <div>
                    Plant: <span className="font-mono-num font-semibold">{detailItem.plant}</span>
                  </div>
                  <div>
                    Open qty:{' '}
                    <span className="font-mono-num font-bold px-2 py-0.5 border border-slate-300 bg-white">
                      {openQtyInDetail} BAG
                    </span>
                  </div>
                  <div>
                    Cumul.qty:{' '}
                    <span className="font-mono-num font-bold px-2 py-0.5 border border-slate-300 bg-white">
                      {cumulQty} BAG
                    </span>
                  </div>
                </div>

                <div className="border border-slate-300 rounded overflow-x-auto">
                  <div className="bg-[#f2f4f5] px-2.5 py-1 text-[11px] font-semibold text-slate-700 border-b border-slate-300">
                    Batch split items
                  </div>
                  <table className="w-full text-xs border-collapse font-mono-num">
                    <thead>
                      <tr className="bg-[#eff4f9] text-slate-700 border-b border-slate-300 text-left">
                        <th className="w-8 px-2 py-1.5 border-r border-slate-200 text-center">Sel</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">Item</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">Batch</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">SLoc</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">Delivery Quantity</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">SU</th>
                        <th className="px-2 py-1.5 border-r border-slate-200">Available</th>
                        <th className="px-2 py-1.5">SLED/BBD</th>
                      </tr>
                    </thead>
                    <tbody>
                      {detailItem.batches.map((b) => (
                        <tr
                          key={b.itemNo}
                          className={`border-b border-slate-200 ${
                            b.selected ? 'bg-amber-50' : 'bg-white'
                          }`}
                        >
                          <td className="px-2 py-1 border-r border-slate-200 text-center">
                            <input
                              type="checkbox"
                              aria-label={`Select batch ${b.itemNo}`}
                              checked={b.selected}
                              onChange={() =>
                                setSapItems((prev) =>
                                  prev.map((x) =>
                                    x.itemNo === detailItemNo
                                      ? {
                                          ...x,
                                          batches: x.batches.map((sb) =>
                                            sb.itemNo === b.itemNo
                                              ? { ...sb, selected: !sb.selected }
                                              : sb
                                          ),
                                        }
                                      : x
                                  )
                                )
                              }
                            />
                          </td>
                          <td className="px-2 py-1 border-r border-slate-200 text-[#0854a0] font-semibold">
                            {b.itemNo}
                          </td>
                          <td className="px-2 py-1 border-r border-slate-200">{b.batch}</td>
                          <td className="px-2 py-1 border-r border-slate-200">{b.sloc}</td>
                          <td className="px-1.5 py-1 border-r border-slate-200">
                            <input
                              aria-label={`Batch Split Delivery Quantity ${b.itemNo}`}
                              value={b.delivQty}
                              onChange={(e) => {
                                const val = e.target.value;
                                setSapItems((prev) =>
                                  prev.map((x) =>
                                    x.itemNo === detailItemNo
                                      ? {
                                          ...x,
                                          batches: x.batches.map((sb) =>
                                            sb.itemNo === b.itemNo
                                              ? { ...sb, delivQty: val }
                                              : sb
                                          ),
                                        }
                                      : x
                                  )
                                );
                              }}
                              className={`w-20 h-6 px-1.5 border border-slate-400 bg-white text-right text-xs ${focusClass(
                                `batch_deliv_${b.itemNo}`
                              )}`}
                            />
                          </td>
                          <td className="px-2 py-1 border-r border-slate-200">{detailItem.uom}</td>
                          <td className="px-2 py-1 border-r border-slate-200 text-right">
                            {b.available}
                          </td>
                          <td className="px-2 py-1">{b.sled}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <button
                    type="button"
                    title="Delete Batch Split line (-)"
                    aria-label="Delete Batch Split (-)"
                    onClick={() => handleDeleteToolbarClick('BATCH_SPLIT')}
                    className={`w-7 h-7 rounded border border-[#0854a0]/50 bg-white hover:bg-[#ebf3ff] text-[#0854a0] font-bold text-xs ${focusClass(
                      'delete_line_btn'
                    )}`}
                  >
                    −
                  </button>
                  <button
                    type="button"
                    className="px-3 h-7 rounded border border-[#0854a0]/60 bg-white text-[#0854a0] text-xs font-semibold"
                  >
                    Batch determin.
                  </button>
                </div>
              </div>
            )}

            {screen === 'HEADER' && (
              <div className="space-y-3">
                <div className="flex flex-wrap items-center gap-4 border-b border-slate-300 text-xs">
                  {(['Processing', 'Texts', 'Custom'] as HeaderTab[]).map((tab) => {
                    const active = headerTab === tab;
                    return (
                      <div
                        key={tab}
                        role="tab"
                        aria-selected={active}
                        tabIndex={0}
                        onClick={() => setHeaderTab(tab)}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter' || e.key === ' ') setHeaderTab(tab);
                        }}
                        className={`pb-1.5 cursor-pointer border-b-2 ${
                          active
                            ? 'border-[#0854a0] text-[#0854a0] font-bold'
                            : 'border-transparent text-slate-600'
                        }`}
                      >
                        {tab}
                      </div>
                    );
                  })}
                </div>

                {headerTab === 'Custom' ? (
                  <div className="max-w-lg border border-slate-200 rounded bg-[#fafafa] p-4">
                    <table className="w-full text-xs">
                      <tbody>
                        <tr>
                          <td className="py-1.5 pr-3 w-40 text-right font-medium text-slate-700">
                            <label htmlFor="sap-veh-out">Vehicle No Out:</label>
                          </td>
                          <td className="py-1.5">
                            <input
                              id="sap-veh-out"
                              name="LIKP-VEH_OUT"
                              aria-label="Vehicle No Out"
                              value={vehicleOutInput}
                              onChange={(e) => setVehicleOutInput(e.target.value.toUpperCase())}
                              placeholder={currentOrder.vehicleNo}
                              className={`w-44 h-6 px-2 border border-slate-500 bg-white font-mono-num text-xs uppercase ${focusClass(
                                'veh_out_input'
                              )}`}
                            />
                          </td>
                        </tr>
                        <tr>
                          <td className="py-1.5 pr-3 text-right font-medium text-slate-700">
                            Transporter:
                          </td>
                          <td className="py-1.5">
                            <input
                              readOnly
                              value="SELF / LOCAL FREIGHT"
                              className="w-44 h-6 px-2 border border-slate-300 bg-slate-100 text-xs"
                            />
                          </td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                ) : (
                  <div className="p-4 border border-slate-200 rounded bg-[#fafafa] text-xs text-slate-600">
                    Click <strong>Custom</strong> tab to fill <strong>Vehicle No Out</strong>.
                  </div>
                )}
              </div>
            )}
          </div>

          {/* Authentic SAP #msgarea Status Footer */}
          <div
            id="msgarea"
            role="status"
            className={`px-3 py-2 border-t text-xs font-medium flex items-center gap-2 shrink-0 ${
              msgBar.tone === 'success'
                ? 'bg-emerald-50 border-emerald-300 text-emerald-950'
                : msgBar.tone === 'error'
                ? 'bg-rose-50 border-rose-300 text-rose-950'
                : msgBar.tone === 'warning'
                ? 'bg-amber-50 border-amber-300 text-amber-950'
                : 'bg-[#f7f7f7] border-slate-300 text-slate-800'
            } ${focusClass('sap_msgbar')}`}
          >
            {msgBar.tone === 'success' ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
            ) : msgBar.tone === 'error' ? (
              <AlertTriangle className="w-4 h-4 text-rose-700 shrink-0" />
            ) : (
              <span className="w-2 h-2 rounded-full bg-[#0854a0] shrink-0" />
            )}
            <span className="truncate">{msgBar.text}</span>
          </div>

          {/* Authentic WebGUI Delete Confirm Modal */}
          {deleteConfirmModal?.open && (
            <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4">
              <div
                role="dialog"
                aria-label="Delete selected item"
                className="w-full max-w-sm bg-white border border-slate-400 rounded shadow-xl overflow-hidden"
              >
                <div className="bg-[#354a5f] text-white px-3 py-2 text-xs font-bold">
                  Delete selected item
                </div>
                <div className="p-4 text-xs text-slate-800 space-y-2">
                  <p>
                    Delete selected line(s):{' '}
                    <strong className="font-mono-num">
                      {deleteConfirmModal.itemNos.join(', ')}
                    </strong>
                    ?
                  </p>
                </div>
                <div className="bg-slate-100 border-t border-slate-200 px-3 py-2 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={handleConfirmDeleteYes}
                    className="px-4 py-1 text-xs font-bold bg-[#0854a0] text-white rounded hover:bg-[#06417c]"
                  >
                    Yes
                  </button>
                  <button
                    type="button"
                    onClick={() => setDeleteConfirmModal(null)}
                    className="px-4 py-1 text-xs font-semibold bg-white border border-slate-300 text-slate-700 rounded hover:bg-slate-50"
                  >
                    No
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>

        {/* RIGHT (4/12): GD BOT HUD + SCENARIO INSPECTOR + BALANCE / SKIPPED / CAPTURED OBDs */}
        <div className="lg:col-span-4 bg-slate-50 p-3 space-y-3 overflow-auto">
          {/* Scenario Context Card */}
          <div className="bg-white border border-slate-200 rounded-lg p-3 space-y-2">
            <div className="text-[11px] font-bold uppercase tracking-wide text-slate-500">
              Challenge Details
            </div>
            <p className="text-xs text-slate-800 leading-relaxed">
              <strong>Problem:</strong> {challenge.problemSummary}
            </p>
            <p className="text-xs text-emerald-900 bg-emerald-50 border border-emerald-200 rounded px-2.5 py-1.5 leading-relaxed">
              <strong>Bot Solution:</strong> {challenge.whatBotDoes}
            </p>
          </div>

          {/* Interactive Policy & Scenario Controls */}
          <div className="bg-white border border-slate-200 rounded-lg p-3 space-y-2.5">
            <div className="flex items-center justify-between text-xs font-bold text-slate-900">
              <span className="inline-flex items-center gap-1.5">
                <Truck className="w-3.5 h-3.5 text-blue-700" />
                {currentOrder.vehicleNo} · SO {currentOrder.salesOrder}
              </span>
              <span className="font-mono-num text-[10.5px] px-1.5 py-0.5 rounded bg-blue-50 text-blue-800 border border-blue-200">
                DC {currentOrder.distChl}
              </span>
            </div>

            <div className="text-[11px] font-mono-num text-slate-700 bg-slate-50 border border-slate-200 rounded px-2.5 py-1.5">
              Demand:{' '}
              {currentOrder.demandLines.map((l) => (
                <span key={l.itemNo} className="font-bold text-slate-900 mr-2">
                  #{l.itemNo} {swappedSkuMode ? 'FG500025' : l.materialCode} = {l.qty} BAG
                </span>
              ))}
            </div>

            {/* ATP Policy Control */}
            <div className="space-y-1">
              <div className="text-[10.5px] font-bold text-slate-700">
                Stock Missing / Kam Hone Par (ATP Policy):
              </div>
              <div className="grid grid-cols-3 gap-1">
                {(
                  [
                    { id: 'FORCE_ATP', label: 'Force OBD (ATP)' },
                    { id: 'SKIP_SHORT', label: 'Skip Short' },
                    { id: 'STRICT_STOP', label: 'Strict (Stop)' },
                  ] as const
                ).map((p) => (
                  <button
                    key={p.id}
                    type="button"
                    onClick={() => setAtpPolicy(p.id)}
                    className={`py-1 px-1.5 rounded text-[10.5px] font-bold border transition-colors ${
                      atpPolicy === p.id
                        ? 'bg-emerald-700 text-white border-emerald-800'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    {p.label}
                  </button>
                ))}
              </div>
            </div>

            {/* Auto-Skip Err + Optional Persistent Pause @ PGI Toggles */}
            <div className="flex flex-wrap items-center justify-between gap-1.5 pt-0.5">
              <button
                type="button"
                onClick={() => setAutoSkipErr((v) => !v)}
                className={`px-2 py-1 rounded text-[10.5px] font-bold border ${
                  autoSkipErr
                    ? 'bg-emerald-700 text-white border-emerald-800'
                    : 'bg-slate-200 text-slate-700 border-slate-300'
                }`}
              >
                Auto-Skip Err: {autoSkipErr ? 'ON' : 'OFF'}
              </button>
              <button
                type="button"
                onClick={() => {
                  const next = savePauseBeforePgiSetting(!pauseBeforePgi);
                  setPauseBeforePgi(next);
                }}
                className={`inline-flex items-center gap-1 px-2 py-1 rounded text-[10.5px] font-bold border ${
                  pauseBeforePgi
                    ? 'bg-amber-700 text-white border-amber-800'
                    : 'bg-slate-700 text-white border-slate-800'
                }`}
                title="Optional Verify Mode: ON par demo PGI dabane se pehle rukega (Refresh ke baad bhi saved)"
              >
                <PauseCircle className="w-3 h-3" />
                Pause @ PGI: {pauseBeforePgi ? 'ON (Saved)' : 'OFF'}
              </button>
              <button
                type="button"
                onClick={() => {
                  const next = saveBatchSplitModeSetting(
                    batchSplitMode === 'with_picking_plus' ? 'button_only' : 'with_picking_plus'
                  );
                  setBatchSplitMode(next);
                }}
                className={`inline-flex items-center gap-1 px-2 py-1 rounded text-[10.5px] font-bold border ${
                  batchSplitMode === 'button_only'
                    ? 'bg-teal-700 text-white border-teal-800'
                    : 'bg-indigo-700 text-white border-indigo-800'
                }`}
                title="Simple (Default): Line select -> Batch Split button only, (+) kabhi expand nahi hoga. + Picking: Sirf Picking tab me (+) expand karega."
              >
                {batchSplitMode === 'button_only'
                  ? 'Batch: Simple · No +'
                  : 'Batch: + Picking'}
              </button>
              <span className="text-[10.5px] text-slate-500">
                Order {orderIdx + 1}/{challenge.orders.length}
              </span>
            </div>

            {/* Scenario 7 (Nestle DC 10) Auto SKU Rule vs Regular Controls */}
            {selectedChallengeId === 'nestle_dc10' && (
              <div className="pt-1.5 border-t border-slate-200 space-y-1.5">
                <div className="text-[10.5px] font-bold text-indigo-950">
                  Nestle DC 10 Case Chunein (Alag: FG500012, 001, 023, 039, 014N*):
                </div>
                <div className="grid grid-cols-1 gap-1">
                  {(
                    [
                      {
                        id: '2_MULTI_SKU',
                        label:
                          'Mixed Rule (3 OBDs): FG500012 alag · FG500014N08 alag · Baaki 2 SKUs 1 OBD',
                      },
                      {
                        id: '1_SINGLE_OBD',
                        label: 'Regular Party (1 OBD): Sirf FG500025 + FG500027 → 1 Single OBD',
                      },
                      {
                        id: '2_SINGLE_SKU_QTY',
                        label: 'Manual Qty Split (2 OBDs): Ek hi SKU FG500012 (100 + 100 BAG)',
                      },
                    ] as const
                  ).map((m) => (
                    <button
                      key={m.id}
                      type="button"
                      onClick={() => {
                        setDc10SplitMode(m.id);
                        resetScenarioState('nestle_dc10', { preserveMemory: true });
                      }}
                      className={`text-left px-2 py-1 rounded text-[10.5px] font-semibold border transition-colors ${
                        dc10SplitMode === m.id
                          ? 'bg-indigo-700 text-white border-indigo-800'
                          : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      {m.label}
                    </button>
                  ))}
                </div>
              </div>
            )}

            {/* Scenario 4 Interactive Restock & Material Swap Actions */}
            {selectedChallengeId === 'short_atp_balance' && (
              <div className="pt-1.5 border-t border-slate-200 space-y-1.5">
                <button
                  type="button"
                  onClick={handleSimulateRestock3}
                  className="w-full inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 rounded text-[11px] font-bold bg-amber-600 hover:bg-amber-700 text-white"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                  Stock Aaya (+3 Bags) → Re-OBD Remaining 3
                </button>
                <button
                  type="button"
                  onClick={handleSimulateCancelAndSwapSku}
                  className="w-full inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 rounded text-[11px] font-semibold bg-white hover:bg-slate-100 text-slate-800 border border-slate-300"
                >
                  <SkipForward className="w-3.5 h-3.5 text-indigo-700" />
                  Simulate OBD Cancel + Swap FG500013 → FG500025
                </button>
              </div>
            )}
          </div>

          {/* Step Checklist Progress */}
          <div className="bg-white border border-slate-200 rounded-lg p-3 space-y-1.5">
            <div className="text-[11px] font-bold text-slate-700 flex items-center justify-between">
              <span>Live Step Sequence</span>
              <span className="font-mono-num text-[10.5px] text-slate-500">
                {stepCursor}/{scriptSteps.length}
              </span>
            </div>
            <div className="space-y-1 max-h-44 overflow-y-auto pr-0.5">
              {scriptSteps.map((s, idx) => {
                const done = idx < stepCursor;
                const current = idx === stepCursor;
                return (
                  <button
                    key={s.id}
                    type="button"
                    onClick={() => executeStepAt(idx)}
                    className={`w-full text-left px-2 py-1 rounded text-[11px] flex items-center gap-2 border transition-colors ${
                      done
                        ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                        : current
                        ? 'bg-blue-50 border-blue-300 text-blue-950 font-semibold'
                        : 'bg-slate-50 border-slate-200 text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    <span className="w-4 h-4 rounded-full text-[9.5px] font-mono-num font-bold flex items-center justify-center shrink-0 bg-white border border-current">
                      {done ? <Check className="w-2.5 h-2.5" /> : idx + 1}
                    </span>
                    <span className="truncate">{s.title}</span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Balance / Partial Ledger Box */}
          {balanceLedger.length > 0 && (
            <div className="bg-amber-50 border border-amber-300 rounded-lg p-2.5 space-y-1.5">
              <div className="flex items-center justify-between">
                <span className="text-[11px] font-bold text-amber-950">
                  Balance / Partial Ledger ({balanceLedger.length})
                </span>
                {balanceLedger[0]?.remainingQty > 0 && (
                  <button
                    type="button"
                    onClick={handleSimulateRestock3}
                    className="px-2 py-0.5 rounded bg-amber-700 text-white text-[10px] font-bold"
                  >
                    Load Balance
                  </button>
                )}
              </div>
              {balanceLedger.map((b) => (
                <div
                  key={b.key}
                  className="font-mono-num text-[10.5px] bg-white border border-amber-200 rounded px-2 py-1 text-amber-950"
                >
                  <div>
                    {b.salesOrder} · {b.materialCode}:{' '}
                    <strong>
                      {b.punchedQty}/{b.demandQty} done → {b.remainingQty} baaki
                    </strong>
                  </div>
                  {b.obds.length > 0 && (
                    <div className="text-[10px] text-emerald-800">OBD: {b.obds.join(', ')}</div>
                  )}
                </div>
              ))}
            </div>
          )}

          {/* Skipped Orders Box */}
          {skippedOrders.length > 0 && (
            <div className="bg-rose-50 border border-rose-300 rounded-lg p-2.5 space-y-1.5">
              <div className="text-[11px] font-bold text-rose-950">
                Skipped Orders ({skippedOrders.length})
              </div>
              {skippedOrders.map((s) => (
                <div
                  key={s.id}
                  className="bg-white border border-rose-200 rounded p-2 text-[10.5px] space-y-1"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-mono-num font-bold text-rose-900">
                      {s.salesOrder} ({s.partyCode})
                    </span>
                    <button
                      type="button"
                      onClick={() => handleRetrySkipped(s)}
                      className="px-2 py-0.5 rounded bg-blue-700 hover:bg-blue-800 text-white font-bold text-[10px] inline-flex items-center gap-1"
                    >
                      <ArrowRight className="w-2.5 h-2.5" />
                      Retry
                    </button>
                  </div>
                  <div className="text-rose-800">{s.reason}</div>
                </div>
              ))}
            </div>
          )}

          {/* Captured OBDs Box */}
          {capturedObds.length > 0 && (
            <div className="bg-emerald-50 border border-emerald-300 rounded-lg p-2.5 space-y-1.5">
              <div className="text-[11px] font-bold text-emerald-950 flex items-center gap-1">
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700" />
                Captured OBDs ({capturedObds.length})
              </div>
              {capturedObds.map((c) => (
                <div
                  key={c.obdNo}
                  className="bg-white border border-emerald-200 rounded px-2 py-1 font-mono-num text-[10.5px] text-emerald-950 flex items-center justify-between gap-2"
                >
                  <div>
                    <div className="font-bold">
                      {c.obdNo} ← {c.salesOrder}
                    </div>
                    <div className="text-[10px] text-slate-600">
                      {c.vehicleNo} · {c.qtyText}
                    </div>
                  </div>
                  <span className="text-[9.5px] font-sans font-bold px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-900">
                    SYNCED
                  </span>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

interface SapVl01nDemoModalProps {
  open: boolean;
  onClose: () => void;
  onPublishedQueue?: (msg: string) => void;
}

export const SapVl01nDemoModal: React.FC<SapVl01nDemoModalProps> = ({
  open,
  onClose,
  onPublishedQueue,
}) => {
  if (!open) return null;
  return (
    <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-[1px] flex items-center justify-center p-2 sm:p-4">
      <div className="w-full max-w-[1440px] h-[94vh] bg-white rounded-xl shadow-2xl border border-slate-300 overflow-hidden flex flex-col">
        <SapVl01nDemoSandbox onClose={onClose} onPublishedQueue={onPublishedQueue} />
      </div>
    </div>
  );
};
